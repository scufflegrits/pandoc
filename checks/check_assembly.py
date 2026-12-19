"""Phase 2 acceptance tests. Always work on disposable copies of the Handbook."""
import argparse
from dataclasses import dataclass
from difflib import unified_diff
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
CASES = ROOT / "fixtures/modular"
EXPECTED = CASES / "expected"
BASE = CASES / "valid/Handbook"
FLAT = (EXPECTED / "flat.md").read_text(encoding="utf-8")
LEGACY_USAGE = "export source.docx folder | import folder output.docx | check folder body.md"


def load(name):
    return json.loads((EXPECTED / name).read_text(encoding="utf-8"))


def require(condition, message):
    if not condition:
        raise AssertionError(message)


def digest(data):
    return sha256(data).hexdigest().upper()


def write(path, text):
    path.write_bytes(text.encode("utf-8"))


def replace_once(text, old, new):
    require(text.count(old) == 1, f"Fixture drift: expected exactly one {old!r}")
    return text.replace(old, new)


def prepare(base, pandoc):
    """Create one independent Word control and bind its map before any edits."""
    shutil.copytree(BASE, base)
    for path in base.rglob("*.md"):
        write(path, path.read_text(encoding="utf-8"))
    inventory = load("source-map.json")
    paths = [entry["path"] for entry in inventory["sections"]]
    outline = (base / "document.md").read_text(encoding="utf-8")
    require(paths == re.findall(r"\]\(([^)]+)\)", outline), "Map order differs from Handbook")
    for entry in inventory["sections"]:
        path = base / entry["path"]
        body = path.read_text(encoding="utf-8")
        ids = re.findall(r"\{#([^}]+)\}", body)
        require(ids == [entry["id"], *entry.get("headings", []), *entry.get("captions", [])],
                f"Map IDs differ for {path.name}")
        require(re.findall(r"\]\(#([^)]+)\)", body) == entry.get("references", []),
                f"Map references differ for {path.name}")
        entry["sha256"] = digest(path.read_bytes())
    inventory["media"] = {name: digest((base/name).read_bytes()) for name in inventory["media"]}
    state = base / ".roundtrip"
    state.mkdir()
    doc = state / "source.docx"
    # Pandoc supplies a real DOCX container. No converter under test creates the oracle.
    subprocess.run([pandoc, "-f", "markdown-table_captions-implicit_figures",
                    "-t", "docx", "-o", doc], input=FLAT.encode(), cwd=base,
                   check=True, timeout=30, stderr=subprocess.PIPE)
    with ZipFile(doc) as z:
        xml = z.read("word/document.xml")
        require(b"Disconnect power" in xml and b"Spare parts" in xml, "Bad Word control")
        require(any(name.startswith("word/media/") for name in z.namelist()), "Missing image")
    inventory["sourceSha256"] = digest(doc.read_bytes())
    write(state / "source.sha256", inventory["sourceSha256"])
    write(state / "document.map.json", json.dumps(inventory, indent=2))
    return inventory


def compare_body(actual, expected):
    if actual != expected:
        diff = unified_diff(expected.splitlines(True), actual.splitlines(True),
                            fromfile="expected", tofile="actual", n=1)
        raise AssertionError("".join(diff)[:600])


def comparator_checks():
    compare_body(FLAT, FLAT)
    for old, new in [("No leaks observed.", ""), ("#maintenance)", "#startup)"),
                     ("| Seal | 2 |", "| Seal | 2 |\n| Seal | 2 |"),
                     ("media/layout.png", "media/other.png")]:
        try:
            compare_body(replace_once(FLAT, old, new), FLAT)
        except AssertionError:
            continue
        raise AssertionError(f"Comparator missed mutation of {old}")


@dataclass
class Case:
    phase: str
    name: str
    command: str = "check"
    mode: str = "restructure"
    decision: str = "allow"
    outline: str = "valid/Handbook/document.md"
    edit: tuple = ()
    settings: dict | None = None
    expected: str = FLAT
    diagnostic: dict | None = None
    change: dict | None = None
    final: bool = False


def cases():
    yield Case("B", "flatten", "flatten")
    yield Case("B", "deterministic", "flatten")
    yield Case("B", "overwrite", "flatten", decision="block")
    # Use fixed, reviewed blocks rather than computing expected levels from the manifest.
    main, test = FLAT.split("# Test Data ", 1)
    test, parts = test.split("# Parts ", 1)
    operations = FLAT[FLAT.index("# Operation"):FLAT.index("# Maintenance")]
    edits = {
        "promote": FLAT.replace("## Startup", "# Startup").replace("### Safety checks", "## Safety checks"),
        "demote": FLAT.replace("# Maintenance", "## Maintenance").replace(
            "## Safety checks {#service", "### Safety checks {#service"),
        "exclude": replace_once(FLAT, operations, ""),
        "insert": replace_once(FLAT, "# Maintenance", "## Shutdown {#shutdown}\n\n"
                               "Stop the pump. See [Section](#maintenance).\n\n# Maintenance"),
        "swap": main + "# Parts " + parts.replace("=B}", "=A}").rstrip() + "\n\n# Test Data "
                + test.replace("=A}", "=B}").rstrip() + "\n",
    }
    for name, expected in edits.items():
        require(expected != FLAT, f"Missing expected change: {name}")
        yield Case("B", name, "flatten", outline=f"reorganization/{name}.md", expected=expected)
    yield Case("C", "valid-references")
    yield Case("C", "figure-reference", edit=("chapters/startup.md", "Review ",
               "See [Figure](#fig-layout). Review "))
    yield Case("C", "same-image-name", "flatten",
               edit=("chapters/introduction.md", "pump.", "pump.\n\n![Flow](layout.png)\n\nFigure: Flow {#fig-flow}"),
               expected=replace_once(FLAT, "pump.", "pump.\n\n![Flow](chapters/layout.png)\n\nFigure: Flow {#fig-flow}"))
    yield Case("C", "rebase", "flatten", expected=FLAT.replace("media/layout.png","../media/layout.png"))
    yield Case("C", "rename-title", "flatten", edit=("chapters/maintenance.md", "# Maintenance", "# Service"),
               expected=FLAT.replace("# Maintenance", "# Service"))
    code = "\n\n```md\n# Example {#startup}\n[Table](#not-real)\n![x](missing.png)\n```"
    yield Case("C", "literal-code", "flatten", edit=("chapters/introduction.md", "pump.", "pump."+code),
               expected=replace_once(FLAT, "pump.", "pump."+code))
    for item in load("diagnostics.json"):
        phase = "D" if item["case"] in ("unclosed-section", "foreign-locked") else "C"
        yield Case(phase, item["case"], decision="block", diagnostic=item,
                   edit=(item["file"], *item["replace"]))
    file, line, token, related, second = load("cases.json")["invalid"]["excluded-target"]
    yield Case("C", "excluded-target", decision="block", outline="invalid/excluded-target.md",
               diagnostic=dict(file=file, line=line, token=token, related=[related, second], section="Startup"))
    yield Case("C", "broken-flatten", "flatten", decision="block",
               edit=("chapters/startup.md", "#maintenance", "#missing"))
    yield Case("D", "unlisted-draft", outline="invalid/unlisted.md")
    yield Case("D", "content-loss", mode="normalize", decision="block",
               edit=("appendices/test-data.md", "No leaks observed.", ""))
    yield Case("D", "changed-media", mode="normalize", decision="block")
    yield Case("D", "corrupt-source", decision="block")
    yield Case("D", "missing-map", decision="block")
    yield Case("D", "wrong-map-source", decision="block")
    yield Case("D", "omitted-metadata", mode="normalize", final=True)
    yield Case("D", "blank-marking", decision="block", settings={"marking": ""}, final=True)
    for row in load("workflows.json"):
        if row["case"] in ("unexpected-loss", "stale-number"):
            continue  # These need a reconstructed Word document in Phase 3.
        for mode in ("normalize", "restructure"):
            yield Case("D", f"{row['case']}-{mode}", mode=mode, decision=row[mode],
                       outline=row.get("outline", Case.outline), settings=row.get("settings"),
                       change=row, final=True)


def arrange(case, project, inventory):
    outline = (CASES/case.outline).read_text(encoding="utf-8")
    settings = {**inventory["settings"], **(case.settings or {})}
    if case.name == "omitted-metadata":
        settings.clear()
    header = ["---", "format_version: 1", f"mode: {case.mode}"]
    header += [f"{k}: {json.dumps(v)}" for k, v in settings.items()]
    write(project/"document.md", "\n".join([*header, "---", "", outline]))
    if case.outline == "reorganization/insert.md":
        shutil.copyfile(CASES/"reorganization/chapters/shutdown.md", project/"chapters/shutdown.md")
    if case.edit:
        file, old, new = case.edit
        path = project/file
        body = path.read_text(encoding="utf-8")
        if case.diagnostic:
            require(old in body.splitlines()[case.diagnostic["line"]-1], f"Wrong line for {case.name}")
        write(path, replace_once(body, old, new))
    state = project/".roundtrip"
    if case.name == "outside-image":
        shutil.copyfile(project/"media/layout.png", project.parent/"outside.png")
    if case.name == "same-image-name":
        shutil.copyfile(ROOT/"fixtures/media/flow.png", project/"chapters/layout.png")
    if case.name == "changed-media":
        shutil.copyfile(ROOT/"fixtures/media/flow.png", project/"media/layout.png")
    if case.name == "corrupt-source":
        with (state/"source.docx").open("ab") as stream:
            stream.write(b"changed")
    if case.name == "missing-map":
        (state/"document.map.json").unlink()
    if case.name == "wrong-map-source":
        write(state/"document.map.json", json.dumps({**inventory, "sourceSha256": "0"*64}))
    if case.name == "rebase":
        (project/"output").mkdir()
    target = project/("output/flat.md" if case.name == "rebase" else "flat.md")
    if case.name == "overwrite":
        write(target, "Author's existing file\n")
    return target, len(header)+2


def snapshot(folder):
    return {path.relative_to(folder): digest(path.read_bytes())
            for path in folder.rglob("*") if path.is_file()}


class UnsupportedCommand(Exception):
    """The baseline CLI rejected the new syntax before reading the project."""


def invoke(cli, directory, args):
    result = subprocess.run([*cli, *args], cwd=directory, stdin=subprocess.DEVNULL,
                            encoding="utf-8", errors="replace", capture_output=True, timeout=30)
    if args[0] in ("check", "flatten") and result.returncode and LEGACY_USAGE in result.stderr:
        raise UnsupportedCommand(args[0])
    return result


def verify_report(case, result, report, offset):
    require(report.is_file(), "No JSON report")
    data = json.loads(report.read_text(encoding="utf-8-sig"))
    blocked = case.decision == "block"
    require(result.returncode == int(blocked), f"Exit {result.returncode}: {result.stderr[:300]}")
    require(data["operation"] == "check" and data["formatVersion"] == 1, "Wrong report format")
    require(data["outcome"] == ("error" if blocked else "ok"), "Decision and report disagree")
    findings = data["findings"]
    errors = [f for f in findings if f["severity"] == "error"]
    require(bool(errors) == blocked, "Expected error count inconsistent with outcome")
    for finding in findings:
        require(all(finding.get(k) for k in ("code", "message", "fix")), "Incomplete finding")
    if case.diagnostic:
        d = case.diagnostic
        origin = {"file": d["file"], "line": d["line"]}
        hits = [f for f in errors if f["origin"] == origin and d["token"] in f["message"]]
        if "section" in d:
            hits = [f for f in hits if d["section"] in f.get("section", "")]
        if "related" in d:
            file, line = d["related"]
            related = {"file": file, "line": line + (offset if file == "document.md" else 0)}
            hits = [f for f in hits if related in f.get("related", [])]
        require(hits, f"Missing source diagnostic for {d}: {errors}")
    if case.name == "unlisted-draft":
        require(any(f["severity"]=="warning" and "chapters/introduction.md" in f["message"]
                    for f in findings), "Unlisted file was silent")
    if case.name in ("omitted-metadata", "unchanged-normalize", "unchanged-restructure"):
        for key, value in load("source-map.json")["settings"].items():
            require(data["settings"][key]["value"] == value, f"Source {key} lost")
    if case.change:
        row = case.change
        changes = {(item["kind"],item["target"]) for item in data["changes"]}
        for target in [row["target"], *row.get("alsoRemoved", [])]:
            require((row["report"], target) in changes, f"Missing change for {target}: {changes}")
        if row.get("settings") and not blocked:
            for key, value in row["settings"].items():
                require(data["settings"][key]["value"] == value, f"Wrong effective {key}")


def diagnostic_checks(directory):
    """A generic failure, incorrect line or missing related location must not pass."""
    case = next(c for c in cases() if c.name == "excluded-target")
    report = directory/"example.json"
    result = subprocess.CompletedProcess([], 1, "", "")
    finding = dict(code="EXAMPLE", severity="error", message="Excluded target maintenance",
                   fix="Include the section.", section="2.1 Startup",
                   origin=dict(file="chapters/startup.md", line=3),
                   related=[dict(file="document.md", line=22)])
    for patch in (None, {"message":"Invalid input"}, {"section":"2 Operation"},
                  {"origin":{"file":"chapters/startup.md", "line":4}}, {"related":[]}):
        data = dict(formatVersion=1, operation="check", outcome="error",
                    findings=[{**finding, **(patch or {})}])
        write(report, json.dumps(data))
        try:
            verify_report(case, result, report, 8)
        except AssertionError:
            if patch is None:
                raise
        else:
            require(patch is None, f"Diagnostic checker missed {patch}")


def exercise(case, cli, directory, project, target, offset):
    before = snapshot(project)
    if case.command == "flatten":
        def flatten(path):
            result = invoke(cli, directory, ["flatten", project, path])
            if case.decision == "block":
                require(result.returncode in (1, 2) and result.stderr.strip(), "Expected a clean refusal")
                token = "flat.md" if case.name == "overwrite" else "missing"
                require(token in result.stderr, f"Unrelated error: {result.stderr[:200]}")
                require(snapshot(project) == before, "Blocked build modified project files")
                return
            require(result.returncode == 0, result.stderr[:400])
            compare_body(path.read_text(encoding="utf-8"), case.expected)
        flatten(target)
        outputs = [target]
        if case.name == "deterministic":
            other = project/"second.md"
            flatten(other)
            require(other.read_bytes() == target.read_bytes(), "Unstable flattening")
            outputs.append(other)
        after = snapshot(project)
        if case.decision == "allow":
            for path in outputs:
                del after[path.relative_to(project)]
        require(after == before, "Unexpected changes outside flattened output")
    else:
        report = directory/"check report.json"
        result = invoke(cli, directory, ["check", project, "--report", report]
                        + (["-Final"] if case.final else []))
        require(snapshot(project) == before, "Validation modified the project")
        verify_report(case, result, report, offset)


def run(args):
    pandoc = shutil.which(os.getenv("PANDOC") or "pandoc")
    if not pandoc:
        raise RuntimeError("Set PANDOC to the Pandoc executable.")
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    tests = [c for c in cases() if not args.phase or args.phase == c.phase]
    require(len({c.name for c in tests}) == len(tests) > 0, "Missing or duplicate cases")
    comparator_checks()
    with TemporaryDirectory() as tmp:
        directory = Path(tmp)
        diagnostic_checks(directory)
        base = directory/"Control"
        inventory = prepare(base, pandoc)
        if not args.fixtures_only:
            smoke = invoke(cli, directory, ["outline", base])
            if smoke.returncode or "2.1 Startup" not in smoke.stdout:
                raise RuntimeError("Phase 1 outline check failed. Check the executable and fixtures.")
        unavailable = set()
        passed = failed = pending = 0
        for case in tests:
            with TemporaryDirectory(dir=directory) as work:
                project = Path(work)/"Pump Handbook"
                shutil.copytree(base, project)
                target, offset = arrange(case, project, inventory)
                if args.fixtures_only:
                    continue
                if case.command in unavailable:
                    pending += 1
                    continue
                try:
                    exercise(case, cli, Path(work), project, target, offset)
                    passed += 1
                    print("PASS", case.phase, case.name)
                except UnsupportedCommand as error:
                    print(f"RED {error}: current CLI rejects modular command syntax")
                    unavailable.add(case.command)
                    pending += 1
                except (AssertionError, ValueError, KeyError, OSError) as error:
                    failed += 1
                    print("FAIL", case.phase, case.name, error)
        print(f"Prepared {len(tests)} cases. Rejected four altered bodies and four incorrect diagnostics.")
        if args.fixtures_only:
            print("Fixture checks only. No CLI acceptance cases executed.")
            return 0
        print(f"{passed} passed, {failed} failed, {pending} blocked by missing commands")
        return int(bool(failed or pending))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--exe", type=Path, help="Test the packaged Windows executable")
    parser.add_argument("--phase", choices="BCD", help="Run only the named sub-phase")
    parser.add_argument("--fixtures-only", action="store_true")
    try:
        sys.exit(run(parser.parse_args()))
    except (AssertionError, RuntimeError, OSError, subprocess.SubprocessError, ValueError) as error:
        print("Setup or harness error:", error, file=sys.stderr)
        sys.exit(2)
