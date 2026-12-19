"""Phase 3E. Run against disposable synthetic projects with stdin closed."""
import argparse
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory

from check_assembly import ROOT, Case, arrange, digest, invoke, prepare, require, snapshot, write
from check_reconstruction import inspect, make_source, save


def control(root):
    shell = root/"shell.docx"
    subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], cwd=ROOT, check=True)
    project = root/"control"
    data = prepare(project, os.getenv("PANDOC") or "pandoc")
    source = project/".roundtrip/source.docx"
    save(make_source(shell), source)
    data["sourceSha256"] = digest(source.read_bytes())
    write(source.with_suffix(".sha256"), data["sourceSha256"])
    write(source.with_name("document.map.json"), json.dumps(data))
    return project, data


def main(cli):
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        base, data = control(root)
        for name in ("promote", "exclude", "bad-link", "bad-caption", "warning", "bad-outline", "blocked"):
            work = root/name
            project = work/"Handbook"
            shutil.copytree(base, project)
            outline = f"reorganization/{name}.md" if name in ("promote", "exclude") else Case.outline
            case = Case("3E", name, mode="normalize" if name == "blocked" else "restructure",
                        settings={"revision": "02"} if name == "blocked" else None, outline=outline)
            arrange(case, project, data)
            if name == "bad-link":
                path = project/"chapters/startup.md"
                write(path, path.read_text().replace("#maintenance", "#lost"))
            if name == "bad-caption":
                path = project/"chapters/operation.md"
                write(path, path.read_text().replace("Pump layout {#", "Pump layout. {#"))
            if name == "warning":
                path = project/"chapters/introduction.md"
                write(path, path.read_text()+"\n<!-- review: confirm sequence -->\n")
            if name == "bad-outline":
                path = project/"document.md"
                write(path, path.read_text().replace("startup.md", "missing.md"))
            before = snapshot(project)
            out = work/"revised guide.docx"
            report = work/"result.json"
            ok = name in ("promote", "exclude")
            result = invoke(cli, work, ["import", project, out, "--report", report, "-Final"])
            require(result.returncode == int(not ok) and out.exists() == ok, name+" "+result.stderr)
            require(snapshot(project) == before, "Mutated source")
            md = out.with_suffix(".report.md").read_text(encoding="utf8")
            payload = json.loads(report.read_bytes())
            require(payload["formatVersion"] == 1 and payload["operation"] == "import" and
                    payload["outcome"] == ("ok" if ok else "error"), "Incorrect JSON outcome")
            require((out.name in payload["outputs"]) == ok and out.with_suffix(".report.md").name
                    in payload["outputs"], "Reported outputs disagree")
            require(str(root) not in md+report.read_text() and "Disconnect power" not in md, "Leaked content or path")
            for token in ("RoundTrip", "Build", "Pandoc", "Template", "Source SHA-256", "Word", "Stage",
                          "Published" if ok else "Blocked"):
                require(token in md, "Missing "+token)
            if name != "bad-outline":
                require(data["sourceSha256"] in md, "Source hash missing")
            if ok:
                inspect(out, name)
                key = "startup" if name == "promote" else "operation"
                change = next(c for c in payload["changes"] if c["target"] == key)
                require(all(change.get(k) for k in ("reason", "severity", "from", "to")), "Incomplete change")
                require("operation" in change["from"].lower() and change["from"] != change["to"], "Wrong origin")
                if name == "exclude":
                    require("excluded" in change["reason"].lower(), "Silent removal")
            else:
                errors = [d for d in payload["findings"] if d["severity"] == "error"]
                require(errors and all(e["code"] and e["fix"] for e in errors), "No actionable error")
                if name in ("bad-link", "bad-caption", "warning"):
                    section, line = {"bad-link": ("Startup", 3), "bad-caption": ("Operation", 5),
                                     "warning": ("Introduction", 5)}[name]
                    location = f"chapters/{section.lower()}.md:{line}"
                    require(location in md and section in md and location in result.stderr, "Wrong location "+md)
                    require(any(e.get("section") == section and e["origin"]["line"] == line for e in errors), md)
            print("PASS report", name)

        project = base
        arrange(Case("3E", "control"), project, data)
        before = snapshot(project)
        def build(output, extra=()):
            return invoke(cli, root, ["import", project, output, *extra, "-Final"])

        for filename in ("existing.docx", "occupied.json", "prior.report.md"):
            path = root/filename
            write(path, "Keep this content")
            out = path if filename.endswith(".docx") else root/(filename.split(".")[0]+".docx")
            extra = ["--report", path] if path.suffix == ".json" else []
            with path.open("rb") as f:
                if os.name == "nt":
                    import msvcrt
                    msvcrt.locking(f.fileno(), msvcrt.LK_NBRLCK, 1)
                result = build(out, extra)
            require(result.returncode and filename in result.stderr and path.read_text() == "Keep this content",
                    result.stderr)
            require(path == out or not out.exists(), "Published despite occupied report")
            print("PASS existing", filename)

        out = root/"concurrent.docx"
        with ThreadPoolExecutor(max_workers=2) as pool:
            results = list(pool.map(build, [out, out]))
        require(sorted(r.returncode for r in results) == [0, 1], "Competing imports did not have one winner")
        inspect(out)
        require("Published" in out.with_suffix(".report.md").read_text(), "Wrong winning report")
        print("PASS concurrent writers")

        folder = root/"read only"
        folder.mkdir()
        if os.name == "nt":
            account = subprocess.check_output(["whoami"], text=True).strip()
            def acl(*args):
                subprocess.run(["icacls", folder, *args], check=True, stdout=subprocess.PIPE)
            acl("/deny", account+":(WD)")
        else:
            folder.chmod(0o555)
        try:
            result = build(folder/"denied.docx")
            require(result.returncode and "read only" in result.stderr and not list(folder.iterdir()), result.stderr)
        finally:
            if os.name == "nt":
                acl("/remove:d", account)
            else:
                folder.chmod(0o755)
        print("PASS unwritable directory")
        require(snapshot(project) == before and not list(root.rglob(".roundtrip-*.tmp")), "Unexpected changes")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    main([args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"])
