"""Exercise outline previews in disposable synthetic projects."""
from pathlib import Path
import json
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory

cases = Path(__file__).resolve().parents[1] / "fixtures/modular"
expected = json.loads((cases/"expected/cases.json").read_text())
original = (cases/"valid/Handbook/document.md").read_text()


def check(name, *contains, error=False, outline=original, edits=None, absent=(), link=False):
    with TemporaryDirectory() as tmp:
        project = Path(tmp)/"Test project"
        shutil.copytree(cases/"valid/Handbook", project)
        (project/"document.md").write_text(outline, encoding="utf-8")
        for file, text in (edits or {}).items():
            (project/file).write_text(text, encoding="utf-8")
        if link:
            target = Path(tmp)/"other.md"
            target.write_text("# External")
            path = project/"chapters/startup.md"
            path.unlink()
            path.symlink_to(target)
        run = subprocess.run([*sys.argv[1:], "outline", project], cwd=tmp,
                             stdin=subprocess.DEVNULL, capture_output=True, text=True, encoding="utf-8", timeout=30)
        text = run.stderr if error else run.stdout
        if (run.returncode != int(error) or not all(x in text for x in contains)
                or any(x in text for x in absent)):
            raise AssertionError((name, contains, run.returncode, run.stdout, run.stderr))
        print("PASS", name)


check("space and emoji", "2.1 📝 Start up", outline=original.replace("chapters/startup.md","chapters/start up.md"),
      edits={"chapters/start up.md":"# 📝 Start up"})
check("duplicate H1", "chapters/startup.md:2", error=True, edits={"chapters/startup.md":"# Startup\n# Other"})
check("over depth", "chapters/startup.md:6", error=True,
      edits={"chapters/startup.md":"\n".join("#"*level+" Title" for level in range(1,7))})
check("duplicate group", "document.md:", error=True, outline=original+"\n# Chapters\n")
check("empty", "document.md:1", error=True, outline="")
check("nested manifest", "document.md:5", error=True,
      outline=original.replace("chapters/startup.md","chapters/document.md"),
      edits={"chapters/document.md":"# Chapters\n- [Self](document.md)"})
for case, lines in expected["reorganization"].items():
    extra = {}
    if case == "insert":
        extra["chapters/shutdown.md"] = (cases/"reorganization/chapters/shutdown.md").read_text()
    if case == "exclude":
        lines += ["Excluded", "chapters/operation.md", "chapters/startup.md"]
    check(case, *lines, outline=(cases/f"reorganization/{case}.md").read_text(), edits=extra,
          absent=("2 Operation", "2.1 Startup") if case == "exclude" else ())

for case in ("missing", "duplicate", "escape", "depth", "cycle"):
    line, token, *other = expected["invalid"][case]
    check(case, f"document.md:{line}", token, *(f"document.md:{n}" for n in other),
          error=True, outline=(cases/f"invalid/{case}.md").read_text())

check("unlisted", "chapters/introduction.md", "warning", outline=(cases/"invalid/unlisted.md").read_text())
check("metadata", "mode: restructure", "revision: 01", "title: Pump Handbook",
      "document.md:5", outline=(cases/"metadata/document.md").read_text())
check("defaults", "mode: normalize", "10 headings", "6 files", "chapters/startup.md:5")
check("local headings before child", "2.2 Startup", edits={"chapters/operation.md":"# Operation\n## Before"})
check("fences", "2.1 Startup", absent=("Fake",),
      edits={"chapters/operation.md":"# Operation\n```md\n# Fake\n```\n~~~\n### Fake\n~~~"})
check("group order", "document.md:1", error=True, outline="# Appendices\n"+original)
check("unexpected text", "document.md:2", error=True, outline=original.replace("\n\n","\nOops\n",1))
check("heading jump", "chapters/startup.md:2", error=True, edits={"chapters/startup.md":"# Startup\n### Bad"})
check("stale label", "warning", "New title", edits={"chapters/startup.md":"# New title"})
check("ambiguous", "body.md", error=True, edits={"body.md":"# Other"})
check("appendix child", "A2 Startup", "A2.1 Safety checks",
      outline=original.replace("  - [Startup](chapters/startup.md)\n","").replace("- [Parts]", "  - [Startup](chapters/startup.md)\n- [Parts]"))
for path in ("C:/work/a.md", "/etc/foo.md", "chapters/CON.md", "https://example.com/test.md", "chapters/STARTUP.md"):
    check(path, "document.md:5", error=True, outline=original.replace("chapters/startup.md",path))
if sys.platform != "win32":
    check("link escape", "document.md:5", error=True, link=True)
for key in ("mode: create", "mode: wrong", "format_version: 2", "format_version: bad",
            "extra: invalid", "title: [a,b]", "title: A\ntitle: B"):
    check(key.replace("\n"," "), "document.md:", error=True, outline=f"---\n{key}\n---\n"+original)
check("version and comments", "mode: normalize", "revision: 01", "2.1 Startup",
      outline="---\nformat_version: 1\nrevision: '01' # keep\n---\n<!-- test -->\n"+original)



def report_case(tmp, valid):
    project = Path(tmp)/"Handbook"
    if valid:
        shutil.copytree(cases/"valid/Handbook", project)
    else:
        shutil.copyfile(cases/"invalid/missing.md", project/"document.md")
    output = Path(tmp)/f"outline {valid}.json"
    cmd = [*sys.argv[1:], "outline", project, "--report", output]
    def run():
        return subprocess.run(cmd, stdin=subprocess.DEVNULL, capture_output=True, timeout=30)
    result = run()
    assert result.returncode == (0 if valid else 1), result.stderr
    report = json.loads(output.read_bytes())
    assert report["operation"] == "outline" and report["formatVersion"] == 1
    if valid:
        assert report["headings"][2]["number"] == "2.1"
        assert report["headings"][2]["origin"] == {"file":"chapters/startup.md","line":1}
        assert report["settings"]["mode"]["value"] == "normalize"
    else:
        assert report["findings"][0]["origin"]["line"] == 5
    before = output.read_bytes()
    assert run().returncode == 2 and output.read_bytes() == before
    print("PASS JSON output and overwrite protection", valid)


with TemporaryDirectory() as work:
    report_case(work, True)
    report_case(work, False)
