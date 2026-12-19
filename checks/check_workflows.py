"""Extra source-boundary checks on fresh copies of the synthetic control."""
import json
import os
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory

from check_assembly import ROOT, invoke, prepare, snapshot, write


def main(cli):
    with TemporaryDirectory() as temp:
        root = Path(temp)
        base = root / "control"
        prepare(base, os.getenv("PANDOC") or "pandoc")

        def test(name, edit, allowed=False, final=True, mode="normalize"):
            project = root / name
            shutil.copytree(base, project)
            outline = project / "document.md"
            write(outline, f"---\nmode: {mode}\n---\n" + outline.read_text(encoding="utf8"))
            state = project / ".roundtrip"
            edit(project, state)
            before = snapshot(project)
            report = root / (name + ".json")
            result = invoke(cli, root, ["check", project, "--report", report] + (["-Final"] if final else []))
            assert result.returncode == int(not allowed) and report.exists(), (name, result.stderr)
            data = json.loads(report.read_bytes())
            assert (data["outcome"] == "ok") == allowed and before == snapshot(project), name
            assert any(f["severity"] == "error" for f in data["findings"]) != allowed, name
            print("PASS", name)
            return data

        def update_map(**kwargs):
            def apply(project, state):
                path = state/"document.map.json"
                write(path, json.dumps({**json.loads(path.read_bytes()), **kwargs}))
            return apply

        def body(text):
            def apply(project, state):
                path = project/"chapters/operation.md"
                write(path, path.read_text(encoding="utf8") + "\n" + text + "\n")
            return apply

        test("bad-checksum", lambda p, s: write(s/"source.sha256", "0"*64))
        test("missing-state", lambda p, s: shutil.rmtree(s))
        test("unknown-version", update_map(formatVersion=99))
        test("invalid-map", lambda p, s: write(s/"document.map.json", "{"), final=False)
        test("missing-locked-draft", update_map(locked=["chart-1"]), True, False)
        test("missing-locked-final", update_map(locked=["chart-1"]))
        test("boundary", body("<!-- section:end -->"), mode="restructure")
        test("example", body("```\n<!-- locked:example -->\n```"), True, mode="restructure")
        test("changed-text", body("New text."))
        data = test("edited-text", body("New text."), True, mode="restructure")
        assert any(c["kind"] == "edited" and c["target"] == "operation" for c in data["changes"])
        def crlf(project, state):
            for path in project.rglob("*.md"):
                path.write_bytes(path.read_bytes().replace(b"\n", b"\r\n"))

        test("crlf", crlf, True)

        def duplicate(project, state):
            update_map(locked=["chart-1"])(project, state)
            body("<!-- locked:chart-1 -->\n<!-- locked:chart-1 -->")(project, state)

        test("duplicate-marker", duplicate, mode="restructure")
        test("swapped", lambda p, s: write(p/"document.md",
             (p/"document.md").read_text(encoding="utf8").replace(
             "- [Test Data](appendices/test-data.md)\n- [Parts](appendices/parts.md)",
             "- [Parts](appendices/parts.md)\n- [Test Data](appendices/test-data.md)")))
        test("source-path-escape", update_map(media={"../outside.png": "0"*64}), mode="restructure")


if __name__ == "__main__":
    main(sys.argv[1:] or ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"])
