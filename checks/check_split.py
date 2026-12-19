"""Exercise split export against synthetic Word XML, without a prebuilt project."""
import argparse
import json
import hashlib
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

from check_assembly import ROOT, invoke, require
from check_cover import EDIT, PROFILE, fixture, make_source, save, verify

EDIT = dict(EDIT, title="Pump Handbook", revision="01")


def authored(folder):
    return {p.relative_to(folder): p.read_bytes() for p in folder.rglob("*.md")
            if p.name != "export-report.md"}


def test(cli, root):
    shell = root/"shell.docx"
    subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], check=True, cwd=ROOT)
    source = root/"handbook.docx"
    parts = make_source(shell)
    save(fixture(parts.copy(), EDIT, "complex"), source)
    original = source.read_bytes()

    def export(doc, name, level, ok=True):
        project = root/name
        result = invoke(cli, root, ["export", doc, project, "--split", str(level)])
        require(result.returncode == int(not ok), name+" "+result.stderr)
        require(project.exists() == ok and not list(root.glob(name+".stage-*")), "Unsafe publication")
        return project

    for depth in range(1, 7):
        project = export(source, "depth"+str(depth), depth)
        state = project/".roundtrip"
        assert (state/"source.docx").read_bytes() == original == source.read_bytes()
        data = json.loads((state/"document.map.json").read_bytes())
        assert data["coverMappings"] == PROFILE
        assert all(data["settings"][key] == value for key, value in EDIT.items())
        assert len(data["sections"]) == [5, 9, 10, 10, 10, 10][depth-1]
        outline = (project/"document.md").read_text(encoding="utf8")
        assert 'mode: normalize' in outline and 'cage_code: "00123"' in outline
        assert ('  - [Startup](chapters/startup.md)' in outline) == (depth >= 2)
        content = b"".join(authored(project).values())
        for token in (b"{#startup-safety}", b"{#service-safety}", b"[Section](#maintenance)",
                      b"[Table](#tbl-parts)", b"../media/", b"No leaks observed.", b"Seal"):
            assert content.count(token) == 1, token
        assert len(data["media"]) == 1
        media = next((project/"media").iterdir())
        assert media.stem == hashlib.sha256(media.read_bytes()).hexdigest()
        if depth <= 2:
            repeat = export(source, "repeat"+str(depth), "chapter" if depth == 1 else depth)
            assert authored(repeat) == authored(project)
            output = root/f"rebuilt{depth}.docx"
            result = invoke(cli, root, ["import", project, output, "-Final"])
            require(result.returncode == 0, result.stderr)
            verify(output, EDIT, True)
            fresh = export(output, "fresh"+str(depth), depth)
            assert authored(fresh) == authored(project)
        print("PASS depth", depth)
    outline = root/"depth2/document.md"
    outline.write_text(outline.read_text().replace("mode: normalize", "mode: restructure")
                       .replace("  - [Startup]", "- [Startup]").replace('revision: "01"', 'revision: "02"'),
                       encoding="utf8")
    promoted = root/"promoted.docx"
    result = invoke(cli, root, ["import", outline.parent, promoted, "-Final"])
    require(result.returncode == 0, result.stderr)
    verify(promoted, dict(EDIT, revision="02"), True)
    fresh = export(promoted, "fresh-promoted", 2)
    updated = (fresh/"document.md").read_text()
    # Promotion also lifts its local H3 into scope for a new depth-two split.
    expected = outline.read_text().replace("mode: restructure", "mode: normalize").replace(
        "- [Maintenance]", "  - [Safety checks](chapters/startup-safety.md)\n- [Maintenance]")
    assert updated == expected
    for path, content in authored(outline.parent).items():
        if path.name == "startup.md":
            first, second = content.split(b"\n\n## Safety checks")
            assert (fresh/path).read_bytes() == first+b"\n"
            assert (fresh/"chapters/startup-safety.md").read_bytes() == b"# Safety checks"+second
        elif path.name != "document.md":
            assert (fresh/path).read_bytes() == content
    print("PASS restructure and re-export")
    for depth in ["0", "7", "unknown"]:
        export(source, "bad"+depth, depth, False)
    save(fixture(parts.copy(), EDIT, "conflict"), source)
    export(source, "conflict", 2, False)
    print("PASS split refusal cases")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        if args.review_dir:
            args.review_dir.mkdir()
        test(cli, (args.review_dir or Path(tmp)).resolve())
