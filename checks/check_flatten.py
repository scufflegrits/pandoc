"""Extra read-only flatten checks without a source snapshot, Pandoc or Word."""
from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess
import sys


def main(cli):
    with TemporaryDirectory() as temp:
        root = Path(temp)
        project = root / "book"
        project.mkdir()
        (project / "document.md").write_text(
            "# Chapters\n\n- [Intro](intro.md)\n\n# Appendices\n\n"
            "- [Data](data.md)\n  - [Detail](detail.md)\n", encoding="utf-8")
        (project / "intro.md").write_text(
            "# Intro\n\n```md\n# Example\n![example](not-real.png)\n```\n\n"
            "<!--\n## Comment\n-->\n\nKeep this break.  \nNext line.\n", encoding="utf-8")
        (project / "data.md").write_text("# Data\n\n## Local results\n", encoding="utf-8")
        detail = project / "detail.md"
        detail.write_text("# Detail\n\n## Notes {#notes}\n", encoding="utf-8")

        def run(target):
            return subprocess.run([*cli, "flatten", project, target], cwd=root,
                                  stdin=subprocess.DEVNULL, capture_output=True,
                                  encoding="utf-8", timeout=30)

        dest = root / "combined file.md"
        result = run(dest)
        assert result.returncode == 0, result.stderr
        expected = (project/"intro.md").read_text(encoding="utf-8") + (
            "\n# Data {appendix-title=A}\n\n# Local results {appendix=A}\n\n"
            "# Detail {appendix=A}\n\n## Notes {#notes}\n")
        assert dest.read_bytes() == expected.encode(), dest.read_bytes()
        print("PASS fenced code, comments, hard breaks and appendix nesting")

        def snapshot():
            return {p.relative_to(root): p.read_bytes() for p in root.rglob("*") if p.is_file()}

        for path in (project/"body.md", project/"document.md", root/"missing"/"file.md", root/"bad.docx"):
            before = snapshot()
            result = run(path)
            assert result.returncode and result.stderr and before == snapshot(), path
        print("PASS reserved, occupied and invalid destinations")

        detail.write_text("# Detail\n\n### Skipped\n", encoding="utf-8")
        before = snapshot()
        result = run(root/"failed.md")
        assert result.returncode == 1 and "detail.md:3" in result.stderr, result.stderr
        assert snapshot() == before
        print("PASS invalid last module leaves no partial output")


if __name__ == "__main__":
    main(sys.argv[1:] or ["dotnet", Path(__file__).resolve().parents[1] /
                         "src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"])
