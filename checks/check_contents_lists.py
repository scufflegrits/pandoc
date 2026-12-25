"""Contents, List of Tables and List of Figures in the toc block stay out of Word."""
import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parent.parent
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
# Import turns link text into a section number, so plain text beside each link reveals a leak.
LISTS = """**Contents navigation**

- [Equipment](#equipment) Equipment entry

**Tables navigation**

- [Parts](#equipment) Parts entry

**Figures navigation**

- [Layout](#equipment) Layout entry
"""
ENTRIES = ["Contents navigation", "Equipment entry", "Tables navigation", "Parts entry",
           "Figures navigation", "Layout entry"]


def test(cli, root):
    def run(*args):
        result = subprocess.run([*map(str, cli), *map(str, args)], cwd=ROOT, capture_output=True, text=True)
        assert not result.returncode, result.stderr or result.stdout

    def word(name, block):
        (project/"body.md").write_text(block + "\n" + body, encoding="utf-8")
        run("import", project, root/name)
        with ZipFile(root/name) as z:
            tree = ET.fromstring(z.read("word/document.xml"))
        fields = [f.get(W+"instr") for f in tree.iter(W+"fldSimple")]
        fields += [f.text or "" for f in tree.iter(W+"instrText")]
        return "".join(tree.itertext()), sum(f.split()[:1] == ["TOC"] for f in fields)

    subprocess.run([sys.executable, ROOT/"checks/make_thin.py", root/"pump.docx"], cwd=ROOT, check=True)
    project = root/"edit"
    run("export", root/"pump.docx", project)
    body = (project/"body.md").read_text(encoding="utf-8").split("<!-- toc:end -->\n")[1]
    text, fields = word("lists.docx", "<!-- toc:start -->\n\n" + LISTS + "\n<!-- toc:end -->\n")
    assert not [e for e in ENTRIES if e in text], "Navigation lists reached Word"
    assert "Inspect the pump." in text and "Start the pump." in text and "Parts list" in text, "Body text lost"
    assert fields == 1, f"Expected the one source contents field, found {fields}"
    # Without markers the same lists must appear, or the check above proves nothing.
    text, _ = word("control.docx", "# Lists\n\n" + LISTS)
    assert all(e in text for e in ENTRIES), "Control lists did not reach Word"
    print("PASS three navigation lists omitted, one Word contents field kept, unmarked control included")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    if not shutil.which(os.getenv("PANDOC", "pandoc")):
        sys.exit("Provide Pandoc on PATH or set PANDOC.")
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        test(cli, Path(tmp).resolve())
