"""Locate edits under repeated headings and inside an appendix table."""
import argparse
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET

from check_assembly import ROOT, invoke
from check_reconstruction import DOC, W, run, save, text


def test(cli, folder):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {name: z.read(name) for name in z.namelist()}
    tree = ET.fromstring(parts[DOC])
    body = tree[0]
    cell = body[25].findall(W+"tr")[1].findall(W+"tc")[1]
    targets = [body[15], body[18], ET.SubElement(cell, W+"p")]
    for i, p in enumerate(targets):
        run(ET.SubElement(p, W+"ins", {W+"id": str(i), W+"author": "Reviewer"}), "Edit "+str(i))
    parts[DOC] = ET.tostring(tree)
    path = folder/"source.docx"
    save(parts, path)
    original = path.read_bytes()
    result = invoke(cli, folder, ["lint", path, "--report", "issues.json", "--annotate", "review.docx"])
    assert result.returncode == 0, result.stdout + result.stderr
    assert original == path.read_bytes()
    findings = json.loads((folder/"issues.json").read_bytes())["findings"]
    edits = [f for f in findings if f["code"] == "DOCX201"]
    assert len(edits) == 3
    totals = json.loads((folder/"issues.json").read_bytes())["countsByCode"]
    assert [r["count"] for r in totals if r["code"] == "DOCX201"] == [3]
    for i, (row, parent) in enumerate(zip(edits, ["Operation", "Maintenance", "Appendix B"])):
        assert "insertion" in row["issue"].lower(), row
        assert parent in row["section"] and "Edit "+str(i) in row["excerpt"], row
        if i < 2:
            assert "Safety checks" in row["section"] and "Paragraph 1" in row["location"]
    assert "Inventory" in edits[2]["section"]
    assert "Table 1, row 2, cell 2, paragraph 2" in edits[2]["location"]
    assert "Spare parts" in edits[2]["location"]
    with ZipFile(folder/"review.docx") as z:
        notes = ET.fromstring(z.read("word/comments.xml"))
        ids = {c.get(W+"id") for c in notes if "DOCX201" in text(c)}
        marked = [text(p) for p in ET.fromstring(z.read(DOC)).iter(W+"p")
                  if any(c.get(W+"id") in ids for c in p.iter(W+"commentReference"))]
        assert marked == [text(p) for p in targets], marked
    second = invoke(cli, folder, ["lint", "review.docx", "--report", "again.json"])
    assert second.returncode == 0, second.stderr
    findings = json.loads((folder/"again.json").read_bytes())["findings"]
    comments = [f for f in findings if f["code"] == "DOCX202"]
    assert any(f["location"] == edits[2]["location"] and f["excerpt"] == "Edit 2" for f in comments), comments
    print("PASS heading paths, table coordinates and exact Word comment anchors")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    os.environ.pop("ROUNDTRIP_STYLES", None)
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        test(cli, Path(tmp).resolve())
