"""Caption styles, absent captions and deliberate exceptions in a local profile."""
import argparse
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET

from check_assembly import ROOT, invoke
from check_reconstruction import DOC, W, save


def check(cli, root, prefix):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    styles = ET.fromstring(parts["word/styles.xml"])
    mapping = {}
    for kind in ("Figure", "Table"):
        sid = prefix+kind
        style = ET.SubElement(styles, W+"style", {W+"styleId": sid, W+"type": "paragraph"})
        ET.SubElement(style, W+"name", {W+"val": "Caption - "+kind})
        mapping[kind+"Caption"] = sid
    parts["word/styles.xml"] = ET.tostring(styles)

    def lint(case, profile, expected):
        tree = ET.fromstring(parts[DOC])
        body = tree[0]
        figure, table = body[11], body[24]
        if case == "cover":
            body.remove(figure)
            body.insert(0, body[10])
        if case == "correct":
            for p, role in [(figure,"FigureCaption"), (table,"TableCaption")]:
                p.find(W+"pPr/"+W+"pStyle").set(W+"val", mapping[role])
        if case in ("missing", "standard"):
            reference = body[13]
            body.remove(table)
            body.remove(figure)
            body.remove(reference)
            if case == "standard":
                body[21].find(".//"+W+"t").text = "Definitions"
        path = root/(prefix+case+".docx")
        save({**parts, DOC: ET.tostring(tree)}, path)
        report = path.with_suffix(".json")
        os.environ.pop("ROUNDTRIP_STYLES", None)
        if profile:
            file = root/"styles.json"
            file.write_text(json.dumps(profile))
            os.environ["ROUNDTRIP_STYLES"] = str(file)
        result = invoke(cli, root, ["lint", path, "--report", report])
        assert result.returncode == 0, result.stdout+result.stderr
        findings = json.loads(report.read_bytes())["findings"]
        rows = {r["code"]:r for r in findings if r["code"] in {"DOCX105","DOCX107","DOCX110","DOCX111"}}
        assert set(rows) == expected, (case, rows)
        for code, kind in [("DOCX110","Table"), ("DOCX111","Figure")]:
            if code in rows:
                row = rows[code]
                assert row["severity"] == "Warning" and row["excerpt"].startswith(kind)
                assert "'Caption'" in row["issue"] and "Caption - "+kind in row["fix"], row

    lint("missing", mapping, {"DOCX105","DOCX107"})
    lint("standard", mapping, {"DOCX105"})
    lint("cover", None, set())
    lint("no-profile", None, set())
    lint("generic", {role:"Caption" for role in mapping}, set())
    lint("correct", mapping, set())
    lint("wrong", mapping, {"DOCX110","DOCX111"})
    print("PASS", prefix, "caption mappings, missing and intentional cases")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        for prefix in ("Example", "Renamed"):
            check(cli, Path(tmp).resolve(), prefix)
