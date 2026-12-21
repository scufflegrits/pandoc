"""Round-trip a styled title and horizontal cover table with renamed styles."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from check_assembly import ROOT, invoke, require
from check_cover import DOC, E, W, fixture, make_source, run, save, text
from check_split import EDIT, authored


def sample(shell, prefix):
    parts = fixture(make_source(shell), EDIT, "complex")
    styles = E.fromstring(parts["word/styles.xml"])
    roles = {"CoverTitle": prefix+"Name", "CoverColumnLabels": prefix+"Labels",
             "HeaderMarking": prefix+"Top", "FooterMarking": prefix+"Bottom"}
    for sid in roles.values():
        style = E.SubElement(styles, W+"style", {W+"type": "paragraph", W+"styleId": sid})
        E.SubElement(style, W+"name", {W+"val": sid})
    parts["word/styles.xml"] = E.tostring(styles)
    doc = E.fromstring(parts[DOC])
    body = doc.find(W+"body")
    boundary = next(p for p in body if text(p) == "Pump Handbook")
    for p in list(body)[:body.index(boundary)]:
        body.remove(p)
    for sdt in list(boundary.iter(W+"sdt")):
        sdt.getparent().remove(sdt)
    for kind in ("Header", "Footer"):
        key = "word/pilot"+kind+".xml"
        story = E.fromstring(parts[key])
        story.clear()
        for _ in range(2):
            p = E.SubElement(story, W+"p")
            E.SubElement(E.SubElement(p, W+"pPr"), W+"pStyle", {W+"val": roles[kind+"Marking"]})
            run(p, "EXAMPLE")
        parts[key] = E.tostring(story)
    title = E.Element(W+"p")
    E.SubElement(E.SubElement(title, W+"pPr"), W+"pStyle", {W+"val": roles["CoverTitle"]})
    run(title, "Test ")
    run(title, "Guide")
    body.insert(0, title)
    table = E.Element(W+"tbl")
    body.insert(1, table)
    grid = E.SubElement(table, W+"tblGrid")
    for _ in range(3):
        E.SubElement(grid, W+"gridCol", {W+"w": "2400"})
    for i, values in enumerate([["RELEASE DATE:", "DOCUMENT NUMBER:", "RELEASE/REVISION:"],
                                ["May", "DEMO-111", "Rev 1"]]):
        row = E.SubElement(table, W+"tr")
        for value in values:
            p = E.SubElement(E.SubElement(row, W+"tc"), W+"p")
            if not i:
                E.SubElement(E.SubElement(p, W+"pPr"), W+"pStyle", {W+"val": roles["CoverColumnLabels"]})
            run(p, value)
    parts[DOC] = E.tostring(doc)
    return roles, parts


def test(cli, root):
    shell = root/"shell.docx"
    subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], check=True, cwd=ROOT)
    profile = root/"styles.json"

    def export(doc, name, error=None):
        project = root/name
        result = invoke(cli, root, ["export", doc, project, "--split", "2"])
        if error:
            require(result.returncode != 0 and error in result.stderr and not project.exists(), result.stderr)
        else:
            require(result.returncode == 0, result.stderr)
        return project

    os.environ.pop("ROUNDTRIP_STYLES", None)
    for prefix in ["First", "Renamed"]:
        roles, parts = sample(shell, prefix)
        doc = root/(prefix+".docx")
        save(parts, doc)
        if prefix == "First":
            assert "DEMO-111" not in (export(doc, "default")/"document.md").read_text()
        else:
            export(doc, "stale", "FirstName")
        profile.write_text(json.dumps(roles))
        os.environ["ROUNDTRIP_STYLES"] = str(profile)
        project = export(doc, prefix)
        path = project/"document.md"
        md = path.read_text(encoding="utf8")
        for line in ['title: "Test Guide"', 'document_number: "DEMO-111"', 'revision: "Rev 1"', 'marking: "EXAMPLE"']:
            require(line in md, "Missing "+line)
        if prefix == "First":
            baseline = authored(project)
        else:
            assert baseline == authored(project)
        path.write_text(md.replace("mode: normalize", "mode: restructure").replace("Test Guide", "New Guide").replace("DEMO-111", "DEMO-222")
                        .replace("Rev 1", "Rev 2").replace("EXAMPLE", "UPDATED"), encoding="utf8")
        output = root/(prefix+"-final.docx")
        result = invoke(cli, root, ["import", project, output, "-Final"])
        require(result.returncode == 0, result.stderr)
        with ZipFile(output) as z:
            for kind in ("Header", "Footer"):
                assert text(E.fromstring(z.read("word/pilot"+kind+".xml"))) == "UPDATEDUPDATED"
            assert "May" in text(E.fromstring(z.read(DOC)))
        again = export(output, prefix+"-again")
        assert (again/"document.md").read_text() == path.read_text().replace("mode: restructure", "mode: normalize")
        conflict = parts.copy()
        conflict["word/pilotFooter.xml"] = conflict["word/pilotFooter.xml"].replace(b"EXAMPLE", b"OTHER", 1)
        save(conflict, doc)
        draft = export(doc, prefix+"-conflict")
        assert "marking:" not in (draft/"document.md").read_text()
        assert "Conflicting marking" in (draft/"export-report.md").read_text()
        refused = root/(prefix+"-refused.docx")
        result = invoke(cli, root, ["import", draft, refused, "-Final"])
        require(result.returncode != 0 and not refused.exists() and "marking" in result.stderr, result.stderr)
        xml = E.fromstring(parts[DOC])
        body = xml.find(W+"body")
        merged = E.fromstring(parts[DOC])
        cell = merged.find(".//"+W+"tbl/"+W+"tr/"+W+"tc")
        props = E.Element(W+"tcPr")
        E.SubElement(props, W+"gridSpan", {W+"val": "2"})
        cell.insert(0, props)
        save({**parts, DOC: E.tostring(merged)}, doc)
        export(doc, prefix+"-merged", "aligned cover columns")
        body.insert(0, E.fromstring(E.tostring(body[0])))
        parts[DOC] = E.tostring(xml)
        save(parts, doc)
        export(doc, prefix+"-duplicate", "multiple")
        print("PASS", prefix)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        test(cli, Path(tmp).resolve())
