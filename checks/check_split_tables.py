"""Repair only unambiguous continuations without altering the input DOCX."""
import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET

from check_assembly import ROOT, invoke
from check_reconstruction import DOC, W, save, text, run


def fixture(path, case, size=2):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    tree = ET.fromstring(parts[DOC])
    body = tree[0]
    # The shared Handbook has an unstyled cover table and two out-of-order
    # numbering definitions. Keep this regression fixture schema-valid.
    cover = body.find(W+"tbl")
    if cover.find(W+"tblPr") is None:
        cover.insert(0, ET.Element(W+"tblPr"))
    styles = ET.fromstring(parts["word/styles.xml"])
    for props in styles.iter(W+"pPr"):
        num = props.find(W+"numPr")
        lines = props.find(W+"keepLines")
        if num is not None and lines is not None and props.index(num)<props.index(lines):
            lines.addnext(num)
    parts["word/styles.xml"] = ET.tostring(styles)
    if size > 2:
        # Add a live List of Tables to the synthetic front matter for Word.
        listing = ET.Element(W+"p")
        field = ET.SubElement(listing, W+"fldSimple", {W+"instr": r' TOC \c "Table" \h '})
        run(field, "Update table list")
        body[6].addprevious(listing)
    table = body.findall(W+"tbl")[-1]
    header, template = table.findall(W+"tr")
    table.remove(template)
    header.remove(header.find(W+"trPr"))
    for t, value in zip(header.iter(W+"t"), ["Step", "Instruction"]):
        t.text = value
    if case == "automatic":
        header.find(".//"+W+"t").text = "Item"
    if case == "uncaptioned":
        for index in (24,13):
            body.remove(body[index])
    empty = deepcopy(table)
    for n in range(1, size*(3 if case=="chain" else 2)+1):
        if n in (size+1, 2*size+1) and case != "one":
            p = ET.Element(W+"p")
            if case == "section":
                ET.SubElement(ET.SubElement(p, W+"pPr"), W+"sectPr")
            elif case == "text":
                run(p, "Other instructions")
            elif case == "bookmark":
                ET.SubElement(p, W+"bookmarkStart", {W+"id":"851", W+"name":"gap"})
                ET.SubElement(p, W+"bookmarkEnd", {W+"id":"851"})
            elif case == "line":
                ET.SubElement(ET.SubElement(p, W+"r"), W+"br")
            elif case not in ("blank","bullets"):
                ET.SubElement(ET.SubElement(p, W+"r"), W+"br", {W+"type":"page"})
            body[-1].addprevious(p)
            if case == "caption":
                run(p, "Table 2-2  Independent instructions")
            table = deepcopy(empty)
            body[-1].addprevious(table)
            if case == "line":
                table.find(".//"+W+"r").insert(0, ET.Element(W+"lastRenderedPageBreak"))
            if case == "marked":
                p = table.find(".//"+W+"p")
                p.insert(1, ET.Element(W+"bookmarkStart", {W+"id":"852", W+"name":"anchor"}))
                ET.SubElement(p, W+"bookmarkEnd", {W+"id":"852"})
            if case == "width":
                table.find(".//"+W+"gridCol").set(W+"w","2500")
            if case == "different":
                table.findall(".//"+W+"t")[1].text = "Other"
            if case in ("no-header","bullets"):
                table.remove(table.find(W+"tr"))
        row = deepcopy(template)
        values = row.findall(".//"+W+"t")
        values[0].text = str(n if case != "restart" or n <= size else n-size)
        values[1].text = f"Action {n:03d}"
        if case == "automatic":
            values[0].text = ""
            props = row.find(".//"+W+"pPr")
            num = ET.SubElement(props,W+"numPr")
            ET.SubElement(num,W+"numId",{W+"val":"1"})
        if case=="bullets" and n==size+1:
            cell = row.findall(W+"tc")[1]
            p = cell.find(W+"p")
            props = p.find(W+"pPr")
            if props is None:
                props = ET.Element(W+"pPr")
                p.insert(0, props)
            num = ET.SubElement(props,W+"numPr")
            ET.SubElement(num,W+"ilvl",{W+"val":"0"})
            ET.SubElement(num,W+"numId",{W+"val":"1102"})
            other = deepcopy(p)
            other.find(".//"+W+"t").text = "Close panel"
            cell.append(other)
            r = p.find(W+"r")
            ET.SubElement(r,W+"br")
            ET.SubElement(r,W+"t").text = "Inspect valve"
        table.append(row)
    parts[DOC] = ET.tostring(tree)
    save(parts, path)


def test(cli, root):
    def execute(*args, codes=(0,)):
        result = invoke(cli, root, list(args))
        assert result.returncode in codes, (args, result.stdout, result.stderr)
    for case in ["no-header","bullets","line","automatic","chain","uncaptioned","marked","page","blank","section","restart","width","bookmark","different","one","text","caption"]:
        source = root/(case+".docx")
        fixture(source, case)
        original = source.read_bytes()
        report = source.with_suffix(".json")
        execute("lint",source,"--report",report,codes=(0,1))
        rows = json.loads(report.read_bytes())["findings"]
        codes = [r["code"] for r in rows if r["code"] in ("DOCX112","DOCX113","DOCX107")]
        join = case in ("page","blank","line","chain","uncaptioned","no-header","bullets")
        review = case in ("automatic","marked","section","restart","width","bookmark","different")
        expected = ["DOCX112"] if join else ["DOCX113"] if review else ["DOCX107"] if case=="text" else []
        if case=="chain":
            expected = ["DOCX112","DOCX112"]
        if case=="uncaptioned":
            expected = ["DOCX107","DOCX112"]
        assert codes == expected, (case, codes, expected)
        if join or review:
            issue = next(r for r in rows if r["code"] in ("DOCX112","DOCX113"))
            assert "tables 1 and 2" in issue["issue"].lower()
            if case in ("page","section"):
                assert case+" break" in issue["issue"].lower()
        if case in ("section","caption","bookmark","automatic","marked"):
            assert source.read_bytes() == original
            print("PASS lint",case)
            continue
        for mode, flags in [("single", []), ("split", ["--split","2"])]:
            project = root/(case+mode)
            execute("export",source,project,*flags)
            snapshot = project/(".roundtrip" if flags else ".")/"source.docx"
            assert original == source.read_bytes() == snapshot.read_bytes()
            logs = (project/"export-report.md").read_text(encoding="utf8")
            assert ("DOCX112" in logs) == join
            assert ("DOCX113" in logs) == review
            assert logs.count("DOCX112") == (2 if case=="chain" else int(join))
            md, = [p for p in project.rglob("*.md") if p.name != "export-report.md" and "Action 001" in p.read_text(encoding="utf8")]
            content = md.read_text(encoding="utf8")
            assert ("<!-- no caption -->" in content) == (case == "uncaptioned" or (not join and case != "one")), (case, content)
            if not join:
                if review:
                    assert content.count("Action 004") == 1
                continue
            if case == "page":
                if flags:
                    outline = project/"document.md"
                    outline.write_text(outline.read_text(encoding="utf8").replace("mode: normalize","mode: restructure"), encoding="utf8")
                md.write_text(content.replace("Action 003","Updated action"), encoding="utf8")
                edited = root/(case+mode+"-edited.docx")
                execute("import",project,edited,"-Final")
                with ZipFile(edited) as z:
                    doc = text(ET.fromstring(z.read(DOC)))
                    assert doc.count("Updated action") == 1 and "Action 003" not in doc
                md.write_text(content, encoding="utf8")
            captions = int(case != "uncaptioned")
            assert content.count("Instruction")==1 and content.count("Spare parts")==captions
            if case=="bullets":
                assert "- Action 003<br>Inspect valve<br>- Close panel" in content, content
            end = 7 if case == "chain" else 5
            assert all(content.count(f"Action {n:03d}") == 1 for n in range(1,end))
            for cycle in range(2):
                out = root/f"{case}{mode}{cycle}.docx"
                execute("import",project,out,"-Final")
                with ZipFile(out) as z:
                    body = ET.fromstring(z.read(DOC))[0]
                tables = [t for t in body.findall(W+"tbl") if "Action" in text(t)]
                assert len(tables)==1
                tr = tables[0].findall(W+"tr")
                assert tr[0].find(W+"trPr/"+W+"tblHeader") is not None
                if case=="bullets":
                    paras = tr[3].findall(W+"tc")[1].findall(W+"p")
                    assert [text(p) for p in paras]==["Action 003Inspect valve","Close panel"]
                    assert all(p.find(".//"+W+"numId") is not None for p in paras)
                    assert all(p.find(".//"+W+"pStyle").get(W+"val")=="Compact" for p in paras)
                    assert len(paras[0].findall(".//"+W+"br"))==1
                    assert not paras[1].findall(".//"+W+"br")
                assert [[text(c) for c in row.findall(W+"tc")] for row in tr] == [
                    ["Step","Instruction"], *[[str(n), f"Action {n:03d}"+("Inspect valveClose panel" if case=="bullets" and n==3 else "")] for n in range(1,end)]]
                assert sum("Spare parts" in text(p) for p in body.findall(W+"p"))==captions
                if cycle == 0:
                    project = root/(case+mode+"-repeat")
                    execute("export",out,project,*flags)
                    assert "DOCX112" not in (project/"export-report.md").read_text(encoding="utf8")
        print("PASS",case)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    os.environ.pop("ROUNDTRIP_STYLES", None)
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        root = (args.review_dir or Path(tmp)).resolve()
        if args.review_dir:
            root.mkdir()
            fixture(root/"long.docx", "page", 40)
            for mode, flags in [("single", []), ("split", ["--split", "2"])]:
                project = root/("long-"+mode)
                for args in (["export", root/"long.docx", project, *flags],
                             ["import", project, root/("long-"+mode+".docx"), "-Final"]):
                    result = invoke(cli, root, args)
                    assert result.returncode == 0, result.stderr
                with ZipFile(root/("long-"+mode+".docx")) as z:
                    tables = ET.fromstring(z.read(DOC))[0].findall(W+"tbl")
                    assert len(tables)==2
                    rows = tables[-1].findall(W+"tr")
                    assert len(rows)==81 and rows[0].find(W+"trPr/"+W+"tblHeader") is not None
                    assert [text(r.findall(W+"tc")[1]) for r in rows[1:]] == [f"Action {n:03d}" for n in range(1,81)]
        test(cli, root)
