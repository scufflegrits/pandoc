"""P0.1 synthetic SIP controls. --targets also checks diagnostic improvements."""
import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as E

from check_assembly import ROOT, invoke, require
from check_appendix_captions import complex_field
from check_reconstruction import DOC, W, field, run, save, text


def para(style, value=""):
    p = E.Element(W+"p")
    E.SubElement(E.SubElement(p, W+"pPr"), W+"pStyle", {W+"val": style})
    if value:
        run(p, value)
    return p


def caption(chapter, number, title, variant=""):
    p = para("Caption", "" if variant == "no-label" else "Table ")
    if variant == "typed":
        run(p, str(chapter))
    else:
        field(p, r"STYLEREF 1 \s", str(chapter))
    run(p, "-")
    if variant == "missing-seq":
        run(p, str(number))
    else:
        field(p, r"SEQ Table \* ARABIC \s 1", str(number))
    if variant == "reversed":
        first, second = p.findall(W+"fldSimple")
        first.addprevious(second)
    if variant == "extra":
        field(p, "REF Rt_tbl_parts", "1")
    if title:
        run(p, ("   " if variant == "separator" else "  ")+title)
    for f in list(p.iter(W+"fldSimple")):
        complex_field(f)
    return p


def fixture(name, path):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {key: z.read(key) for key in z.namelist()}
    tree = E.fromstring(parts[DOC])
    body = tree[0]
    image, target, table = body[10], body[18], body[25]
    require(image.find(".//"+W+"drawing") is not None and "Seal" in text(table), "Handbook drift")
    if name in ("commands", "image", "field", "bookmark", "nested", "live-figure", "two-images", "nested-ref", "hyperlink", "combined"):
        cells = table.findall(W+"tr")[1].findall(W+"tc")
        for literal in (r"cd \\<HOST>\Kit", r".\Setup.ps1", "https://example.invalid/<SITE>"):
            cells[0].append(para("Normal", literal))
        if name in ("nested", "nested-ref"):
            nested = deepcopy(table)
            if name == "nested-ref":
                field(nested.findall(W+"tr")[1].findall(W+"tc")[1].find(W+"p"), "REF Rt_tbl_parts", "B1-1")
            cells[0].append(nested)
            cells[0].append(para("Normal"))
        elif name != "commands":
            picture = para("Normal")
            picture.append(deepcopy(next(r for r in image.iter(W+"r") if r.find(W+"drawing") is not None)))
            picture.find(".//{*}docPr").set("id", "501")
            cells[1 if name == "live-figure" else 0].append(picture)
            if name == "live-figure":
                figure = para("Caption", "Figure ")
                field(figure, r"STYLEREF 1 \s", "2")
                run(figure, "-")
                field(figure, r"SEQ Figure \* ARABIC \s 1", "1")
                run(figure, "  Configuration")
                for f in list(figure.iter(W+"fldSimple")):
                    complex_field(f)
                cells[1].append(figure)
            if name == "two-images":
                second = deepcopy(picture)
                second.find(".//{*}docPr").set("id", "502")
                cells[1].append(second)
        other = cells[1].find(W+"p")
        if name in ("field", "nested", "combined"):
            field(other, "REF Rt_tbl_parts", "B1-1")
        if name in ("hyperlink", "combined"):
            link = E.SubElement(other, W+"hyperlink", {W+"anchor": "Rt_tbl_parts"})
            run(link, "Parts")
        if name == "bookmark":
            E.SubElement(other, W+"bookmarkStart", {W+"name": "Rt_step", W+"id": "502"})
            run(other, "Step")
            E.SubElement(other, W+"bookmarkEnd", {W+"id": "502"})
    elif name in ("restart", "blank") or CASES[name][0] in CAPTION_CODES:
        before = body[19]
        # Insert all preceding captions so the chapter transition is real.
        for i in range(1, 18):
            before.addprevious(caption(3, i, "Parts"))
            before.addprevious(deepcopy(table))
        for depth in (1, 2, 3):
            before.addprevious(para("Heading"+str(depth), "Installation "+str(depth)))
        before.addprevious(caption(4, 1, "" if name == "untitled" else "Configuration", name))
        if name in ("blank", "duplicate"):
            before.addprevious(para("BodyText"))
        if name == "blank":
            before.addprevious(para("Caption", "  "))
        if name == "intervening":
            before.addprevious(para("BodyText", "Read these instructions."))
        if name == "duplicate":
            before.addprevious(caption(4, 2, "[caption needed]"))
        if name != "orphan":
            before.addprevious(deepcopy(table))
    elif name in ("portrait", "landscape", "continuous", "appendix-break", "supported"):
        # Before SupplementTitle the break is an appendix boundary, not an interior break.
        boundary = target if name == "appendix-break" else body[15]
        orientation = "landscape" if name == "landscape" else "portrait"
        sect = E.SubElement(boundary.find(W+"pPr"), W+"sectPr")
        # The following section determines how it starts, even when its
        # properties are stored at the very end of the document.
        E.SubElement(sect, W+"type", {W+"val": "oddPage"})
        if name == "continuous":
            E.SubElement(body[-1], W+"type", {W+"val": "continuous"})
        if name in ("supported", "appendix-break"):
            E.SubElement(body[-1], W+"pgSz", {W+"orient": "landscape"})
        if name == "supported":
            middle = E.SubElement(body[17].find(W+"pPr"), W+"sectPr")
            E.SubElement(middle, W+"pgSz", {W+"orient": "landscape"})
        width, height = ("12240", "15840") if orientation == "portrait" else ("15840", "12240")
        E.SubElement(sect, W+"pgSz", {W+"w": width, W+"h": height, W+"orient": orientation})
    elif name == "missing-target":
        field(target, "REF Rt_missing", "1")
    elif name == "mixed-edits":
        for i, tag in enumerate(("ins", "del", "moveFrom", "moveTo", "ins")):
            edit = E.SubElement(target, W+tag, {W+"id": str(510+i), W+"author": "PrivateReviewer"})
            if tag in ("del", "moveFrom"):
                E.SubElement(E.SubElement(edit, W+"r"), W+"delText").text = "RemovedSecret"
            else:
                run(edit, " updated")
    elif name in ("pPrChange", "rPrChange", "offset"):
        if name == "offset":
            extra = para("Heading1", "Unnumbered preface")
            num = E.SubElement(extra.find(W+"pPr"), W+"numPr")
            E.SubElement(num, W+"numId", {W+"val": "0"})
            body[7].addprevious(extra)
        kind = "rPr" if name == "rPrChange" else "pPr"
        props = target.find(W+"pPr")
        if kind == "rPr":
            props = E.Element(W+"rPr")
            target.find(W+"r").insert(0, props)
        change = E.SubElement(props, W+kind+"Change", {W+"id": "503", W+"author": "Tester"})
        previous = E.SubElement(change, W+kind)
        if kind == "rPr":
            E.SubElement(previous, W+"b")
        else:
            E.SubElement(previous, W+"jc", {W+"val": "center"})
    else:
        raise ValueError(name)
    parts[DOC] = E.tostring(tree)
    save(parts, path)


# Expected diagnostic and evidence in the finding itself. An empty code
# denotes a clean control for the diagnostics below.
CAPTION_CODES = {"DOCX021", "DOCX022", "DOCX025"}
CASES = {
    "commands": ("", ()),
    "image": ("DOCX301", ("image", "row 2", "cell 1")),
    "field": ("DOCX006", ("image", "ref", "row 2", "cell 2")),
    "hyperlink": ("DOCX006", ("image", "hyperlink", "row 2, cell 2")),
    "combined": ("DOCX006", ("image", "hyperlink", "ref field", "row 2, cell 2")),
    "bookmark": ("DOCX006", ("image", "bookmark", "row 2", "cell 2")),
    "nested": ("DOCX006", ("nested", "ref", "row 2", "cell 2")),
    "live-figure": ("DOCX006", ("image", "row 2, cell 2, paragraph 2", "styleref",
                                "seq figure", "row 2, cell 2, paragraph 3")),
    "two-images": ("DOCX301", ("image", "row 2, cell 1", "row 2, cell 2")),
    "nested-ref": ("DOCX006", ("nested", "row 2, cell 1", "row 2, cell 2", "ref")),
    "restart": ("", ()),
    "blank": ("", ()),
    "duplicate": ("DOCX025", ("caption", "another caption")),
    "typed": ("DOCX021", ("styleref",)),
    "extra": ("DOCX021", ("extra", "ref")),
    "untitled": ("DOCX022", ("title is missing",)),
    "separator": ("DOCX022", ("spaces",)),
    "missing-seq": ("DOCX021", ("missing", "seq table")),
    "reversed": ("DOCX021", ("order", "styleref", "seq table")),
    "no-label": ("DOCX021", ("visible", "label")),
    "intervening": ("DOCX025", ("text",)),
    "orphan": ("DOCX025", ("heading",)),
    "missing-target": ("DOCX035", ("rt_missing",)),
    "appendix-break": ("", ()),
    "supported": ("", ()),
    "continuous": ("DOCX007", ("continuous", "maintenance")),
    "portrait": ("DOCX007", ("portrait", "next page", "8.5 x 11 in", "maintenance")),
    "landscape": ("DOCX007", ("landscape", "next page", "11 x 8.5 in", "maintenance")),
    "pPrChange": ("DOCX201", ("paragraph formatting",)),
    "rPrChange": ("DOCX201", ("character formatting",)),
    "offset": ("DOCX201", ("paragraph formatting",)),
    "mixed-edits": ("DOCX201", ("insertion", "deletion", "moved from", "moved to")),
}


def check(cli, folder, name):
    src = folder/"source.docx"
    fixture(name, src)
    original = src.read_bytes()
    result = invoke(cli, folder, ["lint", src, "--report", "issues.json", "--report", "issues.html",
                                  "--annotate", "review.docx"])
    code, evidence = CASES[name]
    blocked = code in {"DOCX006", "DOCX007", "DOCX021", "DOCX022", "DOCX025", "DOCX035"}
    require(result.returncode == int(blocked), name+" unexpected exit: "+result.stderr+result.stdout[:400])
    require(src.read_bytes() == original, name+" changed input")
    report = json.loads((folder/"issues.json").read_bytes())
    findings = report["findings"]
    expected = [code] if code else []
    if name == "duplicate":
        expected.append("DOCX106")
    if name in ("intervening", "no-label"):
        expected.append("DOCX107")
    actual = [f["code"] for f in findings]
    require(sorted(actual) == sorted(expected), f"{name}: unexpected diagnostics {actual}")
    expected_count = {"landscape": 1, "supported": 2, "appendix-break": 1}.get(name, 0)
    require(report.get("landscapeSections") == expected_count, name+" wrong landscape section count")
    for output in (result.stdout, (folder/"issues.html").read_text(encoding="utf8")):
        require(f"Landscape sections: {expected_count}" in output, name+" missing layout summary")
    if not code:
        return []
    finding = next(f for f in findings if f["code"] == code)
    if name in ("duplicate", "typed", "extra", "untitled"):
        require("4.1.1 Installation 3" in finding["section"] and
                finding["excerpt"].startswith("Table 4-1"), name+" wrong caption")
    if name == "duplicate":
        require("[caption needed]" in next(f["excerpt"] for f in findings if f["code"] == "DOCX106"),
                "Placeholder was not distinguished from original caption")
    require(code in result.stdout and code in (folder/"issues.html").read_text(encoding="utf8"), name)
    if code != "DOCX301":
        with ZipFile(folder/"review.docx") as z:
            notes = E.fromstring(z.read("word/comments.xml"))
            ids = {c.get(W+"id") for c in notes if code in text(c)}
            anchor = E.fromstring(z.read(DOC))[0][finding["block"]-1]
            require(any(r.get(W+"id") in ids for r in anchor.iter(W+"commentReference")),
                    name+" missing or misplaced annotation")
            if name == "live-figure":
                p = anchor.findall(W+"tr")[1].findall(W+"tc")[1].findall(W+"p")[2]
                require(any(r.get(W+"id") in ids for r in p.iter(W+"commentReference")),
                        "DOCX006 must annotate the caption rather than the first cell")
    if code == "DOCX007":
        require(finding["block"] == 16 and "Safety checks" in finding["section"], name+" wrong boundary")
        require("odd page" not in finding["issue"].lower(), name+" used previous section start")
    if code == "DOCX201":
        require("Maintenance" in finding["section"] and "Safety checks" in finding["section"]
                and "Paragraph 1" in finding["location"] and "Disconnect power" in finding["excerpt"],
                name+" lost the affected paragraph")
        require("Show Markup" in finding["fix"], name+" missing Word review instructions")
        if name == "mixed-edits":
            require("PrivateReviewer" not in json.dumps(report) and "RemovedSecret" not in json.dumps(report),
                    "Revision metadata or deleted text leaked into report")
            require(finding["issue"].lower().count("insertion") == 1, "Repeated insertion type")
    if code in CAPTION_CODES or code in ("DOCX007", "DOCX201"):
        comment = next(text(c) for c in notes if code in text(c))
        for output in (finding["issue"], result.stdout, (folder/"issues.html").read_text(encoding="utf8"), comment):
            require(all(term in output.lower() for term in evidence), name+" missing diagnostic evidence")
    if code in ("DOCX006", "DOCX301"):
        require("Spare parts" in finding["location"], name+" missing stored table caption")
        outputs = [result.stdout, (folder/"issues.html").read_text(encoding="utf8")]
        if code == "DOCX006":
            outputs.append(text(notes))
        for output in outputs:
            require(all(term in output.lower() for term in evidence), name+" missing report evidence")
            require("table-0000000000000000" not in output, "Internal placeholder in report")
    if name == "offset":
        require("Maintenance" in finding["section"] and "Safety checks" in finding["section"], name)
        require("Disconnect power" in finding["excerpt"], "Heading offset lost the original paragraph")
        print("Inferred heading (Word numbering requires P1):", finding["section"])
    detail = (finding["location"]+" "+finding["issue"]).lower()
    return [term for term in evidence if term not in detail]


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--targets", action="store_true", help="Also require planned diagnostic details")
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    os.environ.pop("ROUNDTRIP_STYLES", None)
    gaps = []
    for name in CASES:
        with TemporaryDirectory() as tmp:
            missing = check(cli, Path(tmp).resolve(), name)
        if missing:
            require(CASES[name][0] not in ("DOCX006", "DOCX301"), name+" missing protection evidence")
            gaps.append(name)
            print("MISSING", name, ", ".join(missing))
        else:
            print("PASS", name)
    print(f"{len(CASES)} controls passed, {len(gaps)} diagnostic gaps")
    if args.targets and gaps:
        raise SystemExit(1)
