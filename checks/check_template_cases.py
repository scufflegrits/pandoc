"""Phase 5B synthetic cases. --baseline pins the pre-5B.2 failure."""
import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile
from lxml import etree as ET
from check_assembly import ROOT, invoke, require
from check_reconstruction import DOC, W, save

STYLES = "word/styles.xml"
NAMES = ["_Hlk5001", "_Toc5002", "_Toc5003", "_Toc5004", "_Ref5005"]


def text(node):
    return "".join(t.text or "" for t in node.iter(W+"t"))


def mark(p, i):
    p.append(ET.Element(W+"bookmarkStart", {W+"id": str(700+i), W+"name": NAMES[i]}))


def end(i):
    return ET.Element(W+"bookmarkEnd", {W+"id": str(700+i)})


def boundary(body):
    first, title, detail = body[18], body[19], body[21]
    mark(first, 0)
    first.insert(1, first[-1])
    table = deepcopy(body[25])
    table.find(".//"+W+"t").text = "Tool"
    blank = ET.Element(W+"p")
    ET.SubElement(ET.SubElement(blank, W+"pPr"), W+"pStyle", {W+"val": "Normal"})
    for i in range(1, 5):
        mark(blank, i)
        (title if i <= 2 else detail).append(end(i))
    br = ET.Element(W+"p")
    ET.SubElement(br, W+"pPr").append(deepcopy(body[-1]))
    for item in (table, blank, end(0), br):
        title.addprevious(item)
    return blank, br, table


def partial_ranges(body):
    title, detail = body[19], body[21]
    blank, br, table = boundary(body)
    # Two ranges end after "Appendix A". Two end before the first
    # character of the second of two matching paragraphs.
    title.find(".//"+W+"t").text = "Appendix A"
    title.find(W+"r").insert(0, ET.Element(W+"lastRenderedPageBreak"))
    ET.SubElement(ET.SubElement(title, W+"r"), W+"t").text = " – Test Data"
    for e in detail.findall(W+"bookmarkEnd")[::-1]:
        detail.insert(1, e)
    other = deepcopy(detail)
    for e in other.findall(W+"bookmarkEnd"):
        other.remove(e)
    detail.addprevious(other)
    after = deepcopy(other)
    after.find(".//"+W+"t").text = "Record observations."
    detail.addnext(after)
    return blank, br, table


def verify(body, partial=False):
    # Names, content and positions are independent of Word's numeric IDs.
    starts = []
    ends = []
    for name in NAMES:
        start, = body.findall(f".//{W}bookmarkStart[@{W}name='{name}']")
        finish, = body.findall(f".//{W}bookmarkEnd[@{W}id='{start.get(W+'id')}']")
        starts.append(start.getparent())
        ends.append(finish)
    blank = starts[1]
    assert starts[1:] == [blank]*4 and not text(blank)
    assert text(starts[0]) == "Disconnect power before servicing."
    assert starts[0].getnext() == blank.getprevious()
    assert blank.getprevious().tag == W+"tbl" and text(blank.getprevious()) == "ToolQuantitySeal2"
    assert blank.getnext() == ends[0]
    br = ends[0].getnext()
    assert br.find(W+"pPr/"+W+"sectPr") is not None and not text(br)
    assert text(br.getnext()) == "Appendix A – Test Data"
    for e, expected in zip(ends[1:], ["Appendix A – Test Data"]*2 + ["No leaks observed."]*2):
        if e.getparent() == body:
            assert partial and expected == "No leaks observed."
            following = next(x for x in e.itersiblings() if x.tag != W+"bookmarkEnd")
            assert text(following) == expected and text(following.getnext()) == "Record observations."
            continue
        assert text(e.getparent()) == expected
        prefix = "".join(text(s) for s in reversed(list(e.itersiblings(preceding=True))))
        if partial:
            assert prefix == ("Appendix A" if expected.startswith("Appendix") else "")
            if not prefix:
                assert text(e.getparent().getnext()) == "Record observations."
        else:
            assert prefix == expected


def test(cli, root, baseline):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    original = ET.fromstring(parts[DOC].replace(b"Safety checks", b"Startup checks", 1))

    def source(name, tree, styles=None):
        path = root/(name+".docx")
        data = dict(parts)
        data[DOC] = ET.tostring(tree)
        if styles is not None:
            data[STYLES] = ET.tostring(styles)
        save(data, path)
        return path

    def run(*args, fail=False):
        r = invoke(cli, root, list(args))
        require(r.returncode == int(fail), str(args[0])+": "+r.stdout+r.stderr)
        return r.stdout+r.stderr

    def lint(doc, *expected):
        report = doc.with_suffix(".json")
        run("lint", doc, "--report", report, fail=bool(expected))
        findings = json.loads(report.read_text(encoding="utf-8-sig"))["findings"]
        errors = [f for f in findings if f["severity"].lower() == "error"]
        assert [f["code"] for f in errors] == list(expected), errors
        return errors

    tree = deepcopy(original)
    tree[0][24].find(W+"fldSimple").set(W+"instr", r" STYLEREF 1 \s ")
    lint(source("chapter-caption", tree), *(["DOCX024"] if baseline else []))
    tree = deepcopy(original)
    tree[0][20][0][0].set(W+"val", "SupplementBLevel1")
    assert "DOCX012" in run("lint", source("wrong-letter", tree), fail=True)
    tree = deepcopy(original)
    twin = deepcopy(tree[0][20])
    for node in list(twin):
        if node.tag in (W+"bookmarkStart", W+"bookmarkEnd"):
            twin.remove(node)
    tree[0][21].addnext(twin)
    lint(source("duplicate", tree), *(["DOCX014"] if baseline else []))
    print("PASS duplicate, mismatched appendix and chapter caption diagnostics")

    for prefix in ("Example", "Renamed"):
        tree = deepcopy(original)
        styles = ET.fromstring(parts[STYLES])
        mapping = {}
        for role in ["SupplementTitle", "SupplementALevel1"]:
            new = mapping[role] = prefix+role
            style = styles.find(f"{W}style[@{W}styleId='{role}']")
            style.set(W+"styleId", new)
            style.find(W+"name").set(W+"val", new)
            for node in tree.iter(W+"pStyle"):
                if node.get(W+"val") == role:
                    node.set(W+"val", new)
        profile = root/(prefix+"-styles.json")
        profile.write_text(json.dumps(mapping))
        with patch.dict(os.environ, ROUNDTRIP_STYLES=str(profile)):
            lint(source(prefix, tree, styles))
            for level in range(2, 7):
                role = f"SupplementALevel{level}"
                style = deepcopy(styles.find(f"{W}style[@{W}styleId='{prefix}SupplementALevel1']"))
                style.set(W+"styleId", prefix+role)
                style.find(W+"name").set(W+"val", prefix+role)
                styles.append(style)
                mapping[role] = prefix+role
                h = deepcopy(tree[0][21])
                h[0][0].set(W+"val", prefix+role)
                h.find(".//"+W+"t").text = f"Depth {level}"
                tree[0].insert(20+level, h)
            profile.write_text(json.dumps(mapping))
            deep = source(prefix+"-deep", tree, styles)
            lint(deep)
            if baseline:
                assert "Unknown appendix style SupplementALevel3" in run("export", deep, root/prefix, fail=True)
            else:
                run("export", deep, root/prefix)
                assert "###### Depth 6" in (root/prefix/"body.md").read_text(encoding="utf-8")
    print("PASS equivalent renamed style profiles")

    tree = deepcopy(original)
    for i, label in enumerate(("Inlet", "Outlet")):
        tree[0][10].append(ET.fromstring(f"""<w:r xmlns:w="{W[1:-1]}" xmlns:v="urn:schemas-microsoft-com:vml">
        <w:pict><v:rect id="{label}" style="position:absolute;margin-left:{i*60}pt;width:55pt;height:18pt">
        <v:textbox><w:txbxContent><w:p><w:r><w:t>{label}</w:t></w:r></w:p></w:txbxContent></v:textbox>
        </v:rect></w:pict></w:r>"""))
    table = tree[0][25]
    for label in ("Components", "End of list"):
        row = deepcopy(table.findall(W+"tr")[-1])
        cell, extra = row.findall(W+"tc")
        row.remove(extra)
        ET.SubElement(cell[0], W+"gridSpan", {W+"val": "2"})
        cell.find(".//"+W+"t").text = label
        if label == "Components":
            table.find(W+"tr").addprevious(row)
        else:
            table.append(row)
    run("export", source("layout", tree), root/"layout")
    md = root/"layout"/"body.md"
    review = "<!-- review: 2 merged cells were split; check repeated values -->"
    contents = md.read_text(encoding="utf-8")
    assert review in contents
    rows = [[c.strip() for c in line.strip("|").split("|")]
            for line in contents.splitlines() if line.startswith("|")]
    assert rows[0] == ["Components"]*2 and rows[-1] == ["End of list"]*2
    md.write_text(contents.replace(review, ""), encoding="utf-8")
    run("import", root/"layout", root/"layout-out.docx", "-Final")
    with ZipFile(root/"layout-out.docx") as z:
        rebuilt = ET.fromstring(z.read(DOC))[0]
        image, = [p for p in rebuilt if p.find(".//"+W+"txbxContent") is not None]
        assert image.find(".//"+W+"drawing") is not None
        assert [text(t) for t in image.iter(W+"txbxContent")] == ["Inlet", "Outlet"]
        rows = rebuilt.findall(W+"tbl")[-1].findall(W+"tr")
        assert [[text(c) for c in r.findall(W+"tc") if text(c)] for r in rows] == [
            ["Components"]*2, ["Part", "Quantity"], ["Seal", "2"], ["End of list"]*2]
    print("PASS both image labels and merged row contents survive")

    tree = deepcopy(original)
    blank, br, table = boundary(tree[0])
    verify(tree[0])
    for name, node in [("no-break", br), ("no-table", table)]:
        parent, i = node.getparent(), node.getparent().index(node)
        parent.remove(node)
        lint(source(name, tree), "DOCX005")
        parent.insert(i, node)
    doc = source("overlap", tree)
    if baseline:
        error, = lint(doc, "DOCX005")
        assert "unique, unchanged paragraphs" in error["issue"]
        assert "unique, unchanged paragraphs" in run("export", doc, root/"blocked", fail=True)
        print("PASS reproduced DOCX005 at blank endpoint")
        return
    tree = deepcopy(original)
    blank, br, table = partial_ranges(tree[0])
    verify(tree[0], True)
    partial = source("partial", tree)
    # A repeated endpoint can be identified by a following live reference.
    # Its cached number and trailing spaces change during reconstruction.
    linked = deepcopy(tree)
    context = next(p for p in linked[0] if text(p) == "Record observations.")
    context.find(".//"+W+"t").text = "Record  observations. "
    field = ET.SubElement(context, W+"fldSimple", {W+"instr": r" REF Rt_tbl_parts \h "})
    ET.SubElement(ET.SubElement(field,W+"r"),W+"t").text = "Table 9-9"
    ET.SubElement(ET.SubElement(context,W+"r"),W+"t").text = "   "
    linked_doc = source("linked-context", linked)
    for name, flags in [("single", []), ("split", ["--split","2"])]:
        project = root/("context-"+name)
        run("export", linked_doc, project, *flags)
        target = project.with_suffix(".docx")
        run("import", project, target, "-Final")
        with ZipFile(target) as z:
            rebuilt = ET.fromstring(z.read(DOC))[0]
            for key in ("703","704"):
                marker, = rebuilt.findall(f".//{W}bookmarkEnd[@{W}id='{key}']")
                following = marker.getparent().getnext()
                assert "Rt_tbl_parts" in following.find(W+"fldSimple").get(W+"instr")
        if not flags:
            md = project/"body.md"
            original_text = md.read_text(encoding="utf8")
            md.write_text(original_text.replace("Record observations.", "Changed."),encoding="utf8")
            assert "endpoint" in run("import",project,root/"changed-context.docx","-Final",fail=True)
        print("PASS reference context", name)
    bad = blank[-1]
    bad.set(W+"id", "982")
    lint(source("missing-end", tree), "DOCX005")
    bad.set(W+"id", "704")
    # Desktop Word can serialize a paragraph-start endpoint between blocks.
    for i in (3, 4):
        finish, = tree[0].findall(f".//{W}bookmarkEnd[@{W}id='{700+i}']")
        finish.getparent().addprevious(finish)
    verify(tree[0], True)
    saved = source("saved", tree)
    for case in (doc, partial, saved):
        roundtrip(case, root, lint, run)


def roundtrip(doc, root, lint, run):
    lint(doc)
    for layout, flags in [("single", []), ("split", ["--split", "2"])]:
        layout = doc.stem+"-"+layout
        project = root/layout
        out = root/(layout+".docx")
        run("export", doc, project, *flags)
        run("import", project, out, "-Final")
        with ZipFile(out) as z:
            verify(ET.fromstring(z.read(DOC))[0], doc.stem != "overlap")
        run("export", out, root/(layout+"-again"), *flags)
        if not flags:
            md = project/"body.md"
            before = md.read_bytes()
            for old, new in [(b"Tool", b"Changed"), (b"Test Data", b"Other title")]:
                assert old in before
                md.write_bytes(before.replace(old, new))
                rejected = root/"unsafe.docx"
                assert "bookmark" in run("import", project, rejected, "-Final", fail=True).lower()
                assert not rejected.exists()
            if doc.stem != "overlap":
                # Deleting a repeated endpoint must not silently retarget
                # its ranges to the other copy beside the same context.
                md.write_bytes(before.replace(b"No leaks observed.", b"", 1))
                assert "bookmark" in run("import", project, rejected, "-Final", fail=True).lower()
                assert not rejected.exists()
            md.write_bytes(before)
        print("PASS", layout, "overlapping ranges and re-export")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    parser.add_argument("--baseline", action="store_true")
    parser.add_argument("--word-saved", type=Path,
                        help="Check a desktop Word refresh of partial-split.docx and rebuild it again")
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        if args.review_dir:
            args.review_dir.mkdir()
        os.environ.pop("ROUNDTRIP_STYLES", None)
        root = (args.review_dir or Path(tmp)).resolve()
        if args.word_saved:
            saved = args.word_saved.resolve()
            with ZipFile(saved) as z:
                verify(ET.fromstring(z.read(DOC))[0], True)
            for command in [["export", saved, root/"again", "--split", "2"],
                            ["import", root/"again", root/"again.docx", "-Final"]]:
                result = invoke(cli, root, command)
                require(result.returncode == 0, result.stdout+result.stderr)
            with ZipFile(root/"again.docx") as z:
                verify(ET.fromstring(z.read(DOC))[0], True)
            print("PASS desktop Word endpoints and second split rebuild")
        else:
            test(cli, root, args.baseline)
