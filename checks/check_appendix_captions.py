"""Phase 5B.5. Test live fields independently of their cached numbers."""
import argparse
from copy import deepcopy
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET
from check_assembly import ROOT, invoke, require
from check_reconstruction import DOC, W, save


def complex_field(simple):
    def marker(kind):
        r = ET.Element(W+"r")
        ET.SubElement(r, W+"fldChar", {W+"fldCharType": kind})
        simple.addprevious(r)
    marker("begin")
    code = simple.get(W+"instr")
    for chunk in (code[:4], code[4:]):
        r = ET.Element(W+"r")
        ET.SubElement(r, W+"instrText", {"{http://www.w3.org/XML/1998/namespace}space": "preserve"}).text = chunk
        simple.addprevious(r)
    marker("separate")
    simple.addprevious(deepcopy(simple[0]))
    marker("end")
    simple.getparent().remove(simple)


def fixture(root, mode):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    tree = ET.fromstring(parts[DOC])
    b = tree[0]
    image, figure, heading, table = b[10], b[11], b[23], b[24]
    b[-1].addprevious(image)
    b[-1].addprevious(figure)
    for caption, kind in [(table, "Table"), (figure, "Figure")]:
        first, second = caption.findall(W+"fldSimple")
        first.set(W+"instr", r" STYLEREF 1 \s ")
        first.find(".//"+W+"t").text = "3"
        second.set(W+"instr", f" SEQ {kind} "+r"\* ARABIC \s 1 ")
        if mode=="normal":
            title=list(caption.iter(W+"t"))[-1]
            title.text=" "+title.text.lstrip()
        if caption == figure:
            complex_field(first)
            complex_field(second)
    if mode == "wrong":
        heading[0][0].set(W+"val", "SupplementALevel1")
    elif mode == "missing":
        b.remove(heading)
    elif mode == "unmapped":
        extra = deepcopy(heading)
        for child in list(extra):
            if child.tag not in (W+"pPr", W+"r"):
                extra.remove(child)
        extra[0][0].set(W+"val", "ExampleNumberedSection")
        heading.addnext(extra)
        styles = ET.fromstring(parts["word/styles.xml"])
        style = deepcopy(styles.find(f"{W}style[@{W}styleId='SupplementALevel1']"))
        style.set(W+"styleId", "ExampleNumberedSection")
        style.find(W+"name").set(W+"val", "Example Numbered Section")
        styles.append(style)
        parts["word/styles.xml"] = ET.tostring(styles)
    elif mode == "sequence":
        table.findall(W+"fldSimple")[1].set(W+"instr", r" SEQ Figure \s 1 ")
    elif mode == "second":
        extra = deepcopy(b[19])
        extra[0][0].set(W+"val", "SupplementBLevel1")
        extra.find(".//"+W+"t").text = "Replacements"
        heading.addnext(extra)
    parts[DOC] = ET.tostring(tree)
    path = root/(mode+".docx")
    save(parts, path)
    return path


def test(cli, root):
    def run(*args, fail=False):
        r = invoke(cli, root, list(args))
        require(r.returncode == int(fail), str(args[:2])+": "+r.stdout+r.stderr)
        return r.stdout+r.stderr

    for mode in ["normal", "second", "wrong", "missing", "unmapped", "sequence"]:
        src = fixture(root, mode)
        before = src.read_bytes()
        unsafe = mode not in ("normal", "second")
        report = root/(mode+"-lint.json")
        run("lint", src, "--report", report, fail=unsafe)
        issues = json.loads(report.read_bytes())["findings"]
        affected = [f for f in issues if f["code"]=="DOCX024"]
        if unsafe:
            assert any(f["severity"]=="Error" for f in affected), issues
            assert "DOCX024" in run("export", src, root/mode, fail=True)
            assert not (root/mode).exists()
            print("PASS refused", mode)
            continue
        prefix = "B1" if mode=="normal" else "B2"
        assert len(affected)==2 and all(f["severity"]=="Warning" and prefix in f["issue"] for f in affected)
        for layout, flags in [("single", []), ("split", ["--split", "2"])]:
            name = mode+"-"+layout
            project = root/name
            run("export", src, project, *flags)
            review = (project/"export-report.md").read_text(encoding="utf8")
            assert review.count("DOCX024")==2 and prefix in review, review
            out = root/(name+".docx")
            summary = root/(name+".json")
            log = run("import", project, out, *(["--report", summary] if flags else []), "-Final")
            if flags:
                corrections = [x for x in json.loads(summary.read_bytes())["changes"]
                               if x["kind"]=="corrected" and "DOCX024" in x["reason"]]
                assert {c["target"] for c in corrections}=={"tbl-parts","fig-layout"}, corrections
            else:
                assert log.count("DOCX024")==2, log
            with ZipFile(out) as z:
                body = ET.fromstring(z.read(DOC))[0]
            for kind in ("Table","Figure"):
                seq, = [f for f in body.iter(W+"fldSimple")
                        if f.get(W+"instr","").strip()=="SEQ "+kind+r" \* ARABIC"]
                field = seq.getparent().find(W+"fldSimple")
                assert field.get(W+"instr").strip()==r'STYLEREF "Supplement B Level 1" \n'
                assert field.find(".//"+W+"t").text==prefix and seq.find(".//"+W+"t").text=="1"
            assert "DOCX024" not in run("lint", out)
            print("PASS", name, "caption fields, reporting and clean re-lint")
        assert src.read_bytes()==before


if __name__=="__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        if args.review_dir:
            args.review_dir.mkdir()
        test(cli, (args.review_dir or Path(tmp)).resolve())
