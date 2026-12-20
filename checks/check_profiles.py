"""Phase 5B.3. Rename styles without changing the converter or authored content."""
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
NUM = "word/numbering.xml"


def fixture(root, prefix):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    body = ET.fromstring(parts[DOC].replace(b"Safety checks", b"Startup checks", 1))[0]
    styles = ET.fromstring(parts[STYLES])
    numbering = ET.fromstring(parts[NUM])
    levels = numbering.find(f"{W}abstractNum[@{W}abstractNumId='1002']")
    for level in range(2, 7):
        role = f"SupplementALevel{level}"
        if level > 2:
            style = deepcopy(styles.find(f"{W}style[@{W}styleId='SupplementALevel2']"))
            style.set(W+"styleId", role)
            style.find(W+"name").set(W+"val", f"Supplement A Level {level}")
            style.find(".//"+W+"ilvl").set(W+"val", str(level-1))
            styles.append(style)
            item = deepcopy(levels[1])
            item.set(W+"ilvl", str(level-1))
            item.find(W+"pStyle").set(W+"val", role)
            item.find(W+"lvlText").set(W+"val", "A"+".".join(f"%{i}" for i in range(1, level+1)))
            levels.append(item)
        h = deepcopy(body[21])
        h[0][0].set(W+"val", role)
        h.find(".//"+W+"t").text = f"Depth {level}"
        body.insert(20+level, h)
    deep = body[26]
    deep.insert(1, ET.Element(W+"bookmarkStart", {W+"id": "804", W+"name": "Rt_depth_6"}))
    ET.SubElement(deep, W+"bookmarkEnd", {W+"id": "804"})
    link = deepcopy(body[13])
    link.remove(link[4])
    link.remove(link[3])
    link[2].set(W+"instr", r" REF Rt_depth_6 \n \h ")
    link[2].find(".//"+W+"t").text = "A1.1.1.1.1.1"
    deep.addnext(link)
    roles = ["SupplementTitle", "SupplementBLevel1"] + [f"SupplementALevel{i}" for i in range(1, 7)]
    mapping = {role: prefix+role for role in roles}
    if prefix:
        for role, new in mapping.items():
            style = styles.find(f"{W}style[@{W}styleId='{role}']")
            style.set(W+"styleId", new)
            style.find(W+"name").set(W+"val", new)
        for tree in [body, numbering]:
            for s in tree.iter(W+"pStyle"):
                key = s.get(W+"val")
                if key in mapping:
                    s.set(W+"val", mapping[key])
        for f in body.iter(W+"fldSimple"):
            f.set(W+"instr", f.get(W+"instr").replace("Supplement B Level 1", mapping["SupplementBLevel1"]))
    doc = root/((prefix or "Default")+".docx")
    for key, node in [(DOC, body.getparent()), (STYLES, styles), (NUM, numbering)]:
        parts[key] = ET.tostring(node)
    save(parts, doc)
    return doc, mapping


def check(cli, root):
    def run(*args, fail=False):
        r = invoke(cli, root, list(args))
        require(r.returncode == int(fail), str(args[:2])+": "+r.stdout+r.stderr)
        return r.stdout+r.stderr

    expected = {}
    for prefix in ("", "Example", "Renamed"):
        doc, mapping = fixture(root, prefix)
        profile = doc.with_suffix(".json")
        if prefix:
            profile.write_text(json.dumps(mapping))
        with patch.dict(os.environ, ROUNDTRIP_STYLES=str(profile) if prefix else ""):
            report = root/(doc.stem+"-lint.json")
            run("lint", doc, "--report", report)
            for depth in (0, 1, 2, 6):
                project = root/f"{doc.stem}-{depth}"
                flags = ["--split", str(depth)] if depth else []
                run("export", doc, project, *flags)
                content = {p.relative_to(project): p.read_bytes() for p in project.rglob("*.md")
                           if p.name != "export-report.md"}
                assert content == expected.setdefault(depth, content)
                assert not any(b"####### " in b for b in content.values())
                if depth:
                    assert "A1.1.1.1.1.1" in run("outline", project)
                out = project.with_suffix(".docx")
                run("import", project, out, "-Final")
                verify(out, mapping, prefix)
                if depth == 2:
                    again = root/(project.name+"-repeat")
                    run("export", out, again, *flags)
                    for path, data in content.items():
                        assert (again/path).read_bytes() == data, path
            info = json.loads(report.read_text())
            assert info["profileLoaded"] == bool(prefix)
            assert info["mappingCount"] == (len(mapping) if prefix else 0)
            print("PASS", doc.stem, "six levels, outline, single, split 1/2/6, repeat and mapped caption")

    with ZipFile(root/"Default.docx") as z:
        invalid = {name: z.read(name).replace(b"SupplementALevel6", b"SupplementALevel7")
                   for name in z.namelist()}
    bad = root/"too-deep.docx"
    save(invalid, bad)
    assert "DOCX016" in run("lint", bad, fail=True)
    print("PASS rejected unsupported appendix depth")

    for name, raw in [
        ("stale", json.dumps({"SupplementTitle": "OldTitle"})),
        ("duplicate", '{"SupplementTitle":"Normal","SupplementTitle":"Normal"}'),
        ("conflict", '{"SupplementTitle":"Normal","SupplementALevel1":"Normal"}'),
        ("invalid", '{"SupplementALevel7":"Normal"}'),
        ("malformed", "{"),
    ]:
        profile = root/(name+"-invalid.json")
        profile.write_text(raw)
        with patch.dict(os.environ, ROUNDTRIP_STYLES=str(profile)):
            assert "DOCX002" in run("lint", doc, fail=True)
            target = root/name
            assert "profile" in run("export", doc, target, fail=True).lower()
            assert not target.exists()
        print("PASS rejected", name)


def verify(out, mapping, prefix):
    with ZipFile(out) as z:
        body = ET.fromstring(z.read(DOC))[0]
        styles = ET.fromstring(z.read(STYLES))
    seen = [(p.find(W+"pPr/"+W+"pStyle").get(W+"val"), "".join(t.text or "" for t in p.iter(W+"t")))
            for p in body.findall(W+"p") if p.find(W+"pPr/"+W+"pStyle") is not None]
    assert [(k, t) for k, t in seen if k in mapping.values()] == [
        (mapping["SupplementTitle"], "Appendix A – Test Data"),
        (mapping["SupplementALevel1"], "Results"),
        *((mapping[f"SupplementALevel{i}"], f"Depth {i}") for i in range(2, 7)),
        (mapping["SupplementTitle"], "Appendix B – Parts"),
        (mapping["SupplementBLevel1"], "Inventory")]
    ref, = [f for f in body.iter(W+"fldSimple") if " REF Rt_depth_6 " in f.get(W+"instr")]
    assert ref.find(".//"+W+"t").text == "A1.1.1.1.1.1", ref.find(".//"+W+"t").text
    if prefix:
        assert not set(mapping).intersection(s.get(W+"styleId") for s in styles.findall(W+"style"))
    name = mapping["SupplementBLevel1"] if prefix else "Supplement B Level 1"
    assert any(f'STYLEREF "{name}"' in f.get(W+"instr") for f in body.iter(W+"fldSimple"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        if args.review_dir:
            args.review_dir.mkdir()
        check(cli, (args.review_dir or Path(tmp)).resolve())
