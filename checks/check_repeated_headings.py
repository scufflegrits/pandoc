"""Same title, different instructions. Follow the bookmarks through a swap."""
import argparse
from copy import deepcopy
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET
from check_assembly import ROOT, invoke, require
from check_reconstruction import DOC, W, save

DETAILS = ["Inspect the inlet.", "Inspect the outlet."]
KEYS = ["inlet", "ref-901"]


def fixture(root, variant):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    tree = ET.fromstring(parts[DOC])
    body = tree[0]
    first, detail = body[20], body[21]
    second, other = deepcopy(first), deepcopy(detail)
    detail.addnext(second)
    second.addnext(other)
    for i, (heading, paragraph) in enumerate([(first, detail), (second, other)]):
        paragraph.find(".//"+W+"t").text = DETAILS[i]
        start = heading.find(W+"bookmarkStart")
        end = heading.find(W+"bookmarkEnd")
        if variant == "plain":
            heading.remove(start)
            heading.remove(end)
            continue
        name = "Rt_inlet" if not i or variant == "collision" else "_Ref901"
        start.set(W+"name", name)
        for node in [start, end]:
            node.set(W+"id", str(900+i))
        link = deepcopy(body[13])
        link.remove(link[4])
        link.remove(link[3])
        link[2].set(W+"instr", f" REF {name} \\n \\h ")
        link[2].find(".//"+W+"t").text = "A"+str(i+1)
        body[13+i].addnext(link)
    parts[DOC] = ET.tostring(tree)
    path = root/(variant+".docx")
    save(parts, path)
    return path


def verify(path, keys, linked=True):
    with ZipFile(path) as z:
        body = ET.fromstring(z.read(DOC))[0]
    positions = []
    for key, detail in zip(keys, DETAILS):
        name = "Rt_"+key.replace("-", "_")
        start, = body.findall(f".//{W}bookmarkStart[@{W}name='{name}']")
        p = start.getparent()
        assert p.find(".//"+W+"t").text == "Results"
        assert p.getnext().find(".//"+W+"t").text == detail
        positions.append(body.index(p))
    assert positions[0] > positions[1]
    if linked:
        refs = [(f.get(W+"instr").split()[1], f.find(".//"+W+"t").text)
                for f in body.iter(W+"fldSimple") if f.get(W+"instr").strip().startswith("REF ")]
        assert refs[-2:] == [("Rt_inlet", "A2"), ("Rt_ref_901", "A1")], refs


def test(cli, root):
    def run(*args, fail=False):
        r = invoke(cli, root, list(args))
        require(r.returncode == int(fail), str(args[:2])+": "+r.stdout+r.stderr)
        return r.stdout+r.stderr

    for variant in ["linked", "plain"]:
        doc = fixture(root, variant)
        run("lint", doc)
        for layout, flags in [("single", []), ("split", ["--split", "2"])]:
            tag = variant+"-"+layout
            project = root/tag
            run("export", doc, project, *flags)
            if flags:
                outline = project/"document.md"
                raw = outline.read_text(encoding="utf8")
                rows = re.findall(r"^  - \[Results\].*$", raw, re.M)
                assert len(rows) == 2, rows
                keys = [Path(r.split("(")[1][:-1]).stem for r in rows]
                raw = raw.replace("mode: normalize", "mode: restructure")
                outline.write_text(raw.replace("\n".join(rows), "\n".join(rows[::-1])), encoding="utf8")
                run("check", project, "-Final")
            else:
                md = project/"body.md"
                raw = md.read_text(encoding="utf8")
                keys = re.findall(r"^# Results \{#([\w-]+) appendix=A\}$", raw, re.M)
                assert len(keys) == 2, raw
                for key in keys:
                    assert f"[Results](#{key})" in raw
                chunks = [f"# Results {{#{key} appendix=A}}\n\n{detail}" for key, detail in zip(keys, DETAILS)]
                assert "\n\n".join(chunks) in raw
                md.write_text(raw+"\n[Section](#results)\n", encoding="utf8")
                assert "ambiguous" in run("check", project, md, fail=True).lower()
                md.write_text(raw.replace("#"+keys[1]+" appendix", "#"+keys[0]+" appendix"), encoding="utf8")
                assert "duplicate" in run("check", project, md, fail=True).lower()
                md.write_text(raw.replace("\n\n".join(chunks), "\n\n".join(chunks[::-1])), encoding="utf8")
                run("check", project, md)
            assert len(set(keys)) == 2
            if variant == "linked":
                assert keys == KEYS
            else:
                assert "results" not in keys
            out = root/(tag+".docx")
            run("import", project, out, "-Final")
            verify(out, keys, variant == "linked")
            again = root/(tag+"-again")
            run("export", out, again, *flags)
            content = "\n".join(p.read_text(encoding="utf8") for p in again.rglob("*.md"))
            for key in keys:
                assert "{#"+key in content
            second = root/(tag+"-second.docx")
            run("import", again, second, "-Final")
            verify(second, keys, variant == "linked")
            print("PASS", tag, "reorder, distinct targets and second rebuild")
    bad = fixture(root, "collision")
    assert "DOCX014" in run("lint", bad, fail=True)
    for flags in ([], ["--split", "2"]):
        run("export", bad, root/"unsafe", *flags, fail=True)
        assert not (root/"unsafe").exists()
    print("PASS conflicting bookmark IDs refused")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        if args.review_dir:
            args.review_dir.mkdir()
        test(cli, (args.review_dir or Path(tmp)).resolve())
