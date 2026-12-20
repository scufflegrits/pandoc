"""Synthetic body-level Word ranges and section diagnostics."""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET
from check_assembly import ROOT, invoke, require
from check_reconstruction import DOC, W, save


def test(cli, root):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    tree = ET.fromstring(parts[DOC].replace(b"Safety checks", b"Startup checks", 1))
    body = tree[0]
    first, last = body[8], body[15]
    for i, p in enumerate([first, first, first, last], 501):
        start = ET.Element(W+"bookmarkStart", {W+"id": str(i), W+"name": f"Test{i}"})
        p.insert(int(p.find(W+"pPr") is not None), start)
        p.addnext(ET.Element(W+"bookmarkEnd", {W+"id": str(i)}))

    def run(*args, fail=False):
        r = invoke(cli, root, list(args))
        require(r.returncode == int(fail), r.stdout+r.stderr)
        return r.stdout+r.stderr

    def source(name):
        path = root/(name+".docx")
        save(dict(parts, **{DOC: ET.tostring(tree)}), path)
        return path

    doc = source("ranges")
    run("lint", doc)
    for name, flags in [("single", []), ("split", ["--split", "2"])]:
        project = root/name
        out = root/("rebuilt.docx" if flags else "single.docx")
        run("export", doc, project, *flags)
        run("import", project, out, "-Final")
        with ZipFile(out) as z:
            rebuilt = ET.fromstring(z.read(DOC))[0]
        for i, p in enumerate([first, first, first, last], 501):
            mark, = rebuilt.findall(f".//{W}bookmarkStart[@{W}name='Test{i}']")
            end, = rebuilt.findall(f".//{W}bookmarkEnd[@{W}id='{mark.get(W+'id')}']")
            parent = mark.getparent()
            assert end.getparent() == rebuilt and end.xpath("preceding-sibling::w:p[1]", namespaces={"w": W[1:-1]}) == [parent]
            assert ''.join(parent.itertext()) == ''.join(p.itertext())
        if not flags:
            md = project/"body.md"
            md.write_bytes(md.read_bytes().replace(b"This handbook covers", b"An update covers"))
            assert "bookmark" in run("import", project, root/"lost.docx", fail=True).lower()
            assert not (root/"lost.docx").exists()
    print("PASS body bookmarks and changed anchor refusal")
    br = ET.Element(W+"p")
    ET.SubElement(ET.SubElement(ET.SubElement(br, W+"pPr"), W+"sectPr"), W+"pgSz",
                  {W+"orient": "landscape"})
    last.getnext().addnext(br)
    msg = run("lint", source("layout"), fail=True)
    assert "DOCX007" in msg and "landscape" in msg and "Heading1" in msg and "DOCX005" not in msg, msg
    body.remove(br)
    # A second paragraph with identical text cannot be matched by content.
    from copy import deepcopy
    duplicate = deepcopy(first)
    for start in duplicate.findall(W+"bookmarkStart"):
        duplicate.remove(start)
    last.addnext(duplicate)
    assert "DOCX005" in run("lint", source("ambiguous"), fail=True)
    body.remove(duplicate)
    # A range spanning two paragraphs must keep distinct endpoints.
    mark = first.find(W+"bookmarkStart")
    body[7].insert(1, mark)
    wide = source("wide")
    run("export", wide, root/"wide")
    run("import", root/"wide", root/"wide-out.docx", "-Final")
    with ZipFile(root/"wide-out.docx") as z:
        result = ET.fromstring(z.read(DOC))[0]
        begin, = result.findall(f".//{W}bookmarkStart[@{W}name='Test503']")
        assert ''.join(begin.getparent().itertext()) == "Introduction"
        finish, = result.findall(f"{W}bookmarkEnd[@{W}id='503']")
        assert finish.xpath("preceding-sibling::w:p[1]", namespaces={"w": W[1:-1]})[0].find(".//"+W+"t").text == "This handbook covers the pump."
    body.remove(first.getnext())
    first.addnext(ET.Element(W+"bookmarkEnd", {W+"id": "999"}))
    bad = source("orphan")
    assert "DOCX005" in run("lint", bad, fail=True)
    run("export", bad, root/"bad", fail=True)
    print("PASS section diagnostics and orphan refusal")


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
