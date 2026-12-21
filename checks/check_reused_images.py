"""Two Word drawings share one image part but have distinct sizes and IDs."""
import argparse
from copy import deepcopy
from pathlib import Path
from struct import pack
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET
from check_assembly import ROOT, invoke
from check_reconstruction import DOC, W, save


def fixture(path):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    # EMR_HEADER, rectangle and EOF. No external graphics or Word required.
    emf = (pack("<14I2H7I", 1,88,0,0,299,99,0,0,7500,2500,0x464d4520,65536,132,3,
                1,0,0,0,0,1200,800,300,200) +
           pack("<6I",43,24,10,10,290,90) + pack("<5I",14,20,0,0,20))
    del parts["word/media/rId10.png"]
    parts["word/media/rId10.emf"] = emf
    rel = "word/_rels/document.xml.rels"
    parts[rel] = parts[rel].replace(b"rId10.png", b"rId10.emf")
    ct = "[Content_Types].xml"
    types = ET.fromstring(parts[ct])
    ET.SubElement(types, "{%s}Default" % ET.QName(types).namespace, Extension="emf", ContentType="image/x-emf")
    parts[ct] = ET.tostring(types)
    doc = ET.fromstring(parts[DOC])
    b = doc[0]
    image, caption = deepcopy(b[10]), deepcopy(b[11])
    for node in image.iter():
        if node.get("cx"):
            node.set("cx","2667000")
            node.set("cy","889000")
        if node.get("id"):
            node.set("id",str(int(node.get("id"))+100))
    for mark in caption.findall(W+"bookmarkStart")+caption.findall(W+"bookmarkEnd"):
        mark.set(W+"id","111")
    caption.find(W+"bookmarkStart").set(W+"name","Rt_fig_small")
    list(caption.iter(W+"t"))[-1].text = "  Smaller view"
    b.insert(12,image)
    b.insert(13,caption)
    parts[DOC] = ET.tostring(doc)
    save(parts,path)
    return emf


def test(cli, root):
    src = root/"source.docx"
    emf = fixture(src)
    for layout, flags in [("single", []), ("split", ["--split","2"])]:
        current = src
        for i in range(2):
            project = root/(layout+str(i))
            out = project.with_suffix(".docx")
            for args in [["export", current, project, *flags], ["import", project, out, "-Final"]]:
                result = invoke(cli, root, args)
                assert result.returncode == 0, result.stdout+result.stderr
            with ZipFile(out) as z:
                assert z.read("word/media/rId10.emf")==emf
                body = ET.fromstring(z.read(DOC))[0]
                assert body.xpath('.//*[local-name()="extent"]/@cx')==["5334000","5334000","2667000"]
                assert body.xpath('.//*[local-name()="docPr"]/@id')==["900","11","111"]
                assert body.xpath('.//*[local-name()="blip"]/@*[local-name()="embed"]')==["rId10"]*3
            current = out
            print("PASS", layout, i+1)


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
