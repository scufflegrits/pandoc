"""Release help and local logo checks using a synthetic, shared image part."""
import argparse
import copy
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as E
from check_assembly import ROOT, invoke, require
from check_split import EDIT, fixture, make_source, save
from check_modular import DOC, W, R


def make_handbook(root, source):
    shell = root/"shell.docx"
    subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], check=True, cwd=ROOT)
    parts = fixture(make_source(shell), EDIT, "complex")
    doc = E.fromstring(parts[DOC])
    body = doc.find(W+"body")
    drawing = copy.deepcopy(doc.find(".//"+W+"drawing"))
    props = drawing.find(".//{*}docPr")
    props.set("name", "CorporateLogo")
    props.set("id", "900")
    paragraph = E.Element(W+"p")
    E.SubElement(paragraph, W+"r").append(drawing)
    body.insert(1, paragraph)
    save({**parts, DOC: E.tostring(doc)}, source)


def test(cli, root):
    for command in [[], ["export"], ["import"]]:
        result = invoke(cli, root, command+["--help"])
        require(result.returncode == 0 and "RoundTrip" in result.stdout, result.stderr)
        if command != ["import"]:
            assert "--split" in result.stdout
    source = root/"logo.docx"
    make_handbook(root, source)
    project = root/"work"
    result = invoke(cli, root, ["export", source, project, "--split", "chapter"])
    require(result.returncode == 0, result.stderr)
    outline = project/"document.md"
    initial = outline.read_text()
    assert "corporate_logo" not in initial
    (project/"bad.png").write_bytes(b"garbage")
    brand = root/"branding"
    brand.mkdir()
    for ext in ["png", "jpg"]:
        logo = (ROOT/f"fixtures/media/brand.{ext}").read_bytes()
        (project/f"mark.{ext}").write_bytes(logo)
        (brand/f"mark.{ext}").write_bytes(logo)
    corrupt = bytearray((project/"mark.png").read_bytes())
    corrupt[corrupt.index(b"IDAT")+5] ^= 1
    (project/"corrupt.png").write_bytes(corrupt)
    os.environ["ROUNDTRIP_BRANDING"] = str(brand)
    for i, (name, allowed) in enumerate([("mark.png", False), ("../mark.png", False),
            ("https://example.invalid/logo.png", False), ("bad.png", False), ("missing.png", False),
            (str(root/"shell.docx"), False), ("mark.png", True), (str(brand/"mark.jpg"), True),
            ("corrupt.png", False)]):
        mode = "normalize" if not i else "restructure"
        outline.write_text(initial.replace("mode: normalize", f"mode: {mode}\ncorporate_logo: '{name}'"))
        result = invoke(cli, root, ["check", project, "-Final"])
        require(result.returncode == int(not allowed), name+result.stderr)
        output = root/f"output{i}.docx"
        result = invoke(cli, root, ["import", project, output, "-Final"])
        require(result.returncode == int(not allowed) and output.exists() == allowed, name+result.stderr)
        if allowed:
            with ZipFile(output) as z:
                doc = E.fromstring(z.read(DOC))
                images = list(doc.iterfind(".//{*}blip"))
                assert len(images) == 2
                ids = [im.get(R+"embed") for im in images]
                assert ids[0] != ids[1]
                rels = E.fromstring(z.read("word/_rels/document.xml.rels"))
                def image(rid):
                    path = next(r.get("Target") for r in rels if r.get("Id") == rid)
                    return z.read(path.lstrip("/") if path.startswith("/") else "word/"+path)
                assert image(ids[0]) == Path(project/name).read_bytes()
                assert image(ids[1]) == (ROOT/"fixtures/media/layout.png").read_bytes()
                size = doc.find(".//{*}extent")
                assert int(size.get("cx")) == int(size.get("cy")) == 1778000
        print("PASS logo", i)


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
