"""Protected content and inline formatting in the synthetic modular Handbook."""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as ET

from check_assembly import ROOT, Case, arrange, digest, invoke, prepare, require, snapshot, write
from check_modular import DOC, W, inventory
from check_reconstruction import make_source, save, text


def blocks(path):
    with ZipFile(path) as package:
        body = ET.fromstring(package.read(DOC)).find(W+"body")
    tags = ["pict", "tbl", "chart", "OLEObject"]
    return [(tag, node) for block, node in zip(body, inventory(path), strict=True)
            for tag in tags if block.find(".//{*}"+tag) is not None]


def check_content(cli, review_dir=None, damaged=False):
    if review_dir:
        review_dir.mkdir()
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        base = root/"book"
        data = prepare(base, os.getenv("PANDOC") or "pandoc")
        shell, plain = root/"shell.docx", root/"plain.docx"
        subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], cwd=ROOT, check=True)
        save(make_source(shell), plain)
        state = base/".roundtrip"
        source = state/"source.docx"
        source.unlink()
        subprocess.run([sys.executable, ROOT/"checks/make_locked.py", plain, source], cwd=ROOT, check=True)
        expected = blocks(source)
        require([tag for tag, _ in expected] == ["pict", "tbl", "chart", "OLEObject"], "Broken control")
        sha = digest(source.read_bytes())
        keys = [f"{kind}-{sha[:16]}-{i+1}" for i, kind in enumerate(["figure", "table", "chart", "embedded"])]
        markers = ["<!-- locked:"+key+" -->" for key in keys]
        op = base/"chapters/operation.md"
        write(op, op.read_text().replace("![Pump layout](../media/layout.png)", markers[0]))
        parts = base/"appendices/parts.md"
        write(parts, parts.read_text().split("| Part")[0]+"\n\n".join(markers[1:])+"\n")
        data.update(sourceSha256=sha, locked=keys, media={})
        for section in data["sections"]:
            section["sha256"] = digest((base/section["path"]).read_bytes())
        write(state/"source.sha256", sha)
        write(state/"document.map.json", json.dumps(data))

        def exercise(name, mode="restructure", edit=None, reject=None):
            project = root/name
            shutil.copytree(base, project)
            arrange(Case("3", name, mode=mode), project, data)
            if edit:
                edit(project)
            before = snapshot(project)
            out = root/(name+".docx")
            result = invoke(cli, root, ["import", project, out, "-Final"])
            require(snapshot(project) == before, "Project changed")
            if reject:
                require(result.returncode == 1 and not out.exists() and reject in result.stderr, result.stderr)
            else:
                require(result.returncode == 0, result.stderr)
                require(blocks(out) == expected, "Locked content or relationship payload changed")
                if review_dir:
                    shutil.copyfile(out, review_dir/out.name)
            print("PASS", name)
            return out

        if damaged:
            for mode in ("normalize", "restructure"):
                exercise("changed-chart-"+mode, mode, reject="staged Word content differs at "+keys[2])
            return
        exercise("protected-normalize", "normalize")
        exercise("protected-restructure")
        for name, value in [("missing", ""), ("duplicate", markers[2]+"\n\n"+markers[2]),
                            ("foreign", "<!-- locked:chart-foreign -->")]:
            def replace(project):
                path = project/"appendices/parts.md"
                write(path, path.read_text().replace(markers[2], value))
            exercise(name, edit=replace, reject="locked")

        def rich(project):
            path = project/"chapters/introduction.md"
            write(path, path.read_text()+"\nUse **steady** pressure and *inspect* the seal.\n\n"
                  "- First check\n- Second check\n\n1. Open valve\n2. Record reading\n")

        out = exercise("formatted", edit=rich)
        with ZipFile(out) as package:
            body = ET.fromstring(package.read(DOC)).find(W+"body")
        paragraphs = {text(p): p for p in body.findall(W+"p")}
        para = paragraphs["Use steady pressure and inspect the seal."]
        for value, tag in [("steady", "b"), ("inspect", "i")]:
            require(any(text(run) == value and run.find(W+"rPr/"+W+tag) is not None
                        for run in para.iter(W+"r")), "Lost "+value)
        for value, style in [("First check", "PumpBullet"), ("Second check", "PumpBullet"),
                             ("Open valve", "PumpOrdered"), ("Record reading", "PumpOrdered")]:
            p = paragraphs[value]
            require(p.find(W+"pPr/"+W+"pStyle").get(W+"val") == style and
                    p.find(W+"pPr/"+W+"numPr/"+W+"numId") is not None, "Lost list "+value)
        print("PASS emphasis, bullets and numbered steps")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    check_content(cli, args.review_dir)
