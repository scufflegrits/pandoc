"""Run baseline controls or the modular outline suite with --preview."""
import argparse
from hashlib import sha256
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[1]
CASES = ROOT / "fixtures/modular"
DLL = ROOT / "src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
DOC = "word/document.xml"


def inventory(path):
    """Ordered body XML including styles, fields and resolved object payloads."""
    with ZipFile(path) as package:
        def read_part(name, ancestors=()):
            if name in ancestors:
                return ("cycle", name)
            data = package.read(name)
            if not name.endswith(".xml"):
                return sha256(data).hexdigest()
            directory, filename = posixpath.split(name)
            relfile = posixpath.join(directory, "_rels", filename + ".rels")
            relations = {}
            if relfile in package.namelist():
                for rel in ET.fromstring(package.read(relfile)):
                    relations[rel.get("Id")] = rel
            root = ET.fromstring(data)
            if name == DOC:
                root = root.find(W + "body")

            def resolve(key, value):
                if not key.startswith(R):
                    return value
                rel = relations[value]
                target = rel.get("Target")
                if rel.get("TargetMode") == "External":
                    return rel.get("Type"), target
                part = posixpath.normpath(posixpath.join(directory, unquote(target))).lstrip("/")
                return rel.get("Type"), read_part(part, ancestors + (name,))

            def node(element):
                attrs = tuple(sorted((k, resolve(k, v)) for k, v in element.items()))
                text = element.text if len(element) == 0 else None
                return element.tag, attrs, text, tuple(node(c) for c in element)

            return node(root)
        return read_part(DOC)[3]


def compare(expected, actual):
    left, right = inventory(expected), inventory(actual)
    if left != right:
        index = next((i for i, pair in enumerate(zip(left, right))
                      if pair[0] != pair[1]), min(len(left), len(right)))
        raise AssertionError(f"Word body mismatch at block {index + 1} "
                             f"({len(left)} vs {len(right)} blocks)")


def probe(source, edit, same=False):
    target = source.with_name("probe.docx")
    with ZipFile(source) as original, ZipFile(target, "w") as copy:
        parts = {key: original.read(key) for key in original.namelist()}
        doc = ET.fromstring(parts[DOC])
        edit(doc, parts)
        parts[DOC] = ET.tostring(doc)
        for name, data in parts.items():
            copy.writestr(name, data)
    try:
        compare(source, target)
    except AssertionError:
        if same:
            raise
    else:
        if not same:
            raise AssertionError(f"Missed change in {edit.__name__}")
    print("PASS", edit.__name__)


def delete_paragraph(doc, parts):
    p = next(p for p in doc.find(W+"body").findall(W+"p") if p.find(".//"+W+"t") is not None)
    p.getparent().remove(p)


def swap_targets(doc, parts):
    refs = [f for f in doc.iter(W+"fldSimple") if f.get(W+"instr", "").strip().startswith("REF ")]
    a, b = refs[0], next(f for f in refs if f.get(W+"instr") != refs[0].get(W+"instr"))
    key = W+"instr"
    a.attrib[key], b.attrib[key] = b.attrib[key], a.attrib[key]


def remove_chart(doc, parts):
    p = doc.find(".//{*}chart")
    while p.tag != W+"p":
        p = p.getparent()
    p.getparent().remove(p)


def rename_relation(doc, parts):
    name = "word/_rels/document.xml.rels"
    rels = ET.fromstring(parts[name])
    old = doc.find(".//{*}chart").get(R+"id")
    next(r for r in rels if r.get("Id") == old).set("Id", "rRenamedChart")
    doc.find(".//{*}chart").set(R+"id", "rRenamedChart")
    parts[name] = ET.tostring(rels)


def change_image(doc, parts):
    rels = ET.fromstring(parts["word/_rels/document.xml.rels"])
    rid = doc.find(".//{*}blip").get(R+"embed")
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    name = posixpath.normpath(posixpath.join("word", unquote(target))).lstrip("/")
    parts[name] += b"changed"


def baseline(tmp, cli):
    def run(*args):
        subprocess.run(args, cwd=ROOT, check=True)

    def script(name, *args):
        run(sys.executable, ROOT / "checks" / (name + ".py"), *args)

    script("check_sample")
    pump, locked = tmp/"pump.docx", tmp/"locked.docx"
    full, control = tmp/"full", tmp/"control.docx"
    script("make_thin", pump)
    script("make_locked", pump, locked)
    run(*cli, "export", pump, full)
    shutil.copyfile(ROOT/"fixtures/sample.md", full/"body.md")
    shutil.copytree(ROOT/"fixtures/media", full/"media", dirs_exist_ok=True)
    script("check_errors", full, *cli)
    run(*cli, "import", full, control)
    warnings = (full/"warnings.txt").read_text(encoding="utf-8-sig").splitlines()
    expected = (CASES/"roundtrip/warnings.txt").read_text().splitlines()
    if warnings != expected:
        raise AssertionError(warnings)
    run(*cli, "export", locked, tmp/"protected")
    script("check_locked", tmp/"protected", *cli)
    run(*cli, "import", full, tmp/"repeat.docx")
    compare(control, tmp/"repeat.docx")
    print("PASS repeat import")
    probe(control, delete_paragraph)
    probe(control, swap_targets)
    probe(control, change_image)
    probe(locked, remove_chart)
    probe(locked, rename_relation, same=True)


def preview(tmp, cli):
    project = tmp/"Handbook"
    shutil.copytree(CASES/"valid/Handbook", project)
    expected = (CASES/"expected/outline.txt").read_text().splitlines()
    result = subprocess.run([*cli, "outline", project], cwd=tmp,
                            capture_output=True, text=True)
    if result.returncode:
        sys.exit(f"Unexpected preview error {result.returncode}: {result.stderr}")
    actual = [line.strip() for line in result.stdout.splitlines() if line.strip()]
    for entry in expected:
        if not actual or not re.match(re.escape(entry) + r"(?:\s|$)", actual.pop(0)):
            raise AssertionError(f"Expected {entry!r} in order. Got {result.stdout!r}")
    print("PASS Handbook outline", flush=True)
    subprocess.run([sys.executable, ROOT/"checks/check_outline.py", *cli], check=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--preview", action="store_true")
    parser.add_argument("--exe", type=Path, help="Test a packaged RoundTrip executable")
    args = parser.parse_args()
    if args.exe:
        if not args.exe.is_file() or not os.access(args.exe, os.X_OK):
            sys.exit("Setup error. Supply an executable file with --exe.")
        cli = [args.exe.resolve()]
    elif not DLL.is_file() or not shutil.which("dotnet"):
        sys.exit("Setup error. Build src/RoundTrip in Debug with .NET 10.")
    else:
        cli = ["dotnet", DLL]
    if not args.preview and not shutil.which(os.getenv("PANDOC") or "pandoc"):
        sys.exit("Setup error. Set PANDOC or put Pandoc on PATH.")
    with TemporaryDirectory() as folder:
        (preview if args.preview else baseline)(Path(folder), cli)
