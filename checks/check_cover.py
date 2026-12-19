"""Phase 3D. Verify every mapped copy against independent synthetic Word XML."""
import argparse
import json
import os
import shutil
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as E

from check_assembly import ROOT, Case, arrange, digest, invoke, prepare, require, snapshot, write
from check_modular import W, R, DOC
from check_reconstruction import field, make_source, run, save, text

CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
DC = "{http://purl.org/dc/elements/1.1/}"
PROFILE = {
    "title": ["coverTag:Title", "headerTag:Title", "coreTitle"],
    "document_number": ["coverCell:Document number", "headerTag:Number"],
    "revision": ["coverTag:Revision", "headerTag:Revision", "property:PilotRevision", "footerField:PilotRevision"],
    "marking": ["coverTag:Marking", "footerTag:Marking"],
    "cage_code": ["coverTag:CompanyCode", "headerTag:CompanyCode"],
}
EDIT = dict(title="Maintenance Guide", document_number="DEMO-002",
            revision="02", marking="SAMPLE", cage_code="00123")
CODE = r' DOCPROPERTY "PilotRevision" \* MERGEFORMAT '


def tag(p, name, value):
    control = E.SubElement(p, W+"sdt")
    E.SubElement(E.SubElement(control, W+"sdtPr"), W+"tag", {W+"val": name})
    content = E.SubElement(control, W+"sdtContent")
    run(content, value)
    props = E.Element(W+"rPr")
    E.SubElement(props, W+"b")
    content[0].insert(0, props)


def fixture(parts, values, fault):
    doc = E.fromstring(parts[DOC])
    body = doc.find(W+"body")
    front = next(p for p in body if text(p) == values["title"])
    for p in list(body)[1:body.index(front)]:
        body.remove(p)
    for r in front.findall(W+"r"):
        front.remove(r)
    tag(front, "Title", values["title"])
    for key, name in [("revision", "Revision"), ("marking", "Marking"), ("cage_code", "CompanyCode")]:
        p = E.Element(W+"p")
        tag(p, name, values[key])
        front.addprevious(p)
    table = E.Element(W+"tbl")
    grid = E.SubElement(table, W+"tblGrid")
    row = E.SubElement(table, W+"tr")
    for val in ("Wrong" if fault == "label" else "Document number", values["document_number"]):
        E.SubElement(grid, W+"gridCol", {W+"w": "3000"})
        run(E.SubElement(E.SubElement(row, W+"tc"), W+"p"), val)
    front.addprevious(table)
    header = E.Element(W+"hdr", nsmap={"w": W[1:-1]})
    footer = E.Element(W+"ftr", nsmap={"w": W[1:-1]})
    for key, name in [("title", "Title"), ("document_number", "Number"), ("revision", "Revision"),
                      ("cage_code", "CompanyCode")]:
        val = "09" if fault == "conflict" and key == "revision" else values[key]
        tag(E.SubElement(header, W+"p"), name, val)
    if fault == "duplicate":
        tag(E.SubElement(header, W+"p"), "Title", values["title"])
    run(E.SubElement(header, W+"p"), "Unmapped "+values["title"])
    tag(E.SubElement(footer, W+"p"), "Marking", values["marking"])
    fp = E.SubElement(footer, W+"p")
    if fault in ("complex", "broken-field"):
        def marker(kind):
            E.SubElement(E.SubElement(fp, W+"r"), W+"fldChar", {W+"fldCharType": kind})
        marker("begin")
        for part in (CODE[:10], CODE[10:]):
            code = E.SubElement(E.SubElement(fp, W+"r"), W+"instrText")
            code.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            code.text = part
        marker("separate")
        run(fp, "01")
        if fault == "complex":
            marker("end")
    else:
        field(fp, CODE.strip() if fault != "field" else "DOCPROPERTY Other", "01")
    custom = E.Element("{"+CUSTOM+"}Properties", nsmap={None: CUSTOM, "vt": VT})
    prop = E.SubElement(custom, "{"+CUSTOM+"}property", name="PilotRevision", pid="2",
                        fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}")
    E.SubElement(prop, "{"+VT+"}lpwstr").text = "01"
    core = E.fromstring(parts["docProps/core.xml"])
    title = core.find(DC+"title")
    if title is None:
        title = E.SubElement(core, DC+"title")
    title.text = values["title"]
    types = E.fromstring(parts["[Content_Types].xml"])
    for kind, node, path, mime in [
        ("header", header, "word/pilotHeader.xml", "wordprocessingml.header"),
        ("footer", footer, "word/pilotFooter.xml", "wordprocessingml.footer"),

    ]:
        relpath = "word/_rels/document.xml.rels"
        rels = E.fromstring(parts[relpath])
        rid = "rPilot"+kind
        E.SubElement(rels, rels[0].tag, Id=rid, Type=R[1:-1]+"/"+kind,
                     Target=path.split("/")[1])
        parts[relpath] = E.tostring(rels)
        E.SubElement(types, types.tag.replace("Types", "Override"), PartName="/"+path,
                     ContentType="application/vnd.openxmlformats-officedocument."+mime+"+xml")
        parts[path] = E.tostring(node)
        body[-1].insert(0 if kind == "header" else 1, E.Element(W+kind+"Reference", {W+"type": "default", R+"id": rid}))
    parts["docProps/custom.xml"] = E.tostring(custom)
    parts[DOC] = E.tostring(doc)
    parts["docProps/core.xml"] = E.tostring(core)
    parts["[Content_Types].xml"] = E.tostring(types)
    return parts


def verify(path, expected, complex_field=False):
    with ZipFile(path) as z:
        def xml(name):
            return E.fromstring(z.read(name))
        doc, header, footer = [xml(n) for n in [DOC, "word/pilotHeader.xml", "word/pilotFooter.xml"]]
        require(xml("docProps/core.xml").findtext(DC+"title") == expected["title"], "Wrong core title")
        require(xml("docProps/custom.xml")[0][0].text == expected["revision"], "Wrong custom revision")
        require([text(tc) for tc in doc.find(".//"+W+"tr")] ==
                ["Document number", expected["document_number"]], "Wrong table value")
        for key, destinations in PROFILE.items():
            for dest in destinations:
                kind, _, name = dest.partition(":")
                if kind.endswith("Tag"):
                    part = {"coverTag": doc, "headerTag": header, "footerTag": footer}[kind]
                    hits = [c for c in part.iter(W+"sdt") if c.find(".//"+W+"tag").get(W+"val") == name]
                    require(len(hits) == 1 and text(hits[0]) == expected[key]
                            and hits[0].find(".//"+W+"b") is not None, dest)
        if complex_field:
            require("".join(x.text for x in footer.iter(W+"instrText")) == CODE and
                    text(footer[-1]) == expected["revision"], "Wrong complex field")
            return
        f = footer.find(".//"+W+"fldSimple")
        require(f.get(W+"instr") == CODE and text(f) == expected["revision"], "Wrong footer field")
        require("Unmapped Pump Handbook" in text(header), "Unmapped text changed")


def check_cover(cli, review_dir=None, damaged=False):
    if review_dir:
        review_dir.mkdir()
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        shell = root/"shell.docx"
        subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], cwd=ROOT, check=True)
        parts = make_source(shell)
        base = root/"base"
        data = prepare(base, os.getenv("PANDOC") or "pandoc")
        data["settings"]["cage_code"] = "00001"
        data["coverMappings"] = PROFILE
        cases = ["complex", "broken-field", "conflict", "edited", "omitted-metadata", "normalize", "label", "duplicate", "field",
                 "missing-pair", "unknown-selector", "unmapped-edit"]
        for case in (["edited", "omitted-metadata"] if damaged else cases):
            work = root/case
            project = work/"Handbook"
            shutil.copytree(base, project)
            state = project/".roundtrip"
            source = state/"source.docx"
            save(fixture(parts.copy(), data["settings"], case), source)
            data["sourceSha256"] = digest(source.read_bytes())
            write(state/"source.sha256", data["sourceSha256"])
            data["coverMappings"] = PROFILE.copy()
            if case == "missing-pair":
                data["coverMappings"]["revision"] = ["coverTag:Revision", "footerField:PilotRevision"]
            if case == "unknown-selector":
                data["coverMappings"]["revision"] = ["unknown:Revision"]
            if case == "unmapped-edit":
                del data["coverMappings"]["marking"]
            write(state/"document.map.json", json.dumps(data))
            mode = "normalize" if case in ("normalize", "omitted-metadata") else "restructure"
            arrange(Case("3D", case, mode=mode, settings=EDIT), project, data)
            before = snapshot(project)
            report = work/"check.json"
            result = invoke(cli, work, ["check", project, "--report", report, "-Final"])
            allowed = case in ("edited", "omitted-metadata", "complex")
            require(result.returncode == int(not allowed), case+" preflight "+result.stderr)
            details = json.loads(report.read_bytes())
            if case == "conflict":
                require(all(x in result.stderr for x in ["01", "09", "headerTag:Revision", "coverTag:Revision"]),
                        result.stderr)
            if case == "edited":
                require(any(c["target"] == "revision" and c.get("before") == "01" and c.get("after") == "02"
                            for c in details["changes"]), "Missing before and after values")
            output = work/"output.docx"
            result = invoke(cli, work, ["import", project, output, "-Final"])
            if damaged:
                require(result.returncode == 1 and not output.exists() and "headerTag:Title" in result.stderr,
                        "Damaged header was not rejected: "+result.stderr)
                require(before == snapshot(project) and not list(work.glob(".roundtrip-*.tmp")), "Unsafe refusal")
                print("PASS staged header rejected in", mode)
                continue
            require(result.returncode == int(not allowed) and output.exists() == allowed, case+" "+result.stderr)
            require(snapshot(project) == before, "Source changed")
            if allowed:
                verify(output, data["settings"] if case == "omitted-metadata" else EDIT, case == "complex")
                if review_dir:
                    shutil.copyfile(output, review_dir/(case+".docx"))
            print("PASS cover", case)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    check_cover(cli, args.review_dir)
