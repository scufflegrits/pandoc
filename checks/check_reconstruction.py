"""Milestone 3 Word package controls. No Word installation or real templates."""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET

from check_assembly import (ROOT, Case, arrange, digest, invoke, load, prepare,
                            require, snapshot, write)
from check_modular import DOC, W, R


def text(node):
    return "".join(t.text or "" for t in node.iter(W+"t"))


def run(p, value):
    t = ET.SubElement(ET.SubElement(p, W+"r"), W+"t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = value


def field(p, code, value):
    run(ET.SubElement(p, W+"fldSimple", {W+"instr": " "+code+" "}), value)


def make_source(shell):
    """Use only the synthetic shell's styles, numbering, cover break, drawing and table."""
    with ZipFile(shell) as package:
        parts = {n: package.read(n) for n in package.namelist()}
    doc = ET.fromstring(parts[DOC])
    body = doc.find(W+"body")
    image = next(p for p in body if p.find(".//"+W+"drawing") is not None)
    table = body.find(W+"tbl")
    for block in list(body)[2:-1]:
        body.remove(block)
    end = body[-1]
    cover = body[1]
    cover.find(".//"+W+"t").text = "Pump Handbook"
    for value in ("DEMO-001", "01", "EXAMPLE ONLY"):
        p = ET.Element(W+"p")
        run(p, value)
        cover.addprevious(p)

    def paragraph(style, value="", bookmark=None):
        p = ET.Element(W+"p")
        end.addprevious(p)
        ET.SubElement(ET.SubElement(p, W+"pPr"), W+"pStyle", {W+"val": style})
        if bookmark:
            key = str(len(body))
            ET.SubElement(p, W+"bookmarkStart", {W+"id": key, W+"name": "Rt_"+bookmark})
        if value:
            run(p, value)
        if bookmark:
            ET.SubElement(p, W+"bookmarkEnd", {W+"id": key})
        return p

    def caption(kind, name, title, prefix, style):
        p = paragraph("Caption", kind+" ", name)
        stop = p.find(W+"bookmarkEnd")
        p.remove(stop)
        field(p, style, prefix)
        ET.SubElement(ET.SubElement(p, W+"r"), W+"noBreakHyphen")
        field(p, "SEQ "+kind+r" \* ARABIC"+(r" \s 1" if kind == "Figure" else ""), "1")
        p.append(stop)
        run(p, "  "+title)

    paragraph("Heading1", "Introduction", "introduction")
    paragraph("Normal", "This handbook covers the pump.")
    paragraph("Heading1", "Operation", "operation")
    end.addprevious(image)
    caption("Figure", "fig_layout", "Pump layout", "2", r"STYLEREF 1 \s")
    paragraph("Heading2", "Startup", "startup")
    p = paragraph("Normal", "Review Section ")
    field(p, r"REF Rt_maintenance \n \h", "3")
    run(p, " and ")
    field(p, r"REF Rt_tbl_parts \h", "Table B1‑1")
    run(p, ".")
    paragraph("Heading3", "Safety checks", "startup_safety")
    paragraph("Normal", "Inspect the housing before applying power.")
    paragraph("Heading1", "Maintenance", "maintenance")
    paragraph("Heading2", "Safety checks", "service_safety")
    paragraph("Normal", "Disconnect power before servicing.")
    for letter, title, section in [("A", "Test Data", "Results"), ("B", "Parts", "Inventory")]:
        paragraph("SupplementTitle", f"Appendix {letter} – {title}")
        p = paragraph(f"Supplement{letter}Level1", section, section.lower())
        for kind in ("Table", "Figure"):
            field(p, "SEQ "+kind+r" \r 0 \h", "")
        if letter == "A":
            paragraph("Normal", "No leaks observed.")
    caption("Table", "tbl_parts", "Spare parts", "B1", r'STYLEREF "Supplement B Level 1" \n')
    for t, value in zip(table.iter(W+"t"), ["Part", "Quantity", "Seal", "2"], strict=True):
        t.text = value
    end.addprevious(table)
    parts[DOC] = ET.tostring(doc)
    return parts


def save(parts, path):
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        for name, data in parts.items():
            package.writestr(name, data)


def ref(doc, name):
    hits = [f for f in doc.iter(W+"fldSimple")
            if f.get(W+"instr", "").split()[:2] == ["REF", "Rt_"+name]]
    require(len(hits) == 1, "Missing or repeated REF "+name)
    return hits[0]


def inspect(path, case="unchanged"):
    """Independent expectations for the Handbook, without calling RoundTrip."""
    with ZipFile(path) as package:
        doc = ET.fromstring(package.read(DOC))
        body = doc.find(W+"body")
        images = list(body.iter(W+"drawing"))
        require(len(images) == int(case != "exclude"), "Wrong drawing count")
        if images:
            rid = next(n.get(R+"embed") for n in images[0].iter() if n.get(R+"embed"))
            rels = ET.fromstring(package.read("word/_rels/document.xml.rels"))
            target = next(r.get("Target") for r in rels if r.get("Id") == rid)
            part = target.lstrip("/") if target.startswith("/") else "word/"+target
            require(package.read(part) == (ROOT/"fixtures/media/layout.png").read_bytes(), "Wrong layout image")

    titles = []
    bookmarks = {}
    for p in body.findall(W+"p"):
        style = p.find(W+"pPr/"+W+"pStyle")
        key = style.get(W+"val") if style is not None else ""
        if key.startswith(("Heading", "Supplement")):
            titles.append((key, text(p)))
        for b in p.iter(W+"bookmarkStart"):
            name = b.get(W+"name")
            require(name not in bookmarks, "Repeated bookmark "+name)
            bookmarks[name] = text(p)
    codes = [f.get(W+"instr", "").split() for f in body.iter(W+"fldSimple")]
    for kind in ("Figure", "Table"):
        resets = [c for c in codes if c[:4] == ["SEQ", kind, r"\r", "0"]]
        require(len(resets) == 2, "Missing appendix reset for "+kind)
    expected = [("Heading1", "Introduction")]
    if case != "exclude":
        expected += [("Heading1", "Operation"),
                     ("Heading1" if case == "promote" else "Heading2", "Startup"),
                     ("Heading2" if case == "promote" else "Heading3", "Safety checks")]
        if case == "insert":
            expected.append(("Heading2", "Shutdown"))
    expected += [("Heading1", "Maintenance"), ("Heading2", "Safety checks"),
                 ("SupplementTitle", "Appendix A – Test Data"), ("SupplementALevel1", "Results"),
                 ("SupplementTitle", "Appendix B – Parts"), ("SupplementBLevel1", "Inventory")]
    require(titles == expected, f"Wrong heading order or styles: {titles}")
    require(bookmarks.get("Rt_service_safety") == "Safety checks", "Lost service ID")
    require(any(c[:2] == ["SEQ", "Table"] and r"\r" not in c for c in codes),
            "Missing table sequence")
    require("Spare parts" in bookmarks.get("Rt_tbl_parts", ""), "Wrong table bookmark")
    tables = body.findall(W+"tbl")
    require(len(tables) == 1 and [text(c) for c in tables[0].iter(W+"tc")] ==
            ["Part", "Quantity", "Seal", "2"], "Missing or changed tbl-parts")
    for value in ("This handbook covers the pump.", "Disconnect power before servicing.",
                  "No leaks observed.", "01", "EXAMPLE ONLY"):
        require(value in [text(p) for p in body.findall(W+"p")], "Lost "+value)
    cover = [text(p) for p in body[:next(i for i, p in enumerate(body) if text(p) == "Introduction")]]
    for value in (["Pump Maintenance Handbook", "DEMO-002"] if case == "retitle"
                  else ["Pump Handbook", "DEMO-001"]):
        require(value in cover, "Missing cover value "+value)
    if case == "exclude":
        require("Rt_fig_layout" not in bookmarks and "Inspect the housing" not in text(body),
                "Excluded content survived")
    else:
        require(bookmarks.get("Rt_startup_safety") == "Safety checks", "Lost startup ID")
        require(any(c[:2] == ["SEQ", "Figure"] and r"\r" not in c for c in codes),
                "Missing figure sequence")
        require("Pump layout" in bookmarks.get("Rt_fig_layout", ""), "Wrong figure bookmark")
        require("Inspect the housing before applying power." in text(body), "Lost startup prose")
        table_ref = ref(body, "tbl_parts")
        require(text(table_ref).replace("‑", "-") == "Table B1-1", "Stale table number")
        review = table_ref.getparent()
        number = "4" if case == "promote" else "3"
        require(text(ref(review, "maintenance")) == number, "Wrong maintenance reference")
        require(bookmarks.get("Rt_maintenance") == "Maintenance", "Wrong maintenance bookmark")
        if case == "insert":
            shutdown = next(p for p in body if text(p).startswith("Stop the pump."))
            require(text(ref(shutdown, "maintenance")) == "3", "Wrong shutdown reference")


def mutate(parts, kind):
    doc = ET.fromstring(parts[DOC])
    if kind == "unexpected-loss":
        table = doc.find(W+"body/"+W+"tbl")
        table.getparent().remove(table)
    elif kind == "stale-number":
        ref(doc, "tbl_parts").find(".//"+W+"t").text = "Table 99"
    elif kind == "retarget":
        ref(doc, "tbl_parts").set(W+"instr", r" REF Rt_fig_layout \h ")
    elif kind == "lost-id":
        mark = next(n for n in doc.iter(W+"bookmarkStart") if n.get(W+"name") == "Rt_startup_safety")
        mark.set(W+"name", "Rt_wrong")
    else:
        raise ValueError(kind)
    return {**parts, DOC: ET.tostring(doc)}


def exercise(cli, work, project, row, mode, fixtures_only):
    name = row["case"]
    output = work/"rebuilt handbook.docx"
    before = snapshot(project)
    result = invoke(cli, work, ["check", project, "--report", work/"validation.json", "-Final"])
    require(result.returncode == int(row[mode] == "block"), f"Phase 2 setup failed: {result.stderr}")
    require(snapshot(project) == before, "Preflight modified project")
    if fixtures_only:
        return
    result = invoke(cli, work, ["import", project, output, "-Final"])
    require(snapshot(project) == before, "Import modified project")
    if result.returncode == 1 and str(project/"source.docx") in result.stderr and not output.exists():
        raise AssertionError("Legacy import looks for source.docx at project root")
    blocked = row[mode] == "block"
    require(result.returncode == int(blocked), f"Unexpected exit {result.returncode}: {result.stderr[:200]}")
    require(output.is_file() == (not blocked), "Wrong publication decision")
    if not blocked:
        inspect(output, name)
    report = output.with_suffix(".report.md")
    require(report.is_file(), "Missing conversion report")
    content = report.read_text(encoding="utf-8-sig").lower()
    for token in [mode, row["report"], row["target"], *row.get("alsoRemoved", [])]:
        require(token in content, "Missing report item "+token)


def safety(cli, work, project):
    for filename in ("existing.docx", "existing-report.report.md"):
        write(work/filename, "Keep this file unchanged.")
    for output in (work/"existing.docx", work/"existing-report.docx",
                   work/"missing"/"output.docx", project/".roundtrip"/"rebuilt.docx"):
        before = snapshot(work)
        result = invoke(cli, work, ["import", project, output, "-Final"])
        require(result.returncode == 1 and result.stderr and snapshot(work) == before,
                f"Unsafe destination handling for {output.name}")
    write(project/"body.md", "# Duplicate project layout")
    before = snapshot(project)
    output = work/"ambiguous.docx"
    result = invoke(cli, work, ["import", project, output, "-Final"])
    require(result.returncode == 1 and "body.md" in result.stderr and not output.exists()
            and before == snapshot(project), "Ambiguous project was not safely rejected")
    print("PASS destination protection and ambiguous layouts")


def cage_checks(cli, root, base, parts, initial, args):
    """Use dummy strings only. Existing controls cover projects with no CAGE code."""
    for name, mode, prefix, value, allowed in [
        ("replace", "restructure", "CAGE Code: ", "00123", True),
        ("plain", "restructure", "", "0AB12", True),
        ("inherit", "normalize", "CAGE Code: ", None, True),
        ("blocked", "normalize", "", "00123", False),
    ]:
        work = root/("cage-"+name)
        project = work/"Handbook"
        shutil.copytree(base, project)
        doc = ET.fromstring(parts[DOC])
        title = next(p for p in doc.find(W+"body") if text(p) == "Pump Handbook")
        paragraph = ET.Element(W+"p")
        run(paragraph, prefix+"00001")
        title.addprevious(paragraph)
        state = project/".roundtrip"
        source = state/"source.docx"
        save({**parts, DOC: ET.tostring(doc)}, source)
        inventory = {**initial, "sourceSha256": digest(source.read_bytes()),
                     "settings": {**initial["settings"], "cage_code": "00001"}}
        write(state/"source.sha256", inventory["sourceSha256"])
        write(state/"document.map.json", json.dumps(inventory))
        case = Case("3", name, mode=mode, settings={"cage_code": value} if value else {})
        arrange(case, project, inventory)
        if value is None:
            path = project/"document.md"
            write(path, path.read_text(encoding="utf8").replace('cage_code: "00001"\n', ''))
            require("cage_code" not in path.read_text(encoding="utf8"), "CAGE omission failed")
        before = snapshot(project)
        report = work/"settings.json"
        result = invoke(cli, work, ["check", project, "--report", report, "-Final"])
        require(result.returncode == int(not allowed), result.stderr)
        data = json.loads(report.read_bytes())
        require(data["settings"]["cage_code"]["value"] == (value or "00001"), "Lost CAGE value")
        if not args.fixtures_only:
            output = work/"cover.docx"
            result = invoke(cli, work, ["import", project, output, "-Final"])
            require(result.returncode == int(not allowed) and output.exists() == allowed, result.stderr)
            if allowed:
                inspect(output)
                with ZipFile(output) as package:
                    body = ET.fromstring(package.read(DOC)).find(W+"body")
                labels = [text(p) for p in body.findall(W+"p")]
                require(labels.count(prefix+(value or "00001")) == 1, "Wrong CAGE cover value")
                require(value is None or prefix+"00001" not in labels, "Stale CAGE value")
                if args.review_dir:
                    shutil.copyfile(output, args.review_dir/("cage-"+name+".docx"))
        require(before == snapshot(project), "CAGE check changed the project")
        print("PASS CAGE", name)


def main(args):
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    rows = load("workflows.json")
    if args.review_dir:
        require(not args.fixtures_only, "Review needs a full import run")
        args.review_dir.mkdir()
    failures = []
    count = 0
    with TemporaryDirectory() as temp:
        root = Path(temp)
        shell = root/"shell.docx"
        subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell], cwd=ROOT, check=True)
        parts = make_source(shell)
        control = root/"handbook.docx"
        save(parts, control)
        inspect(control)
        for kind, reason in [("unexpected-loss", "tbl-parts"), ("stale-number", "Stale table"),
                             ("retarget", "REF tbl_parts"), ("lost-id", "Lost startup ID")]:
            damaged = root/(kind+".docx")
            save(mutate(parts, kind), damaged)
            try:
                inspect(damaged)
            except AssertionError as error:
                require(reason in str(error), "Unrelated failure: "+str(error))
                print("PASS comparator rejected", kind)
            else:
                raise AssertionError("Comparator missed "+kind)

        base = root/"base"
        initial = prepare(base, os.getenv("PANDOC") or "pandoc")
        cage_checks(cli, root, base, parts, initial, args)
        for row in rows:
            if "stagedEdit" in row:
                continue  # Production pre-publication injection awaits the staged verifier.
            for mode in ("normalize", "restructure"):
                name = row["case"]+"-"+mode
                work = root/name
                project = work/"Pump Handbook"
                shutil.copytree(base, project)
                state = project/".roundtrip"
                source = state/"source.docx"
                shutil.copyfile(root/"stale-number.docx" if "sourceEdit" in row else control, source)
                inventory = {**initial, "sourceSha256": digest(source.read_bytes())}
                write(state/"source.sha256", inventory["sourceSha256"])
                write(state/"document.map.json", json.dumps(inventory))
                case = Case("3", name, mode=mode, outline=row.get("outline", Case.outline),
                            settings=row.get("settings"))
                arrange(case, project, inventory)
                count += 1
                try:
                    exercise(cli, work, project, row, mode, args.fixtures_only)
                except (AssertionError, StopIteration) as error:
                    failures.append(name)
                    print("FAIL", name, error)
                else:
                    if args.review_dir and row[mode] == "allow":
                        shutil.copyfile(work/"rebuilt handbook.docx", args.review_dir/(name+".docx"))
                    print("READY" if args.fixtures_only else "PASS", name)
        if not args.fixtures_only and not failures:
            folder = root/"unchanged-normalize"
            safety(cli, folder, folder/"Pump Handbook")
        require(count == 16, "Unexpected case count")
    print(f"{count} cases, {len(failures)} failures")
    return int(bool(failures))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    parser.add_argument("--review-dir", type=Path, help="Copy passing DOCX files to a new directory")
    parser.add_argument("--fixtures-only", action="store_true", help="Check controls and preflight only")
    sys.exit(main(parser.parse_args()))
