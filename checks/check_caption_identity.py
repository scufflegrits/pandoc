"""Section 4 caption evidence, title boundaries and reference destinations."""
import argparse
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from check_split_tables import DOC, ET, ROOT, W, fixture, invoke, save, text


def check(cli, root):
    source = root/"control.docx"
    fixture(source, "one")
    with ZipFile(source) as z:
        parts = {k: z.read(k) for k in z.namelist()}
    for case in ["orphan", "wrong", "space", "sequence", "ambiguous", "missing"]:
        tree = ET.fromstring(parts[DOC])
        body = tree[0]
        cap = body[24]
        if case == "ambiguous":
            cap.addprevious(body[10])
            body.remove(body[10])  # remove displaced figure caption
        if case == "orphan":
            body.remove(body[25])
        if case == "wrong":
            next(cap.iter(W+"t")).text = "Figure "
            ref = list(body[13].iter(W+"fldSimple"))[-1]
            t = next(ref.iter(W+"t"))
            t.text = t.text.replace("Table","Figure")
        if case in ("wrong", "sequence", "orphan"):
            seq = list(cap.iter(W+"fldSimple"))[-1]
            seq.set(W+"instr", seq.get(W+"instr").replace("Table", "Figure"))
        list(cap.iter(W+"t"))[-1].text = ("" if case=="missing" else " ")+"Spare  parts"
        path = root/(case+".docx")
        save({**parts, DOC: ET.tostring(tree)}, path)
        original = path.read_bytes()
        report = path.with_suffix(".json")
        result = invoke(cli, root, ["lint", path, "--report", report])
        rows = json.loads(report.read_bytes())["findings"]
        codes = {r["code"] for r in rows}
        if case=="orphan":
            assert "DOCX021" in codes and "DOCX114" not in codes, codes
            continue
        assert not codes.intersection({"DOCX025","DOCX026","DOCX105","DOCX107"}), (case, rows)
        if case=="missing":
            assert "DOCX022" in codes, rows
            continue
        assert "DOCX022" not in codes and "DOCX021" not in codes, rows
        assert ("DOCX114" in codes) == (case!="space"), (case, rows)
        if case=="ambiguous":
            continue
        for mode, flags in [("single", []), ("split", ["--split","2"])]:
            project = root/(case+mode)
            out = project.with_suffix(".docx")
            for args in [["export", path, project, *flags], ["import", project, out, "-Final"]]:
                result = invoke(cli, root, args)
                assert result.returncode==0, (case, result.stdout, result.stderr)
            md = "\n".join(p.read_text(encoding="utf8") for p in project.rglob("*.md") if p.name!="export-report.md")
            assert "[Table](#tbl-parts)" in md, md
            assert "Table: Spare parts" in " ".join(md.split()) and "Figure: Spare" not in md, md
            assert original == path.read_bytes() == (project/(".roundtrip" if flags else ".")/"source.docx").read_bytes()
            with ZipFile(out) as z:
                body = ET.fromstring(z.read(DOC))[0]
            rebuilt = next(p for p in body.findall(W+"p") if "Spare parts" in " ".join(text(p).split()))
            assert text(rebuilt).startswith("Table ")
            assert any("SEQ Table" in f.get(W+"instr","") for f in rebuilt.iter(W+"fldSimple"))
            assert any(b.get(W+"name")=="Rt_tbl_parts" for b in rebuilt.iter(W+"bookmarkStart"))
            assert any("REF Rt_tbl_parts" in f.get(W+"instr","") for f in body.iter(W+"fldSimple"))
        print("PASS", case)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        check(cli, Path(tmp).resolve())
