"""Rebuild formatted tables without restoring old cell text."""
import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET
from check_assembly import ROOT, invoke
from check_reconstruction import DOC, W, save, text


def fixture(root, prefix, table_id="TableCaption", figure_id=None):
    with ZipFile(ROOT/"fixtures/modular/Handbook.docx") as z:
        parts = {k: z.read(k) for k in z.namelist()}
    tree = ET.fromstring(parts[DOC])
    b = tree[0]
    styles = ET.fromstring(parts["word/styles.xml"])
    # Some templates have a dedicated table caption but no canonical TableCaption ID.
    for node in styles.iter():
        for key in (W+"styleId", W+"val"):
            if node.get(key) == "TableCaption":
                node.set(key,table_id)
    b[24].find(W+"pPr/"+W+"pStyle").set(W+"val",table_id)
    for name in ("PictureTitle", "Indented", "Header", "Centered", "Left"):
        sid = figure_id if figure_id and name == "PictureTitle" else prefix+name
        s = ET.SubElement(styles, W+"style", {W+"type":"paragraph", W+"styleId":sid})
        ET.SubElement(s,W+"name",{W+"val":prefix+" "+name})
        props = ET.SubElement(s,W+"pPr")
        if name == "Indented":
            ET.SubElement(props,W+"ind",{W+"firstLine":"720"})
        if name in ("Header","Centered"):
            ET.SubElement(props,W+"jc",{W+"val":"center"})
        if name == "Header":
            ET.SubElement(ET.SubElement(s,W+"rPr"), W+"b")
    parts["word/styles.xml"] = ET.tostring(styles)
    table = b[25]
    props, grid = table[:2]
    props.remove(props.find(W+"tblStyle"))
    props.find(W+"tblW").attrib.update({W+"w":"8000", W+"type":"dxa"})
    borders = ET.Element(W+"tblBorders")
    props.insert(1,borders)
    for edge in ("top","left","bottom","right","insideH","insideV"):
        ET.SubElement(borders,W+edge,{W+"val":"single",W+"sz":"6"})
    for col,width in zip(grid, ("2000","6000")):
        col.set(W+"w",width)
    for i,row in enumerate(table.findall(W+"tr")):
        for j,c in enumerate(row.findall(W+"tc")):
            style = "Header" if not i else ("Centered" if not j else "Left")
            c.find(".//"+W+"pStyle").set(W+"val",prefix+style)
            if not i:
                edge = ET.SubElement(c.find(W+"tcPr"),W+"tcBorders")
                ET.SubElement(edge,W+"bottom",{W+"val":"single",W+"sz":"12"})
    last = table.findall(W+"tr")[-1].findall(W+"tc")[-1]
    note = deepcopy(last.find(W+"p"))
    note.find(".//"+W+"t").text = "Reserve"
    note.find(".//"+W+"pStyle").set(W+"val",prefix+"Centered")
    last.append(note)
    parts[DOC] = ET.tostring(tree)
    path = root/"input.docx"
    save(parts,path)
    return path


def check(cli, root, prefix):
    table_id, figure_id = "Caption-Table", "Caption-Figure"
    mapping = json.loads((ROOT/"checks/work-pc/captions.example.json").read_text())
    if prefix == "Renamed":
        table_id, figure_id = "RenamedTableTitle", "RenamedPictureTitle"
        mapping.update(TableCaption=table_id, FigureCaption=figure_id)
    src = fixture(root,prefix,table_id,figure_id)
    profile = root/"styles.json"
    mapping["FirstParagraph"] = prefix+"Indented"
    profile.write_text(json.dumps(mapping))
    os.environ["ROUNDTRIP_STYLES"] = str(profile)
    for name,flags in [("single",[]),("split",["--split","2"])]:
        def run(*args):
            result = invoke(cli,root,list(args))
            assert result.returncode == 0, result.stderr
        folder = root/name
        run("export",src,folder,*flags)
        if flags:
            outline = folder/"document.md"
            outline.write_text(outline.read_text(encoding="utf8").replace("mode: normalize","mode: restructure"),encoding="utf8")
        md, = [p for p in folder.rglob("*.md") if "Spare parts" in p.read_text(encoding="utf8") and "Seal" in p.read_text(encoding="utf8")]
        md.write_text(md.read_text(encoding="utf8").replace("Seal","Gasket"),encoding="utf8")
        out = root/(name+".docx")
        run("import",folder,out,"-Final")
        with ZipFile(out) as z:
            b = ET.fromstring(z.read(DOC))[0]
        def style(p):
            return p.find(W+"pPr/"+W+"pStyle").get(W+"val")
        assert style(next(p for p in b if "Spare parts" in text(p))) == table_id
        assert style(next(p for p in b if "Pump layout" in text(p))) == figure_id
        assert style(next(p for p in b if "This handbook covers" in text(p))) == prefix+"Indented"
        t = b.findall(W+"tbl")[-1]
        assert "Gasket" in text(t) and "Seal" not in text(t)
        assert [c.get(W+"w") for c in t.find(W+"tblGrid")] == ["2000","6000"]
        assert len(t.find(".//"+W+"tblBorders")) == 6
        assert t.find(".//"+W+"tblStyle") is None
        assert [e.get(W+"sz") for e in t.findall(".//"+W+"tcBorders/"+W+"bottom")] == ["12","12"]
        assert [style(p) for p in t.iter(W+"p")] == [prefix+k for k in ("Header","Header","Centered","Left","Centered")]
        assert "Reserve" in text(t) and t.find(".//"+W+"br") is None
        repeat = root/(name+"-repeat")
        run("export",out,repeat,*flags)
        run("import",repeat,root/(name+"-again.docx"),"-Final")
        with ZipFile(root/(name+"-again.docx")) as z:
            again = ET.fromstring(z.read(DOC))[0]
        assert style(next(p for p in again if "Spare parts" in text(p))) == table_id
        assert style(next(p for p in again if "Pump layout" in text(p))) == figure_id
        # Adding a row must not attach stale per-row formatting or drop the new content.
        lines = md.read_text(encoding="utf8").splitlines()
        idx = next(i for i,line in enumerate(lines) if "Gasket" in line)
        lines.insert(idx+1, "| Valve | 4 |")
        md.write_text("\n".join(lines)+"\n",encoding="utf8")
        changed = root/(name+"-changed.docx")
        run("import",folder,changed,"-Final")
        with ZipFile(changed) as z:
            extra = ET.fromstring(z.read(DOC))[0].findall(W+"tbl")[-1]
        assert "Valve" in text(extra) and len(extra.findall(W+"tr")) == 3
        assert extra.find(".//"+W+"tblBorders") is None
        print("PASS",prefix,name)


if __name__ == "__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--exe",type=Path)
    args=parser.parse_args()
    cli=[args.exe.resolve()] if args.exe else ["dotnet",ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    for prefix in ("Example","Renamed"):
        with TemporaryDirectory() as tmp:
            check(cli,Path(tmp).resolve(),prefix)
