"""Typed substeps and optional table style guidance in two synthetic profiles."""
import argparse
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from check_split_tables import DOC, ET, ROOT, W, fixture, invoke, save, text


def check(cli, root):
    path = root/"typed.docx"
    fixture(path, "one")
    with ZipFile(path) as z:
        parts = {k:z.read(k) for k in z.namelist()}
    tree = ET.fromstring(parts[DOC])
    rows = tree[0].findall(W+"tbl")[-1].findall(W+"tr")
    for row, value in zip(rows[1:], ["1. Inspect panel","2) Check bolts","3.14 release","4.1.2 version"]):
        row.findall(W+"tc")[1].find(".//"+W+"t").text = value
    styles = ET.fromstring(parts["word/styles.xml"])
    for name in ["Local","Renamed"]:
        profile = {}
        for role in ["TableHeaderText","TableBodyText"]:
            profile[role]=name+role
            style=ET.SubElement(styles,W+"style",{W+"styleId":name+role,W+"type":"paragraph"})
            ET.SubElement(style,W+"name",{W+"val":name+" "+role})
        for i,row in enumerate(rows):
            for j,cell in enumerate(row.findall(W+"tc")):
                cell.find(".//"+W+"pStyle").set(W+"val","Compact" if i<2 and j==1 else profile["TableHeaderText" if i==0 else "TableBodyText"])
        save({**parts,DOC:ET.tostring(tree),"word/styles.xml":ET.tostring(styles)},path)
        config=root/"map.json"
        config.write_text(json.dumps(profile))
        os.environ["ROUNDTRIP_STYLES"]=str(config)
        report=root/(name+".json")
        result=invoke(cli,root,["lint",path,"--report",report])
        assert result.returncode==0, result.stderr
        findings=json.loads(report.read_bytes())["findings"]
        assert [r["excerpt"] for r in findings if r["code"]=="DOCX115"]==["1. Inspect panel","2) Check bolts"],findings
        mismatches=[r for r in findings if r["code"]=="DOCX116"]
        assert len(mismatches)==2 and all(name in r["fix"] and "cell 2" in r["location"] for r in mismatches)
        assert sum(r["code"]=="DOCX117" for r in findings)==1
        project=root/name
        out=root/(name+".docx")
        for args in [["export",path,project,"--split","2"],["import",project,out,"-Final"]]:
            result=invoke(cli,root,args)
            assert result.returncode==0,result.stderr
        with ZipFile(out) as z:
            table=ET.fromstring(z.read(DOC))[0].findall(W+"tbl")[-1]
        assert text(table)==text(tree[0].findall(W+"tbl")[-1]) and not list(table.iter(W+"numPr"))
        print("PASS",name,"typed substeps, versions and mapped table guidance")


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--exe",type=Path)
    args=parser.parse_args()
    cli=[args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        check(cli,Path(tmp).resolve())
