"""Unchanged reference tables retain layout when the heading and cells identify one table."""
import argparse
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from check_visual_styles import ROOT, DOC, W, ET, fixture, invoke, save, text


def test(cli,root):
    original=fixture(root,"Layout")
    with ZipFile(original) as z:
        parts={name:z.read(name) for name in z.namelist()}
    tree=ET.fromstring(parts[DOC])
    body=tree[0]
    sample=deepcopy(body[25])
    last=sample.findall(W+"tr")[-1].findall(W+"tc")[1]
    last.remove(last.findall(W+"p")[1])
    sample.find(".//"+W+"t").text="Reference"
    for p in sample.iter(W+"p"):
        ET.SubElement(p.find(W+"pPr"),W+"jc",{W+"val":"center"})
    for i,width in [(18,1200),(15,2100),(8,1800)]:
        table=deepcopy(sample)
        for c,size in zip(table.iter(W+"gridCol"),(width,8000-width)):
            c.set(W+"w",str(size))
        body[i].addnext(table)
        if i==8:
            table.addnext(deepcopy(sample))
    src=root/"tables.docx"
    save({**parts,DOC:ET.tostring(tree)},src)
    def run(*args):
        result=invoke(cli,root,list(args))
        assert not result.returncode,result.stderr
    for mode,flags in [("single",[]),("split",["--split","2"])]:
        path=src
        for i in (1,2):
            project=root/(mode+str(i))
            run("export",path,project,*flags)
            path=root/(mode+str(i)+".docx")
            run("import",project,path,"-Final")
            with ZipFile(path) as z:
                tables=[t for t in ET.fromstring(z.read(DOC))[0].findall(W+"tbl") if "Reference" in text(t)]
            assert len(tables)==4
            assert all(t.find(".//"+W+"tblBorders") is None for t in tables[:2])
            for table,width in zip(tables[2:],("2100","1200")):
                assert table.find(".//"+W+"gridCol").get(W+"w")==width
                assert all(p.find(W+"pPr/"+W+"jc").get(W+"val")=="center" for p in table.iter(W+"p"))
        print("PASS",mode,"two cycles and ambiguous controls")


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--exe",type=Path)
    args=parser.parse_args()
    cli=[args.exe.resolve()] if args.exe else ["dotnet",ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        test(cli,Path(tmp).resolve())
