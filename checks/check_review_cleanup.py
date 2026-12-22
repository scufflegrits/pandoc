"""Whole-document review cleanup on disposable copies of the synthetic Handbook."""
import argparse
import hashlib
import json
import shutil
from pathlib import Path
import posixpath
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from check_split_tables import ROOT, DOC, ET, W, fixture, invoke, save, text, run


def source(root):
    path=root/"review.docx"
    fixture(path,"one")
    with ZipFile(path) as z:
        parts={k:z.read(k) for k in z.namelist()}
    def edit(p,n):
        attrs={W+"id":str(n),W+"author":"Synthetic Reviewer"}
        deleted=ET.SubElement(p,W+"del",attrs)
        ET.SubElement(ET.SubElement(deleted,W+"r"),W+"delText").text="REMOVED"
        run(ET.SubElement(p,W+"ins",{**attrs,W+"id":str(n+1)})," Accepted"+str(n))
    doc=ET.fromstring(parts[DOC])
    body=doc[0]
    edit(body[8],10)
    edit(body.findall(W+"tbl")[-1].findall(W+"tr")[1].findall(W+"tc")[1].find(W+"p"),20)
    cover=ET.Element(W+"p")
    body.insert(1,cover)
    edit(cover,30)
    ET.SubElement(cover,W+"commentRangeStart",{W+"id":"1"})
    run(cover," Reviewed")
    ET.SubElement(cover,W+"commentRangeEnd",{W+"id":"1"})
    ET.SubElement(ET.SubElement(cover,W+"r"),W+"commentReference",{W+"id":"1"})
    parts[DOC]=ET.tostring(doc)
    for n,key in [(40,"pilotHeader"),(50,"pilotFooter"),(60,"footnotes")]:
        file="word/"+key+".xml"
        story=ET.fromstring(parts[file])
        parent=story
        if n==60:
            parent=ET.SubElement(story,W+"footnote",{W+"id":"3"})
            ET.SubElement(ET.SubElement(cover,W+"r"),W+"footnoteReference",{W+"id":"3"})
            parts[DOC]=ET.tostring(doc)
        p=ET.SubElement(parent,W+"p")
        run(p,"Keep")
        edit(p,n)
        parts[file]=ET.tostring(story)
    settings=ET.fromstring(parts["word/settings.xml"])
    settings.insert(0,ET.Element(W+"trackRevisions"))
    parts["word/settings.xml"]=ET.tostring(settings)
    core=ET.fromstring(parts["docProps/core.xml"])
    core.find("{*}creator").text="Synthetic Author"
    parts["docProps/core.xml"]=ET.tostring(core)
    comments=ET.fromstring(parts["word/comments.xml"])
    w14="{http://schemas.microsoft.com/office/word/2010/wordml}"
    w15="{http://schemas.microsoft.com/office/word/2012/wordml}"
    extended=ET.Element(w15+"commentsEx")
    for i in (1,2):
        comment=ET.SubElement(comments,W+"comment",{W+"id":str(i),W+"author":"Synthetic Reviewer"})
        run(ET.SubElement(comment,W+"p",{w14+"paraId":f"{i:08d}"}),"REVIEW MESSAGE")
        item=ET.SubElement(extended,w15+"commentEx",{w15+"paraId":f"{i:08d}",w15+"done":"1"})
        if i==2: item.set(w15+"paraIdParent","00000001")
    parts["word/comments.xml"]=ET.tostring(comments)
    people=ET.Element(w15+"people")
    ET.SubElement(people,w15+"person",{w15+"author":"Synthetic Reviewer"})
    types=ET.fromstring(parts["[Content_Types].xml"])
    rels=ET.fromstring(parts["word/_rels/document.xml.rels"])
    for name,node in [("commentsExtended",extended),("people",people)]:
        parts["word/"+name+".xml"]=ET.tostring(node)
        ET.SubElement(types,"{http://schemas.openxmlformats.org/package/2006/content-types}Override",
            PartName="/word/"+name+".xml",ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml."+name+"+xml")
        ET.SubElement(rels,"{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
            Id="r"+name,Type="http://schemas.microsoft.com/office/2011/relationships/"+name,Target=name+".xml")
    parts["[Content_Types].xml"]=ET.tostring(types)
    parts["word/_rels/document.xml.rels"]=ET.tostring(rels)
    save(parts,path)
    return path,parts


def verify(out):
    with ZipFile(out) as z:
        assert not any(k.startswith(("word/comments","word/people")) for k in z.namelist())
        for key in z.namelist():
            if not key.endswith(".xml"): continue
            data=z.read(key)
            assert not any(x in data for x in (b"REMOVED",b"Synthetic Reviewer",b"REVIEW MESSAGE")),key
            assert not any(ET.QName(x).localname in ("trackRevisions","commentReference","commentRangeStart",
                "commentRangeEnd","ins","del") for x in ET.fromstring(data).iter()),key
        # Desktop Word renames parts on save. Follow relationships.
        rels=ET.fromstring(z.read("word/_rels/document.xml.rels"))
        for kind,ids in [("document",[10,20,30]),("header",[40]),("footer",[50]),("footnotes",[60])]:
            paths=[DOC] if kind=="document" else [
                posixpath.normpath(posixpath.join("word",r.get("Target"))).lstrip("/")
                for r in rels if r.get("Type").endswith("/"+kind)]
            value=" ".join(text(ET.fromstring(z.read(part))) for part in set(paths))
            assert all(value.count("Accepted"+str(n))==1 for n in ids),(kind,ids)
        assert b"Synthetic Author" in z.read("docProps/core.xml")


def check(cli,root):
    path,parts=source(root)
    original=path.read_bytes()
    for mode,flags in [("single",[]),("split",["--split","2"])]:
        project=root/mode
        out=root/(mode+".docx")
        for args in [["export",path,project,*flags],["import",project,out,"-Final"]]:
            result=invoke(cli,root,args)
            assert result.returncode==0,result.stderr
        verify(out)
        report=(project/"export-report.md").read_text(encoding="utf8")
        assert "12 revision elements" in report and "2 comments" in report and "REVIEW MESSAGE" not in report,report
        assert original==path.read_bytes()==(project/(".roundtrip" if flags else ".")/"source.docx").read_bytes()
        print("PASS",mode,"accepted stories, comments, tracking, author, unchanged snapshot")
    for case in ("structural","residual"):
        header=ET.fromstring(parts["word/pilotHeader.xml"])
        if case=="structural":
            ET.SubElement(header,W+"ins",{W+"author":"Reviewer",W+"id":"71"})
        else:
            ET.SubElement(ET.SubElement(header[-1],W+"r"),W+"delText").text="retained"
        bad=root/(case+".docx")
        save({**parts,"word/pilotHeader.xml":ET.tostring(header)},bad)
        folder=root/case
        r=invoke(cli,root,["export",bad,folder])
        assert r.returncode and not folder.exists() and "header" in r.stderr.lower(),r.stderr
        print("PASS refused",case)
        # Exercise the import gate with a matching legacy project whose
        # snapshot still contains unresolved material. Leave controls intact.
        for mode in ("single","split"):
            legacy=root/(case+"-"+mode)
            shutil.copytree(root/mode,legacy)
            state=legacy/(".roundtrip" if mode=="split" else ".")
            shutil.copyfile(bad,state/"source.docx")
            digest=hashlib.sha256(bad.read_bytes()).hexdigest().upper()
            (state/"source.sha256").write_text(digest)
            if mode=="split":
                manifest=state/"document.map.json"
                data=json.loads(manifest.read_bytes())
                data["sourceSha256"]=digest
                manifest.write_text(json.dumps(data))
            output=root/(case+"-"+mode+".docx")
            result=invoke(cli,root,["import",legacy,output,"-Final"])
            assert result.returncode and not output.exists() and "header" in result.stderr.lower(),result.stderr
            print("PASS blocked final",mode,case)


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--exe",type=Path)
    parser.add_argument("--review-dir",type=Path)
    args=parser.parse_args()
    cli=[args.exe.resolve()] if args.exe else ["dotnet",ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        root=Path(tmp).resolve()
        if args.review_dir:
            root=args.review_dir.resolve()
            root.mkdir()
        check(cli,root)
