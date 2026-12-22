"""Synthetic first-page and running stories with reused paragraph styles."""
from copy import deepcopy
from check_styled_cover import (DOC, E, W, ROOT, Path, TemporaryDirectory, ZipFile, argparse,
    invoke, json, os, run, sample, save, subprocess, sys, text)

R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"



def setup(shell, prefix):
    roles, parts = sample(shell, prefix)
    doc = E.fromstring(parts[DOC])
    section = next(doc.iter(W+"sectPr"))
    rels = E.fromstring(parts["word/_rels/document.xml.rels"])
    types = E.fromstring(parts["[Content_Types].xml"])
    for kind in ("header","footer"):
        name = "pilot"+kind.title()+".xml"
        target = "first"+name
        rel = deepcopy(next(x for x in rels if x.get("Id")=="rPilot"+kind))
        rel.set("Id","first"+kind)
        rel.set("Target",target)
        rels.append(rel)
        entry = deepcopy(next(x for x in types if x.get("PartName")=="/word/"+name))
        entry.set("PartName","/word/"+target)
        types.append(entry)
        section.insert(0,E.Element(W+kind+"Reference",{W+"type":"first",R+"id":"first"+kind}))
        for file,value in [(target,"COVER "+kind.upper()),(name,kind.upper())]:
            root = E.fromstring(parts["word/"+name])
            for t in root.iter(W+"t"):
                t.text = value
            if kind=="header":
                for r in root.iter(W+"r"):
                    r.insert(0,E.Element(W+"tab"))
                    E.SubElement(r,W+"tab")
            parts["word/"+file] = E.tostring(root)
    E.SubElement(section,W+"titlePg")
    # A separate appendix footer must remain referenced after reconstruction.
    body=doc.find(W+"body")
    for i in (14,17):
        props=body[i].find(W+"pPr")
        if props is None:
            props=E.Element(W+"pPr")
            body[i].insert(0,props)
        props.append(deepcopy(body[-1]))
    end=body[-1].find(W+"footerReference")
    end.set(R+"id","appendixFooter")
    rel=deepcopy(next(x for x in rels if x.get("Id")=="rPilotfooter"))
    rel.set("Id","appendixFooter")
    rel.set("Target","appFooter.xml")
    rels.append(rel)
    entry=deepcopy(next(x for x in types if x.get("PartName")=="/word/pilotFooter.xml"))
    entry.set("PartName","/word/appFooter.xml")
    types.append(entry)
    parts["word/appFooter.xml"]=parts["word/pilotFooter.xml"]
    parts["word/_rels/document.xml.rels"] = E.tostring(rels)
    parts["[Content_Types].xml"] = E.tostring(types)
    parts[DOC] = E.tostring(doc)
    return roles,parts


def check(cli, root):
    shell = root/"shell.docx"
    subprocess.run([sys.executable, ROOT/"checks/make_thin.py", shell],check=True,cwd=ROOT)
    def call(*args):
        result = invoke(cli,root,list(args))
        assert result.returncode==0,(args,result.stderr)
    for prefix in ("Example","Renamed"):
        roles,parts = setup(shell,prefix)
        path = root/(prefix+".docx")
        config = root/"styles.json"
        os.environ["ROUNDTRIP_STYLES"]=str(config)
        def export(name):
            config.write_text(json.dumps(roles))
            save(parts,path)
            project = root/(prefix+name)
            call("export",path,project,"--split","2")
            assert path.read_bytes()==(project/".roundtrip/source.docx").read_bytes()
            return project
        project = export("independent")
        manifest = project/"document.md"
        md = manifest.read_text(encoding="utf8")
        for line in ['marking: "HEADER"','footer_marking: "FOOTER"',
                     'cover_header_marking: "COVER HEADER"','cover_footer_marking: "COVER FOOTER"']:
            assert line in md, md
        call("import",project,root/(prefix+"-normalize.docx"),"-Final")
        manifest.write_text(md.replace("mode: normalize","mode: restructure")
            .replace('marking: "HEADER"','marking: "DEFAULT"\nheader_marking: "TOP"')
            .replace("COVER HEADER","FIRST").replace("COVER FOOTER","LAST").replace('"FOOTER"','"BOTTOM"'))
        out = root/(prefix+"-edit.docx")
        call("import",project,out,"-Final")
        with ZipFile(out) as z:
            assert len(list(E.fromstring(z.read("word/pilotHeader.xml")).iter(W+"tab")))==4
            assert text(E.fromstring(z.read("word/appFooter.xml")))=="BOTTOMBOTTOM"
            for name,value in zip(("pilotHeader","pilotFooter","firstpilotHeader","firstpilotFooter"),
                                  ("TOP","BOTTOM","FIRST","LAST")):
                assert text(E.fromstring(z.read("word/"+name+".xml")))==value*2
        print("PASS",prefix,"independent page markings")

        roles["HeaderIdentifier"]=prefix+"Id"
        styles=E.fromstring(parts["word/styles.xml"])
        style=E.SubElement(styles,W+"style",{W+"type":"paragraph", W+"styleId":prefix+"Id"})
        E.SubElement(style,W+"name",{W+"val":prefix+"Id"})
        parts["word/styles.xml"]=E.tostring(styles)
        header=E.fromstring(parts["word/pilotHeader.xml"])
        for _ in range(2):
            p=E.SubElement(header,W+"p")
            E.SubElement(E.SubElement(p,W+"pPr"),W+"pStyle",{W+"val":prefix+"Id"})
            for chunk in ("OLD",", Rev ","0"):
                run(p,chunk)
        parts["word/pilotHeader.xml"]=E.tostring(header)
        project=export("ids")
        report=root/(prefix+".json")
        call("lint",path,"--report",report)
        assert "DOCX118" in {r["code"] for r in json.loads(report.read_bytes())["findings"]}
        for mode in ("single","normalize","edit"):
            if mode=="single":
                project1=root/(prefix+"-one")
                call("export",path,project1)
            if mode=="edit":
                f=project/"document.md"
                f.write_text(f.read_text().replace("normalize","restructure").replace("DEMO-111","DEMO-222").replace("Rev 1","Rev 2"))
            out=root/(prefix+"-id-"+mode+".docx")
            call("import",project1 if mode=="single" else project,out,"-Final")
            with ZipFile(out) as z:
                values=[text(p) for p in E.fromstring(z.read("word/pilotHeader.xml")).findall(W+"p")]
                assert values[-2:]==["DEMO-222, Rev 2" if mode=="edit" else "DEMO-111, Rev 1"]*2,values
            result=invoke(cli,root,["lint",out])
            assert result.returncode==0 and "DOCX118" not in result.stdout
        print("PASS",prefix,"cover identifiers in both workflows")


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--exe",type=Path)
    args=parser.parse_args()
    cli=[args.exe.resolve()] if args.exe else ["dotnet",ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as tmp:
        check(cli,Path(tmp).resolve())
