"""Exercise locked objects on an export from make_locked.py in disposable copies."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as E
import shutil
import subprocess
import sys

root=Path(__file__).resolve().parents[1]
dll=root/'src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll'
cli = sys.argv[2:] or ["dotnet", dll]
source=Path(sys.argv[1])
def blocks(path):
    with ZipFile(path) as z:
        body=E.fromstring(z.read('word/document.xml')).find('{*}body')
        def shape(e):
            return (e.tag,dict(e.attrib),None if len(e) and not (e.text or "").strip() else e.text,tuple(map(shape,e)))
        objects={}
        for child in body:
            for key,tag in [('table','tbl'),('figure','pict'),('chart','chart'),('embedded','OLEObject')]:
                if child.find('.//{*}'+tag) is not None:
                    objects[key]=shape(child)
        data={n:z.read(n) for n in z.namelist() if n.startswith(('word/charts/','word/embeddings/','word/media/'))}
        return objects,data

original,payload=blocks(source/'source.docx')
assert len(original)==4 and len(payload)==3
with TemporaryDirectory() as work:
    folder=Path(work)/'draft'
    shutil.copytree(source,folder)
    md=folder/'body.md'
    base=md.read_text()
    chart=next(s for s in base.splitlines() if 'locked:chart-' in s)
    def run(case,content,error=None,final=False):
        md.write_text(content)
        out=folder/(case+'.docx')
        result=subprocess.run([*cli,'import',folder,out]+(['-Final'] if final else []),
                              capture_output=True,text=True)
        if error:
            assert result.returncode and error in result.stderr and not out.exists(),result.stderr
        else:
            assert result.returncode==0,result.stderr
        print('PASS',case)
        return out
    assert blocks(run('unchanged',base))==(original,payload)
    moved=base.replace(chart,'').replace('# Equipment\n','# Equipment\n\n'+chart+'\n')
    obj,data=blocks(run('move',moved))
    assert next(iter(obj))=='chart' and obj==original and data==payload
    run('duplicate',base+'\n'+chart+'\n','duplicate')
    run('foreign',base.replace(chart,chart.rsplit('-',1)[0]+'-999 -->'),'invalid')
    removed=base[:base.index('Table: Parts list')]+base[base.index('<!-- section:end -->'):base.index(chart)]
    run('final',removed,'blocked',True)
    assert blocks(run('delete',removed))==({},{})
    assert (folder/'warnings.txt').read_text().count('Deleted locked item')==4
    print('PASS payload preservation and cleanup')
