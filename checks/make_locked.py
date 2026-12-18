"""Add synthetic locked items to the pump fixture. Run after make_thin.py."""
from copy import deepcopy
from pathlib import Path
import sys
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E

source, target = map(Path, sys.argv[1:])
with ZipFile(source) as archive:
    parts = {n: archive.read(n) for n in archive.namelist()}
w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
c = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
doc = E.fromstring(parts['word/document.xml'])
body = doc.find(w+'body')
table = body.find(w+'tbl')
cell = table.findall(w+'tr')[1].find(w+'tc')
nested = deepcopy(table)
nested.find('.//'+w+'t').text = 'Nested detail'
cell.append(nested)
cell.append(E.Element(w+'p'))
image = next(p for p in body.findall(w+'p') if p.find('.//'+w+'drawing') is not None)
chart = deepcopy(image)
chart.find('.//{*}docPr').set('id','501')
graphic = chart.find('.//{*}graphicData')
graphic.clear()
graphic.set('uri',c)
E.SubElement(graphic,'{'+c+'}chart',{'{'+r+'}id':'rChart'})
image.append(E.fromstring(f'''<w:r xmlns:w="{w[1:-1]}" xmlns:v="urn:schemas-microsoft-com:vml">
<w:pict><v:rect id="Mark" style="position:absolute;width:120pt;height:18pt">
<v:textbox><w:txbxContent><w:p><w:r><w:t>SAMPLE MARKING</w:t></w:r></w:p></w:txbxContent></v:textbox>
</v:rect></w:pict></w:r>'''))
end = body.find(w+'sectPr')
end.addprevious(chart)
end.addprevious(E.fromstring(f'''<w:p xmlns:w="{w[1:-1]}" xmlns:r="{r}"
 xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml">
<w:r><w:object><v:rect id="Attachment" style="width:40pt;height:30pt"/>
<o:OLEObject Type="Embed" ProgID="Word.Document.12" ShapeID="Attachment" DrawAspect="Icon"
 ObjectID="_123456789" r:id="rPackage"/></w:object></w:r></w:p>'''))
rels = E.fromstring(parts['word/_rels/document.xml.rels'])
types = E.fromstring(parts['[Content_Types].xml'])
def add(key,kind,path,mime,data):
    E.SubElement(rels,rels[0].tag,Id=key,Type=r+'/'+kind,Target=path)
    E.SubElement(types,types.tag.replace('Types','Override'),PartName='/word/'+path,ContentType=mime)
    parts['word/'+path]=data
add('rChart','chart','charts/chart1.xml','application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    f'''<c:chartSpace xmlns:c="{c}"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/>
    <c:order val="0"/><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/>
    <c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt>
    </c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>'''.encode())
add('rPackage','package','embeddings/detail.docx',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',source.read_bytes())
parts['word/document.xml']=E.tostring(doc)
parts['word/_rels/document.xml.rels']=E.tostring(rels)
parts['[Content_Types].xml']=E.tostring(types)
with ZipFile(target,'x',ZIP_DEFLATED) as archive:
    for name,data in parts.items():
        archive.writestr(name,data)
