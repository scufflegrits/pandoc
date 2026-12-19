from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
import subprocess,io,os,sys
w='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
data=subprocess.check_output([os.getenv('PANDOC','pandoc'),'-f','markdown-implicit_figures-table_captions','-t','docx','-o','-'],input=b'''Pump handbook

# Equipment

Inspect the pump.

Table: Parts list

| Part | Count |
|------|-------|
| Pump | 1 |

![](fixtures/media/layout.png)

Figure: Equipment layout

# Procedure

Start the pump.
''')
with ZipFile(io.BytesIO(data)) as z: parts={n:z.read(n) for n in z.namelist()}
d=E.fromstring(parts['word/document.xml'])
body=d.find(w+'body')
toc=E.Element(w+'p')
field=E.SubElement(toc,w+'fldSimple',{w+'instr':r' TOC \o "1-6" \h \z \t "Supplement A Level 1,1,Supplement A Level 2,2,Supplement B Level 1,1,Supplement B Level 2,2" '})
E.SubElement(E.SubElement(field,w+'r'),w+'t').text='Update contents'
body.insert(0,toc)
for p in body.findall(w+'p'):
 text=''.join(p.itertext())
 if text in ['Pump handbook','Inspect the pump.','Equipment layout','Figure: Equipment layout']:
  pr=p.find(w+'pPr')
  sec=E.SubElement(pr,w+'sectPr')
  if text.startswith('Figure'):
   E.SubElement(sec,w+'pgSz',{w+'orient':'landscape',w+'w':'15840',w+'h':'12240'})
  if text=='Pump handbook': E.SubElement(sec,w+'pgNumType',{w+'fmt':'lowerRoman'})
 if text=='Start the pump.':
  old=p.find(w+'r')
  p.remove(old)
  for tag,ident,content in [('del','1','Discarded wording.'),('ins','2',text)]:
   rev=E.SubElement(p,w+tag,{w+'id':ident,w+'author':'Sample Reviewer'})
   E.SubElement(E.SubElement(rev,w+'r'),w+('delText' if tag=='del' else 't')).text=content
 if text.startswith(('Table:','Figure:')):
  label,title=text.split(': ')
  p.find('.//'+w+'t').text=label+' '
  for code in [r'STYLEREF 1 \s',fr'SEQ {label} \* ARABIC \s 1']:
   if code.startswith('SEQ'): E.SubElement(E.SubElement(p,w+'r'),w+'noBreakHyphen')
   f=E.SubElement(p,w+'fldSimple',{w+'instr':code})
   E.SubElement(E.SubElement(f,w+'r'),w+'t').text='1'
  E.SubElement(E.SubElement(p,w+'r'),w+'t',{'{http://www.w3.org/XML/1998/namespace}space':'preserve'}).text='  '+title
parts['word/document.xml']=E.tostring(d)
# Word needs a numbered heading for the live chapter reference.
n=E.fromstring(parts['word/numbering.xml'])
abstract=E.Element(w+'abstractNum',{w+'abstractNumId':'991'})
n.find(w+'num').addprevious(abstract)
level=E.SubElement(abstract,w+'lvl',{w+'ilvl':'0'})
for tag,value in [('start','1'),('numFmt','decimal'),('pStyle','Heading1'),('lvlText','%1.')]:
 E.SubElement(level,w+tag,{w+'val':value})
num=E.SubElement(n,w+'num',{w+'numId':'1001'})
E.SubElement(num,w+'abstractNumId',{w+'val':'991'})
parts['word/numbering.xml']=E.tostring(n)
styles=E.fromstring(parts['word/styles.xml'])
props=styles.find(f"{w}style[@{w}styleId='Heading1']/{w}pPr")
number=E.Element(w+'numPr')
props.insert(0,number)
E.SubElement(number,w+'numId',{w+'val':'1001'})
level=E.SubElement(n.find(f"{w}abstractNum[@{w}abstractNumId='991']"),w+'lvl',{w+'ilvl':'1'})
for tag,value in [('start','1'),('numFmt','decimal'),('pStyle','Heading2'),('lvlText','%1.%2')]:
 E.SubElement(level,w+tag,{w+'val':value})
props=styles.find(f"{w}style[@{w}styleId='Heading2']/{w}pPr")
number=E.Element(w+'numPr')
props.insert(0,number)
E.SubElement(number,w+'ilvl',{w+'val':'1'})
E.SubElement(number,w+'numId',{w+'val':'1001'})
def style(key,name,base):
 node=E.SubElement(styles,w+'style',{w+'type':'paragraph',w+'styleId':key})
 E.SubElement(node,w+'name',{w+'val':name})
 E.SubElement(node,w+'basedOn',{w+'val':base})
 return E.SubElement(node,w+'pPr')

style('SupplementTitle','Supplement Title','Normal')
for index,letter in enumerate('AB',1002):
 abstract=E.Element(w+'abstractNum',{w+'abstractNumId':str(index)})
 n.find(w+'num').addprevious(abstract)
 num=E.SubElement(n,w+'num',{w+'numId':str(index)})
 E.SubElement(num,w+'abstractNumId',{w+'val':str(index)})
 for depth in (1,2):
  key=f'Supplement{letter}Level{depth}'
  level=E.SubElement(abstract,w+'lvl',{w+'ilvl':str(depth-1)})
  for tag,value in [('start','1'),('numFmt','decimal'),('pStyle',key),('lvlText',letter+('%1.' if depth==1 else '%1.%2'))]:
   E.SubElement(level,w+tag,{w+'val':value})
  pr=style(key,f'Supplement {letter} Level {depth}','Normal')
  number=E.SubElement(pr,w+'numPr')
  E.SubElement(number,w+'ilvl',{w+'val':str(depth-1)})
  E.SubElement(number,w+'numId',{w+'val':str(index)})
parts['word/numbering.xml']=E.tostring(n)
for key in ('PumpData','PumpReference','PumpCellBullet','PumpBullet','PumpOrdered'):
 style(key,key,'Normal')
for ident,key,fmt in [(1100,'PumpBullet','bullet'),(1101,'PumpOrdered','decimal'),(1102,'PumpCellBullet','bullet')]:
 abstract=E.Element(w+'abstractNum',{w+'abstractNumId':str(ident)})
 n.find(w+'num').addprevious(abstract)
 E.SubElement(abstract,w+'multiLevelType',{w+'val':'multilevel'})
 for depth in range(9):
  lvl=E.SubElement(abstract,w+'lvl',{w+'ilvl':str(depth)})
  for tag,value in [('start','1'),('numFmt',fmt),('lvlText','•' if fmt=='bullet' else f'%{depth+1}.')]:
   E.SubElement(lvl,w+tag,{w+'val':value})
  E.SubElement(E.SubElement(lvl,w+'pPr'),w+'ind',{w+'left':str(360*(depth+1)),w+'hanging':'240'})
 num=E.SubElement(n,w+'num',{w+'numId':str(ident)})
 E.SubElement(num,w+'abstractNumId',{w+'val':str(ident)})
 pr=styles.find(f"{w}style[@{w}styleId='{key}']/{w}pPr")
 E.SubElement(E.SubElement(pr,w+'numPr'),w+'numId',{w+'val':str(ident)})
parts['word/numbering.xml']=E.tostring(n)
parts['word/styles.xml']=E.tostring(styles)
with ZipFile(sys.argv[1],'x',ZIP_DEFLATED) as z:
 for n,data in parts.items(): z.writestr(n,data)
