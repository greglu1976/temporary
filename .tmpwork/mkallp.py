import zipfile, copy, sys
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'; NS={'w':W}; q=lambda t:f'{{{W}}}{t}'
src,dst=sys.argv[1],sys.argv[2]
z=zipfile.ZipFile(src)
doc=etree.fromstring(z.read('word/document.xml'))
body=doc.find('w:body',NS); ch=list(body); sect=body.find('w:sectPr',NS)
kept=[]
for c in ch[:-1]:
    tag=etree.QName(c).localname
    if tag=='p': kept.append(copy.deepcopy(c))
    elif tag=='tbl':
        # заглушка: одна строка, одна ячейка, минимум текста
        t=etree.Element(q('tbl'))
        tr=etree.SubElement(t,q('tr')); tc=etree.SubElement(tr,q('tc'))
        p=etree.SubElement(tc,q('p')); r=etree.SubElement(p,q('r')); tt=etree.SubElement(r,q('t')); tt.text='[таблица]'
        kept.append(t)
nd=etree.Element(doc.tag,nsmap=doc.nsmap)
for k,v in doc.attrib.items(): nd.set(k,v)
nb=etree.SubElement(nd,q('body'))
for c in kept: nb.append(c)
if sect is not None: nb.append(copy.deepcopy(sect))
newxml=etree.tostring(nd,xml_declaration=True,encoding='UTF-8',standalone=True)
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as out:
    for n in z.namelist(): out.writestr(n,newxml if n=='word/document.xml' else z.read(n))
print('kept',len(kept),'xml',len(newxml))
