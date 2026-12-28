import zipfile, copy, sys
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'; NS={'w':W}; q=lambda t:f'{{{W}}}{t}'
src,dst,lo,hi=sys.argv[1],sys.argv[2],int(sys.argv[3]),int(sys.argv[4])
z=zipfile.ZipFile(src)
doc=etree.fromstring(z.read('word/document.xml'))
body=doc.find('w:body',NS); ch=list(body); sect=body.find('w:sectPr',NS)
kept=[copy.deepcopy(c) for c in ch[lo:hi]]
if sect is not None: kept.append(copy.deepcopy(sect))
nd=etree.Element(doc.tag,nsmap=doc.nsmap)
for k,v in doc.attrib.items(): nd.set(k,v)
nb=etree.SubElement(nd,q('body'))
for c in kept: nb.append(c)
newxml=etree.tostring(nd,xml_declaration=True,encoding='UTF-8',standalone=True)
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as out:
    for n in z.namelist(): out.writestr(n,newxml if n=='word/document.xml' else z.read(n))
print('built',len(kept))
