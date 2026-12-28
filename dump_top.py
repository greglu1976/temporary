import zipfile, sys, re
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W}
def q(t): return f'{{{W}}}{t}'
def inline(el):
    out=[]
    for n in el.iter():
        tag=etree.QName(n).localname
        if tag=='t' and n.text: out.append(n.text)
        elif tag=='instrText' and n.text: out.append('⟦'+n.text.strip()+'⟧')
        elif tag=='tab': out.append('\t')
        elif tag=='br': out.append('⏎')
        elif tag=='bookmarkStart': out.append('⟨bm:'+n.get(q('name'))+'⟩')
        elif tag=='bookmarkEnd': out.append('⟨/bm⟩')
        elif tag=='drawing': out.append('⟨DRAWING⟩')
        elif tag=='object': out.append('⟨OBJECT⟩')
        elif tag=='pict': out.append('⟨PICT⟩')
        elif tag=='fldChar': out.append('⟨fld:'+n.get(q('fldCharType'))+'⟩')
    return ''.join(out)
def dump(fname):
    z=zipfile.ZipFile(fname); doc=etree.fromstring(z.read('word/document.xml'))
    body=doc.find('w:body',NS)
    print('\n###',fname)
    for i,c in enumerate(list(body)):
        tag=etree.QName(c).localname
        if tag=='p':
            ps=c.find('w:pPr/w:pStyle',NS); st=ps.get(q('val')) if ps is not None else '-'
            num=c.find('w:pPr/w:numPr',NS)
            ni=num.find('w:numId',NS).get(q('val')) if num is not None and num.find('w:numId',NS) is not None else '-'
            il=num.find('w:ilvl',NS).get(q('val')) if num is not None and num.find('w:ilvl',NS) is not None else '-'
            print(f'[{i:3d}] P style={st:8s} num=({ni},{il}) {inline(c)[:260]!r}')
        elif tag=='tbl':
            rows=c.findall('w:tr',NS)
            hdr=[inline(r)[:60] for r in rows[:1]]
            print(f'[{i:3d}] TBL rows={len(rows)} {hdr}')
        else:
            print(f'[{i:3d}] {tag}')
for f in sys.argv[1:]: dump(f)
