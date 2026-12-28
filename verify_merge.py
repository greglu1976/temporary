import zipfile, re, sys
from lxml import etree
from collections import Counter
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
NS={'w':W,'r':R,'ct':CT}
q=lambda t,ns=W:f'{{{ns}}}{t}'
fn=sys.argv[1]
z=zipfile.ZipFile(fn)
for n in z.namelist():
    if n.endswith('.xml') or n.endswith('.rels'):
        etree.fromstring(z.read(n))
print('All XML parts well-formed:', len([n for n in z.namelist() if n.endswith('.xml') or n.endswith('.rels')]))
doc=etree.fromstring(z.read('word/document.xml'))
styles=etree.fromstring(z.read('word/styles.xml'))
num=etree.fromstring(z.read('word/numbering.xml'))
rels=etree.fromstring(z.read('word/_rels/document.xml.rels'))
ct=etree.fromstring(z.read('[Content_Types].xml'))
names=z.namelist()

style_ids={s.get(q('styleId')) for s in styles.findall('w:style',NS)}
used_styles={el.get(q('val')) for el in doc.iter() if etree.QName(el).localname in ('pStyle','rStyle','tblStyle')}
print('Styles defined',len(style_ids),'used',len(used_styles),'missing:',sorted(used_styles-style_ids))
# style links
missing_links=[]
for s in styles.findall('w:style',NS):
    for tag in ('basedOn','next','link'):
        el=s.find(f'w:{tag}',NS)
        if el is not None and el.get(q('val')) not in style_ids: missing_links.append((s.get(q('styleId')),tag,el.get(q('val'))))
print('Missing style links:',missing_links[:10], 'count',len(missing_links))

num_ids={n.get(q('numId')) for n in num.findall('w:num',NS)}
used_nums={n.get(q('val')) for n in doc.findall('.//w:numPr/w:numId',NS)}
print('numIds defined',len(num_ids),'used',len(used_nums),'missing:',sorted(used_nums-num_ids))
abs_ids={a.get(q('abstractNumId')) for a in num.findall('w:abstractNum',NS)}
bad_abs=[n.get(q('numId')) for n in num.findall('w:num',NS) if n.find('w:abstractNumId',NS).get(q('val')) not in abs_ids]
print('nums with missing abstract:',bad_abs)

rel_ids={r.get('Id') for r in rels}
used_rids={v for el in doc.iter() for k,v in el.attrib.items() if k.startswith('{'+R+'}') and v.startswith('rId')}
print('rIds defined',len(rel_ids),'used',len(used_rids),'missing:',sorted(used_rids-rel_ids))
media=[r.get('Target') for r in rels if r.get('Target','').startswith('media/')]
print('media rels',len(media),'missing files:',[m for m in media if 'word/'+m not in names])
exts={d.get('Extension') for d in ct.findall('ct:Default',NS)}
print('media extensions',set(m.split('.')[-1] for m in media),'content types',exts)

bm_start=doc.findall('.//w:bookmarkStart',NS); bm_end=doc.findall('.//w:bookmarkEnd',NS)
ids=[b.get(q('id')) for b in bm_start]
dup=[k for k,v in Counter(ids).items() if v>1]
bms={b.get(q('name')):b.get(q('id')) for b in bm_start}
end_ids={b.get(q('id')) for b in bm_end}
print('bookmarks',len(bm_start),'dup ids:',dup,'unclosed:',sorted(set(ids)-end_ids))
refs=set()
for i in doc.findall('.//w:instrText',NS):
    for m in re.finditer(r'REF\s+(\S+)',i.text or ''): refs.add(m.group(1))
print('REF targets',len(refs),'missing:',sorted(refs-set(bms)))

body=doc.find('w:body',NS)
print('body children',len(list(body)),'tables',len(body.findall('.//w:tbl',NS)),'drawings',len(body.findall('.//w:drawing',NS)),
      'objects',len(body.findall('.//w:object',NS)),'pict',len(body.findall('.//w:pict',NS)))
# caption numbers in text
caps=[]
for p in body.findall('.//w:p',NS):
    t=''.join(x.text or '' for x in p.findall('.//w:t',NS))
    m=re.match(r'\s*(Таблица|Рисунок)\s+(В\.\d+)',t)
    if m: caps.append((m.group(1),m.group(2),t[:70]))
print('В-numbered captions:',len(caps))
print('  last 8:',caps[-8:])
# leftover old numbers
leftovers=[]
for p in body.findall('.//w:p',NS):
    t=''.join(x.text or '' for x in p.findall('.//w:t',NS))
    if re.search(r'А\.4\.\d+|А2\.4\.\d+',t,re.I):
        leftovers.append(t[:120])
print('Old А.4.x references left:',len(leftovers), leftovers[:10])
print('updateFields:', etree.fromstring(z.read('word/settings.xml')).find('w:updateFields',NS).get(q('val')))
