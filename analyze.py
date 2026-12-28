import zipfile, re, sys
from lxml import etree
from collections import Counter

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}

def load(z, name):
    return etree.fromstring(z.read(name))

def text_of(el):
    return ''.join(el.itertext())

def analyze(fname):
    z = zipfile.ZipFile(fname)
    doc = load(z, 'word/document.xml')
    body = doc.find('w:body', NS)
    print('\n' + '='*80)
    print('FILE:', fname)
    print('='*80)
    children = list(body)
    print('body children:', len(children), Counter(etree.QName(c).localname for c in children))

    # paragraphs
    paras = body.findall('.//w:p', NS)
    print('total paragraphs (incl in tables):', len(paras))
    top_paras = [c for c in children if etree.QName(c).localname == 'p']
    print('top-level paragraphs:', len(top_paras))

    # styles usage
    pstyles = Counter()
    rstyles = Counter()
    for p in paras:
        ps = p.find('w:pPr/w:pStyle', NS)
        pstyles[ps.get(f'{{{W}}}val') if ps is not None else '(none)'] += 1
    for r in body.findall('.//w:r', NS):
        rs = r.find('w:rPr/w:rStyle', NS)
        if rs is not None: rstyles[rs.get(f'{{{W}}}val')] += 1
    print('paragraph styles:', pstyles.most_common(40))
    print('run styles:', rstyles.most_common(20))

    # fields
    instrs = [ ''.join(t.itertext()) for t in body.findall('.//w:instrText', NS) ]
    fldSimples = [ (el.get(f'{{{W}}}instr'), text_of(el)) for el in body.findall('.//w:fldSimple', NS) ]
    print('\ninstrText fields count:', len(instrs))
    instr_kinds = Counter()
    for s in instrs:
        m = re.match(r'\s*([A-Za-z*]+)', s)
        instr_kinds[m.group(1) if m else '?'] += 1
    print('field kinds:', instr_kinds)
    print('sample instrText (first 60):')
    for s in instrs[:60]:
        print('   |', repr(s.strip()[:180]))
    print('fldSimple count:', len(fldSimples))
    for i, s in fldSimples[:30]:
        print('   simple |', repr(i), repr(s[:100]))

    # bookmarks
    bms = [ (b.get(f'{{{W}}}id'), b.get(f'{{{W}}}name')) for b in body.findall('.//w:bookmarkStart', NS) ]
    print('\nbookmarks count:', len(bms))
    print('sample bookmarks:', bms[:60])

    # hyperlinks / anchors
    print('hyperlinks:', len(body.findall('.//w:hyperlink', NS)))
    print(' drawings:', len(body.findall('.//w:drawing', NS)), 'pict:', len(body.findall('.//w:pict', NS)),
          'object:', len(body.findall('.//w:object', NS)))
    print(' blips:', len(body.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')),
          'imagedata:', len(body.findall('.//{urn:schemas-microsoft-com:vml}imagedata')))

    # tables
    tables = body.findall('.//w:tbl', NS)
    print('\ntables:', len(tables))
    for i, t in enumerate(tables):
        rows = t.findall('w:tr', NS)
        first = text_of(rows[0])[:100].replace('\n',' ') if rows else ''
        # caption preceding/following
        print(f'  tbl {i+1}: rows={len(rows)} first={first!r}')

    # paragraphs with 'Таблица' / 'Рисунок'
    print('\nparagraphs mentioning Таблица/Рисунок/Приложение (top-level, first 120):')
    cnt = 0
    for i, p in enumerate(top_paras):
        tx = text_of(p).strip()
        if re.search(r'(Таблица|Рисунок|Приложение|таблиц|рисунк)', tx, re.I):
            ps = p.find('w:pPr/w:pStyle', NS)
            st = ps.get(f'{{{W}}}val') if ps is not None else '-'
            print(f'  [{i}] style={st} : {tx[:160]!r}')
            cnt += 1
            if cnt >= 120: break

    # sections
    sectPr = body.findall('.//w:sectPr', NS)
    print('\nsectPr count:', len(sectPr))
    # comments / footnotes refs
    print('commentRangeStart:', len(body.findall('.//w:commentRangeStart', NS)),
          'footnoteReference:', len(body.findall('.//w:footnoteReference', NS)),
          'endnoteReference:', len(body.findall('.//w:endnoteReference', NS)))
    # numbering
    numIds = Counter()
    for p in paras:
        n = p.find('w:pPr/w:numPr/w:numId', NS)
        if n is not None: numIds[n.get(f'{{{W}}}val')] += 1
    print('numIds used:', numIds.most_common(30))
    # rels
    rels = load(z, 'word/_rels/document.xml.rels')
    print('\nrels:')
    for r in rels:
        print('  ', r.get('Id'), r.get('Type').split('/')[-1], r.get('Target'), r.get('TargetMode',''))

for f in sys.argv[1:]:
    analyze(f)
