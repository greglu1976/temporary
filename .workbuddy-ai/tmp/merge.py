#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Insert cabinet ШЭТ 321.23-1 description (section А.4) from
  ШЭТ 321.23-1-ЭКРА.DOCX
into
  Приложение В Шкафы ЛЭП 110-220 кВ.docx
before the ШЭТ 221.24-1 section, with Word auto-updating numbering
and fully working cross-references (bookmarks + REF \r \h fields).
"""
import zipfile, re, copy, os, shutil
from lxml import etree

BASE = '/home/freeek/www/temporary'
TARGET = os.path.join(BASE, 'Приложение В Шкафы ЛЭП 110-220 кВ.docx')
SOURCE = os.path.join(BASE, 'ШЭТ 321.23-1-ЭКРА.DOCX')
OUT = os.path.join(BASE, 'Приложение В Шкафы ЛЭП 110-220 кВ.docx')

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml'
W = '{%s}' % W_NS
R = '{%s}' % R_NS
W14 = '{%s}' % W14_NS
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

def w(tag): return W + tag

def ptext(p):
    return ''.join(t.text or '' for t in p.iter(w('t')))

def get_style_id(p):
    pPr = p.find(w('pPr'))
    if pPr is None: return None
    ps = pPr.find(w('pStyle'))
    return ps.get(w('val')) if ps is not None else None

def set_style_id(p, sid):
    pPr = p.find(w('pPr'))
    if pPr is None:
        pPr = etree.Element(w('pPr'))
        p.insert(0, pPr)
    ps = pPr.find(w('pStyle'))
    if ps is None:
        ps = etree.Element(w('pStyle'))
        pPr.insert(0, ps)
    ps.set(w('val'), sid)

def remove_numPr(p):
    pPr = p.find(w('pPr'))
    if pPr is None: return
    np = pPr.find(w('numPr'))
    if np is not None: pPr.remove(np)

def set_numPr(p, numId, ilvl):
    pPr = p.find(w('pPr'))
    if pPr is None:
        pPr = etree.Element(w('pPr')); p.insert(0, pPr)
    np = pPr.find(w('numPr'))
    if np is None:
        np = etree.Element(w('numPr')); pPr.insert(0, np)
    for child in list(np): np.remove(child)
    e = etree.SubElement(np, w('ilvl')); e.set(w('val'), str(ilvl))
    e = etree.SubElement(np, w('numId')); e.set(w('val'), str(numId))

def make_run(text=None, vanish=False, instr=False):
    r = etree.Element(w('r'))
    rPr = etree.SubElement(r, w('rPr'))
    if vanish: etree.SubElement(rPr, w('vanish'))
    if instr:
        it = etree.SubElement(r, w('instrText')); it.set(XML_SPACE, 'preserve')
        it.text = text
    else:
        t = etree.SubElement(r, w('t'))
        if text and (text.startswith(' ') or text.endswith(' ')):
            t.set(XML_SPACE, 'preserve')
        t.text = text or ''
    return r

def make_fldchar(ftype):
    r = etree.Element(w('r'))
    fc = etree.SubElement(r, w('fldChar')); fc.set(w('fldCharType'), ftype)
    return r

def make_ref_runs(bm, label, number, mode='cell'):
    """Return list of w:r forming a working REF field with correct cached display."""
    runs = [make_fldchar('begin'),
            make_run(' REF %s \\r \\h ' % bm, instr=True),
            make_run(' \\* MERGEFORMAT ', instr=True),
            make_fldchar('separate')]
    if mode == 'sentence':
        # surrounding text already says "в таблице " -> show only " В.N"
        runs += [make_run(label, vanish=True),
                 make_run(' ' + number),
                 make_run(' –', vanish=True)]
    else:
        runs += [make_run('%s %s' % (label, number)),
                 make_run(' –', vanish=True)]
    runs.append(make_fldchar('end'))
    return runs

def clear_paragraph_runs(p):
    """Remove all child runs/fields/hyperlinks of p but keep pPr."""
    for child in list(p):
        if child.tag != w('pPr'):
            p.remove(child)

def append_runs(p, runs):
    for r in runs: p.append(r)

def strip_prefix_from_runs(p, regex):
    """Remove leading regex match from the paragraph text while preserving run structure."""
    txt = ptext(p)
    m = re.match(regex, txt)
    if not m: return False
    n = m.end()
    for t in p.iter(w('t')):
        if n <= 0: break
        s = t.text or ''
        take = min(n, len(s))
        t.text = s[take:]
        if t.text.startswith(' ') or t.text.endswith(' '):
            t.set(XML_SPACE, 'preserve')
        n -= take
    return True

def strip_bookmarks(root):
    for tag in ('bookmarkStart', 'bookmarkEnd'):
        for el in root.findall('.//' + w(tag)):
            el.getparent().remove(el)

def strip_w14_ids(el):
    for node in el.iter():
        for attr in (W14 + 'paraId', W14 + 'textId'):
            if attr in node.attrib:
                del node.attrib[attr]

def add_bookmark(p, bm_id, name):
    """Wrap the caption paragraph's text with a bookmark."""
    pPr = p.find(w('pPr'))
    idx = list(p).index(pPr) + 1 if pPr is not None else 0
    bs = etree.Element(w('bookmarkStart')); bs.set(w('id'), str(bm_id)); bs.set(w('name'), name)
    be = etree.Element(w('bookmarkEnd')); be.set(w('id'), str(bm_id))
    p.insert(idx, bs)
    p.append(be)

# ------------------------------------------------------------------
# Read both packages
# ------------------------------------------------------------------
with zipfile.ZipFile(TARGET) as z:
    tfiles = {n: z.read(n) for n in z.namelist()}
with zipfile.ZipFile(SOURCE) as z:
    sfiles = {n: z.read(n) for n in z.namelist()}

troot = etree.fromstring(tfiles['word/document.xml'])
sroot = etree.fromstring(sfiles['word/document.xml'])
tbody = troot.find(w('body'))
sbody = sroot.find(w('body'))

tstyles = etree.fromstring(tfiles['word/styles.xml'])
sstyles = etree.fromstring(sfiles['word/styles.xml'])
tnames = {s.get(w('styleId')): (s.find(w('name')).get(w('val')) if s.find(w('name')) is not None else '')
          for s in tstyles.findall(w('style'))}
snames = {s.get(w('styleId')): (s.find(w('name')).get(w('val')) if s.find(w('name')) is not None else '')
          for s in sstyles.findall(w('style'))}
name_to_tid = {}
for sid, nm in tnames.items():
    name_to_tid.setdefault(nm, sid)

# Style mappings by name -> target id
_style_map_cache = {}
def map_style(sid, fallback=None):
    if sid is None: return None
    if sid in _style_map_cache: return _style_map_cache[sid]
    nm = snames.get(sid)
    tid = name_to_tid.get(nm) if nm else None
    if tid is None: tid = fallback
    _style_map_cache[sid] = tid
    return tid

# ------------------------------------------------------------------
# Relationship / media mapping
# ------------------------------------------------------------------
trels = etree.fromstring(tfiles['word/_rels/document.xml.rels'])
srels = etree.fromstring(sfiles['word/_rels/document.xml.rels'])
t_rids = set(r.get('Id') for r in trels)
next_rid = max(int(x[3:]) for x in t_rids) + 1
relmap = {r.get('Id'): (r.get('Type').split('/')[-1], r.get('Target'), r.get('TargetMode'))
          for r in srels}

# image rels from source used in body (rId9..13)
image_rel_map = {}
new_media = {}
for rid, (rtype, target, tmode) in relmap.items():
    if rtype == 'image':
        new_rid = 'rId%d' % next_rid; next_rid += 1
        image_rel_map[rid] = new_rid
        src_path = 'word/' + target
        ext = os.path.splitext(target)[1]
        new_name = 'shet321_image%d%s' % (int(rid[3:]) - 8, ext)
        new_path = 'word/media/' + new_name
        new_media[new_path] = sfiles[src_path]
        ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        rel = etree.SubElement(trels, '{%s}Relationship' % ns)
        rel.set('Id', new_rid)
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
        rel.set('Target', 'media/' + new_name)
        print('image %s -> %s (%s)' % (rid, new_rid, new_name))

# source rId8 hyperlink -> target already has rId8 with same kodeks link; keep as is
assert relmap['rId8'][1] == 'kodeks://link/d?nd=1200177281'

# ------------------------------------------------------------------
# Prepare the inserted content (source body[1..96])
# ------------------------------------------------------------------
inserted = []
for idx in range(1, 97):
    el = copy.deepcopy(sbody[idx])
    strip_bookmarks(el)
    strip_w14_ids(el)
    inserted.append((idx, el))

# Renumber bookmarks: start after target's max bm id
t_bm_ids = [int(b.get(w('id'))) for b in tbody.findall('.//' + w('bookmarkStart'))]
next_bm = max(t_bm_ids) + 1

# Caption mapping source A.4.N -> new bookmark name; and new В.Number determined later
cap_bm = {}      # ('T'|'F', N) -> bookmark name
cap_by_bm = {}   # bookmark name -> ('T'|'F', N)
for kind, prefix in (('T', '_Shet321_T'), ('F', '_Shet321_F')):
    pass
t_nums = list(range(1, 26))  # A.4.1..A.4.25
f_nums = [1, 2]
for n in t_nums:
    bm = '_Shet321_T%02d' % n
    cap_bm[('T', n)] = bm
    cap_by_bm[bm] = ('T', n)
for n in f_nums:
    bm = '_Shet321_F%02d' % n
    cap_bm[('F', n)] = bm
    cap_by_bm[bm] = ('F', n)

# First pass: transform headings, captions, styles, images, bookmark captions
cap_para_bm = {}  # element -> bookmark name
for idx, el in inserted:
    # style + numPr mapping
    if el.tag == w('p'):
        sid = get_style_id(el)
        txt = ptext(el)
        mcap = re.match(r'^\s*(Таблица|Рисунок)\s+А\.4\.(\d+)', txt)
        if mcap:
            kind = 'T' if mcap.group(1) == 'Таблица' else 'F'
            num = int(mcap.group(2))
            bm = cap_bm[(kind, num)]
            set_style_id(el, 'a8' if kind == 'T' else 'a9')
            remove_numPr(el)
            strip_prefix_from_runs(el, r'^\s*(?:Таблица|Рисунок)\s+А\.4\.\d+\s*[-–]\s*')
            add_bookmark(el, next_bm, bm); next_bm += 1
            cap_para_bm[el] = bm
            continue
        if idx == 1:
            # Main cabinet heading А.4 -> style 2, numId=10 ilvl=1
            set_style_id(el, '2'); set_numPr(el, 10, 1)
            strip_prefix_from_runs(el, r'^\s*А\.4\s+')
            continue
        if idx in (2, 3):
            # Subsections А.4.1, А.4.2 -> style 3, numId=10 ilvl=2
            set_style_id(el, '3'); set_numPr(el, 10, 2)
            strip_prefix_from_runs(el, r'^\s*А\.4\.\d+\s+')
            continue
        new_sid = map_style(sid)
        if sid is not None and new_sid is not None:
            set_style_id(el, new_sid)
        if sid is not None and new_sid is None:
            print('WARN unmapped paragraph style', sid, snames.get(sid))
        remove_numPr(el)  # source captions/headings used numId=0; avoid disabling inherited numbering
    elif el.tag == w('tbl'):
        for ts in el.findall('.//' + w('tblStyle')):
            sid = ts.get(w('val'))
            new_sid = map_style(sid)
            if sid is not None and new_sid is None:
                print('WARN unmapped table style', sid, snames.get(sid))
            if new_sid: ts.set(w('val'), new_sid)

    # Remap image relationship ids inside this element
    for node in el.iter():
        for attr in (R + 'embed', R + 'id', R + 'link'):
            if attr in node.attrib:
                val = node.attrib[attr]
                if val in image_rel_map:
                    node.attrib[attr] = image_rel_map[val]

# ------------------------------------------------------------------
# Second pass: convert in-text plain references into working REF fields
# ------------------------------------------------------------------
def a4_to_label(kind, n):
    """Return ('Таблица'|'Рисунок', 'В.X') cached label for source A.4.n."""
    # Source TABLE A.4.1 = Описание ШЭТ 321.23-1 -> first inserted table -> В.28
    # Source TABLE A.4.n (n>=1) -> В.(27+n)
    # Source FIGURE A.4.1 -> В.3, A.4.2 -> В.4
    if kind == 'T':
        return 'Таблица', 'В.%d' % (27 + n)
    else:
        return 'Рисунок', 'В.%d' % (2 + n)

def ref_runs_for_nums(nums, kind, mode):
    """Build REF fields for a list of A.4 numbers, comma-separated."""
    runs = []
    for j, n in enumerate(nums):
        label, numlabel = a4_to_label(kind, n)
        if j > 0:
            runs.append(make_run(', '))
        runs += make_ref_runs(cap_bm[(kind, n)], label, numlabel, mode=mode)
    return runs

ref_conversions = 0
for idx, el in inserted:
    if el.tag == w('p') and idx == 3:
        # P00003 (А.4.2): "... приведены в таблице А2.4.1." -> sentence-mode REF to T01
        txt = ptext(el)
        if 'А2.4.1' in txt:
            newtxt, rest = txt.split('А2.4.1', 1)
            clear_paragraph_runs(el)
            runs = [make_run(newtxt.rstrip())]
            label, numlabel = a4_to_label('T', 1)
            runs += make_ref_runs(cap_bm[('T', 1)], label, numlabel, mode='sentence')
            runs.append(make_run(rest))
            append_runs(el, runs)
            ref_conversions += 1
    elif el.tag == w('tbl'):
        for tr in el.findall('.//' + w('tr')):
            for tc in tr.findall(w('tc')):
                for p in tc.findall(w('p')):
                    txt = ptext(p)
                    if not re.search(r'А\.4\.\d+', txt):
                        continue
                    # Special case: broken STYLEREF field in table A.4.23
                    has_styleref = any((t.text or '').strip().startswith('STYLEREF')
                                       for t in p.iter(w('instrText')))
                    if has_styleref:
                        clear_paragraph_runs(p)
                        runs = [make_run('- Аналоговые сигналы в соответствии с таблицей ')]
                        label, numlabel = a4_to_label('T', 17)
                        runs += make_ref_runs(cap_bm[('T', 17)], label, numlabel, mode='sentence')
                        runs.append(make_run(';'))
                        append_runs(p, runs)
                        ref_conversions += 1
                        continue

                    # Case A: description table row cells that are pure reference lists
                    #   e.g. "Рисунок А.4.1", "Таблица А.4.2", "Таблицы А.4.4, А.4.5"
                    mlist = re.match(r'^\s*(Таблица|Таблицы|Рисунок|Рисунки)\s+((?:А\.4\.\d+\s*,\s*)*А\.4\.\d+)\s*$', txt)
                    if mlist:
                        kind = 'T' if mlist.group(1) in ('Таблица', 'Таблицы') else 'F'
                        nums = [int(x) for x in re.findall(r'А\.4\.(\d+)', mlist.group(2))]
                        clear_paragraph_runs(p)
                        append_runs(p, ref_runs_for_nums(nums, kind, 'cell'))
                        ref_conversions += 1
                        continue

                    # Case B: prose cells with inline references, e.g.
                    #   "В соответствии с таблицей А.4.16"
                    #   "Аналоговые сигналы ... таблицей А.4.16; Дискретные ... таблицами А.4.4 и А.4.14."
                    #   "Параметры в соответствии с таблицей 3.1.3" (external - left as plain text)
                    # Replace only each "А.4.N" token with a sentence-mode REF field.
                    runs = []
                    pos = 0
                    for m in re.finditer(r'А\.4\.(\d+)', txt):
                        if m.start() > pos:
                            runs.append(make_run(txt[pos:m.start()].rstrip()))
                        n = int(m.group(1))
                        label, numlabel = a4_to_label('T', n)
                        runs += make_ref_runs(cap_bm[('T', n)], label, numlabel, mode='sentence')
                        pos = m.end()
                    if pos < len(txt):
                        runs.append(make_run(txt[pos:]))
                    clear_paragraph_runs(p)
                    append_runs(p, runs)
                    ref_conversions += 1

print('ref conversions:', ref_conversions)

# ------------------------------------------------------------------
# Insert the new content before target body[89] (ШЭТ 221.24-1 heading)
# ------------------------------------------------------------------
insert_before = 89
assert '221.24-1' in ptext(tbody[insert_before]), ptext(tbody[insert_before])[:80]
for _, el in inserted:
    tbody.insert(insert_before, el)
    insert_before += 1

# ------------------------------------------------------------------
# Recompute cached REF results across the WHOLE document based on
# sequential caption numbering (a8 / a9 paragraphs), then set updateFields
# ------------------------------------------------------------------
tnum = 0; fnum = 0
bm_to_newnum = {}
for el in tbody:
    if el.tag != w('p'): continue
    sid = get_style_id(el)
    # skip continuation captions with numId=0
    pPr = el.find(w('pPr'))
    np = pPr.find(w('numPr')) if pPr is not None else None
    nid = np.find(w('numId')).get(w('val')) if (np is not None and np.find(w('numId')) is not None) else None
    if nid == '0': continue
    if sid == 'a8':
        tnum += 1
        for b in el.findall('.//' + w('bookmarkStart')):
            bm_to_newnum[b.get(w('name'))] = ('Таблица', 'В.%d' % tnum)
    elif sid == 'a9':
        fnum += 1
        for b in el.findall('.//' + w('bookmarkStart')):
            bm_to_newnum[b.get(w('name'))] = ('Рисунок', 'В.%d' % fnum)
print('final tables:', tnum, 'final figures:', fnum)

# For every field whose instruction is "REF <bm> \r \h", update cached "В.N" token
def update_field_cached(p):
    # iterate runs, find fldChar begin -> separate -> end groups
    children = list(p)
    i = 0
    groups = []
    while i < len(children):
        c = children[i]
        fc = c.find(w('fldChar'))
        if fc is not None and fc.get(w('fldCharType')) == 'begin':
            j = i + 1; instr = ''; sep = None; end = None
            while j < len(children):
                it = children[j].find(w('instrText'))
                if it is not None: instr += it.text or ''
                f = children[j].find(w('fldChar'))
                if f is not None and f.get(w('fldCharType')) == 'separate': sep = j
                if f is not None and f.get(w('fldCharType')) == 'end': end = j; break
                j += 1
            if sep is not None and end is not None:
                groups.append((instr, sep + 1, end))
            i = end + 1
        else:
            i += 1
    for instr, s, e in groups:
        mb = re.search(r'REF\s+(\S+)', instr)
        if not mb: continue
        bm = mb.group(1)
        if bm not in bm_to_newnum:
            print('WARN REF target not found:', bm)
            continue
        label, numlabel = bm_to_newnum[bm]
        # replace "В.N" in cached text runs [s, e)
        for k in range(s, e):
            for t in children[k].iter(w('t')):
                if t.text and re.search(r'В\.\d+', t.text):
                    t.text = re.sub(r'В\.\d+', numlabel, t.text)
                    if t.text.startswith(' ') or t.text.endswith(' '):
                        t.set(XML_SPACE, 'preserve')

for p in tbody.iter(w('p')):
    update_field_cached(p)

# Verify no broken REF
broken = set()
for p in tbody.iter(w('p')):
    for it in p.iter(w('instrText')):
        mb = re.search(r'REF\s+(\S+)', it.text or '')
        if mb and mb.group(1) not in bm_to_newnum:
            broken.add(mb.group(1))
print('broken REF targets:', broken)

# updateFields in settings.xml
tsettings = etree.fromstring(tfiles['word/settings.xml'])
uf = tsettings.find(w('updateFields'))
if uf is None:
    uf = etree.Element(w('updateFields'))
    # CT_Settings order: updateFields comes right before hdrShapeDefaults/footnotePr
    anchor = None
    for tag in ('hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat'):
        anchor = tsettings.find(w(tag))
        if anchor is not None: break
    if anchor is not None:
        tsettings.insert(list(tsettings).index(anchor), uf)
    else:
        tsettings.append(uf)
uf.set(w('val'), 'true')

# ------------------------------------------------------------------
# Import source's custom "TableGrid" table style (used by 5 inserted tables)
# ------------------------------------------------------------------
t_style_ids = {s.get(w('styleId')) for s in tstyles.findall(w('style'))}
src_tg = sstyles.find(".//" + w("style") + "[@" + w("styleId") + "='TableGrid']")
if src_tg is not None and 'TableGrid' not in t_style_ids:
    tstyles.append(copy.deepcopy(src_tg))
    print('imported TableGrid style')

# ------------------------------------------------------------------
# Content types for png / jpg
# ------------------------------------------------------------------
ct = etree.fromstring(tfiles['[Content_Types].xml'])
existing_ext = {d.get('Extension') for d in ct.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Default')}
for ext, mime in (('png', 'image/png'), ('jpg', 'image/jpeg')):
    if ext not in existing_ext:
        d = etree.SubElement(ct, '{http://schemas.openxmlformats.org/package/2006/content-types}Default')
        d.set('Extension', ext); d.set('ContentType', mime)

# ------------------------------------------------------------------
# Write output package
# ------------------------------------------------------------------
tfiles['word/document.xml'] = etree.tostring(troot, xml_declaration=True, encoding='UTF-8', standalone=True)
tfiles['word/styles.xml'] = etree.tostring(tstyles, xml_declaration=True, encoding='UTF-8', standalone=True)
tfiles['word/settings.xml'] = etree.tostring(tsettings, xml_declaration=True, encoding='UTF-8', standalone=True)
tfiles['word/_rels/document.xml.rels'] = etree.tostring(trels, xml_declaration=True, encoding='UTF-8', standalone=True)
tfiles['[Content_Types].xml'] = etree.tostring(ct, xml_declaration=True, encoding='UTF-8', standalone=True)
tfiles.update(new_media)

tmp_out = OUT + '.tmp'
with zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED) as z:
    for name, data in tfiles.items():
        z.writestr(name, data)
shutil.move(tmp_out, OUT)
print('WROTE', OUT)
