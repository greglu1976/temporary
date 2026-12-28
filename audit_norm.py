#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Нормализованная проверка сохранности таблиц/стилей (без шума xmlns)."""
import zipfile, re
from lxml import etree

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W}; q=lambda t:f'{{{W}}}{t}'
MAIN='Приложение В Шкафы ЛЭП 110-220 кВ.docx'
SRC='ШЭТ 321.23-1-ЭКРА.DOCX'
OUT='Приложение В_объединённое.docx'

def load(f,part='word/document.xml'): return etree.fromstring(zipfile.ZipFile(f).read(part))
def clean(el):
    b=etree.tostring(el)
    b=re.sub(rb' xmlns(?::[a-z0-9]+)?="[^"]*"',b'',b)
    return b

def tbl_sig(tbl):
    out=[]
    for tr in tbl.findall('w:tr',NS):
        trPr=tr.find('w:trPr',NS)
        hdr=trPr is not None and trPr.find('w:tblHeader',NS) is not None
        row=['H' if hdr else '-']
        for tc in tr.findall('w:tc',NS):
            p=tc.find('w:tcPr',NS)
            gs=p.find('w:gridSpan',NS) if p is not None else None
            vm=p.find('w:vMerge',NS) if p is not None else None
            w=p.find('w:tcW',NS) if p is not None else None
            bd=p.find('w:tcBorders',NS) if p is not None else None
            sh=p.find('w:shd',NS) if p is not None else None
            tcPr_clean=clean(p) if p is not None else b''
            row.append((gs.get(q('val')) if gs is not None else '1',
                        vm.get(q('val'),'cont') if vm is not None else '-',
                        w.get(q('w')) if w is not None else '-',
                        clean(bd) if bd is not None else b'',
                        sh.get(q('fill')) if sh is not None else '-',
                        tcPr_clean))
        out.append(tuple(row))
    return out

s=load(SRC); m=load(MAIN); o=load(OUT)
sm=m.find('w:body',NS).findall('w:tbl',NS)
ss=s.find('w:body',NS).findall('w:tbl',NS)
so=o.find('w:body',NS).findall('w:tbl',NS)
print('main tables == merged head:',[tbl_sig(t) for t in sm]==[tbl_sig(t) for t in so[:len(sm)]])
print('source tables == merged tail:',[tbl_sig(t) for t in ss]==[tbl_sig(t) for t in so[len(sm):]])
# Check tblPr (grid widths, borders, layout) too
print('source tblPr == merged tail tblPr:',
      [clean(t.find('w:tblPr',NS))+clean(t.find('w:tblGrid',NS)) for t in ss]==
      [clean(t.find('w:tblPr',NS))+clean(t.find('w:tblGrid',NS)) for t in so[len(sm):]])

# Стили
def styles(f): return {x.get(q('styleId')):x for x in load(f,'word/styles.xml').findall('w:style',NS)}
ss_t=styles(SRC); os_t=styles(OUT); ms_t=styles(MAIN)
bad=[]
for sid,x in ss_t.items():
    y=os_t.get(('SRC_'+sid)[:40])
    if y is None: bad.append((sid,'MISSING')); continue
    a=clean(x); b=clean(y).replace(b'SRC_',b'')
    if a!=b: bad.append((sid,'DIFF',a[:120],b[:120]))
print('source styles identical (mod ID):',len(bad)==0,'problems:',len(bad))
for x in bad[:5]: print('  ',x)
print('main styles unchanged:',all(sid in os_t and clean(x)==clean(os_t[sid]) for sid,x in ms_t.items()))
