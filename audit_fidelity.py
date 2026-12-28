#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Проверка сохранности структуры/форматирования при переносе source -> merged."""
import zipfile
from lxml import etree
from collections import Counter

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS = {'w': W, 'wp': WP, 'a': A}
q = lambda t, ns=W: f'{{{ns}}}{t}'

MAIN = 'Приложение В Шкафы ЛЭП 110-220 кВ.docx'
SRC = 'ШЭТ 321.23-1-ЭКРА.DOCX'
OUT = 'Приложение В_объединённое.docx'

def load(f, part='word/document.xml'):
    return etree.fromstring(zipfile.ZipFile(f).read(part))

def tbl_signature(tbl):
    """Структурная подпись таблицы без текста (ячейки, слияния, ширины, шапка)."""
    sig = []
    for tr in tbl.findall('w:tr', NS):
        trPr = tr.find('w:trPr', NS)
        hdr = trPr is not None and trPr.find('w:tblHeader', NS) is not None
        row = ['H' if hdr else '-']
        for tc in tr.findall('w:tc', NS):
            tcPr = tc.find('w:tcPr', NS)
            gs = tcPr.find('w:gridSpan', NS) if tcPr is not None else None
            vm = tcPr.find('w:vMerge', NS) if tcPr is not None else None
            w = tcPr.find('w:tcW', NS) if tcPr is not None else None
            borders = tcPr.find('w:tcBorders', NS) if tcPr is not None else None
            shd = tcPr.find('w:shd', NS) if tcPr is not None else None
            row.append((
                gs.get(q('val')) if gs is not None else '1',
                vm.get(q('val'), 'cont') if vm is not None else '-',
                w.get(q('w')) if w is not None else '-',
                etree.tostring(borders) if borders is not None else b'',
                shd.get(q('fill')) if shd is not None else '-',
            ))
        sig.append(tuple(row))
    return sig

def img_signature(doc):
    """Размеры и способ позиционирования рисунков."""
    res = []
    for d in doc.findall('.//w:drawing', NS):
        inline = d.find('wp:inline', NS)
        anchor = d.find('wp:anchor', NS)
        kind = 'inline' if inline is not None else ('anchor' if anchor is not None else '?')
        ext = (inline if inline is not None else anchor).find('wp:extent', NS) if (inline is not None or anchor is not None) else None
        cx = ext.get('cx') if ext is not None else '?'
        cy = ext.get('cy') if ext is not None else '?'
        wrap = None
        if anchor is not None:
            for ch in anchor:
                if etree.QName(ch).localname.startswith('wrap'):
                    wrap = etree.QName(ch).localname
        res.append((kind, cx, cy, wrap))
    return res

def style_map(f):
    st = load(f, 'word/styles.xml')
    return {s.get(q('styleId')): s for s in st.findall('w:style', NS)}

s_doc = load(SRC)
m_doc = load(MAIN)
o_doc = load(OUT)
s_styles = style_map(SRC)
o_styles = style_map(OUT)

s_tbls = s_doc.find('w:body', NS).findall('w:tbl', NS)
m_tbls = m_doc.find('w:body', NS).findall('w:tbl', NS)
o_tbls = o_doc.find('w:body', NS).findall('w:tbl', NS)
print(f'Таблицы: main={len(m_tbls)}, source={len(s_tbls)}, merged={len(o_tbls)}')
src_sigs = [tbl_signature(t) for t in s_tbls]
out_tail_sigs = [tbl_signature(t) for t in o_tbls[len(m_tbls):]]
print('Структура всех 27 таблиц source идентична в merged:', src_sigs == out_tail_sigs)
if src_sigs != out_tail_sigs:
    for i, (a, b) in enumerate(zip(src_sigs, out_tail_sigs)):
        if a != b: print('  РАЗЛИЧИЕ в таблице', i+1, 'строк', len(a), len(b))

# main tables untouched
print('Структура таблиц main сохранена:',
      [tbl_signature(t) for t in m_tbls] == [tbl_signature(t) for t in o_tbls[:len(m_tbls)]])

si = img_signature(s_doc)
oi = img_signature(o_doc)
mi = img_signature(m_doc)
print('Рисунки: main=%d, source=%d, merged=%d' % (len(mi), len(si), len(oi)))
print('Размеры/обтекание рисунков source сохранены:', si == oi[len(mi):])
print('  source:', si)
print('  merged tail:', oi[len(mi):])

# Стили source перенесены без изменений (кроме ID)
bad = []
for sid, s in s_styles.items():
    osid = ('SRC_' + sid)[:40]
    o = o_styles.get(osid)
    if o is None:
        bad.append((sid, 'MISSING'))
        continue
    # сравнить содержимое, нормализуя ссылки на styleId
    a = etree.tostring(s)
    b = etree.tostring(o)
    # в перенесённом стиле ID заменён, ссылки на styleId имеют префикс SRC_
    import re
    b_norm = re.sub(rb'SRC_', b'', b)
    b_norm = re.sub(rb'w:styleId="SRC_([^"]+)"', rb'w:styleId="\1"', b_norm)
    if a != b_norm:
        bad.append((sid, 'DIFF'))
print('Стили source перенесены без изменения атрибутов:', len(bad) == 0, 'проблем:', bad[:10])

# Проверка, что ни один исходный стиль main не изменился
main_changed = [sid for sid, s in style_map(MAIN).items()
                if sid not in o_styles or etree.tostring(s) != etree.tostring(o_styles[sid])]
print('Стили main не изменены:', len(main_changed) == 0, 'изменены:', main_changed[:10])
