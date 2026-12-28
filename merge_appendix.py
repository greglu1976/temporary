#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
Объединение Приложения В (main.docx) и описания шкафа ШЭТ 321.23-1 (source.docx)
на уровне OOXML без пересоздания документа.

Что делает скрипт:
  1. Берёт main.docx за основу (сохраняет его стили, колонтитулы, разделы,
     таблицы, рисунки Visio, закладки, поля REF, настройки).
  2. Полностью переносит содержимое source.docx в конец main.docx
     (до финального sectPr) как продолжение Приложения В.
  3. Расширяет пространства имён, чтобы не было коллизий:
       - все стили source -> префикс SRC_  (в main и source одинаковые ID
         означают РАЗНЫЕ стили!)
       - все numId / abstractNumId source -> свежие ID поверх максимальных в main
       - все bookmark ID / имена source -> новые уникальные ID + префикс SRC_
       - все изображения source -> word/media/SRC_* + новые rId
  4. Пересчитывает ручную нумерацию таблиц/рисунков source на продолжение
     автонумерации main (Таблица В.53..В.77, Рисунок В.5..В.6).
  5. Заменяет текстовые перекрёстные ссылки внутри source на «живые» поля
     REF \h с закладками на перенесённых подписях (и корректным кэшем).
  6. Выставляет <w:updateFields w:val="true"/> для обновления полей при открытии.

Использование:
  python merge_appendix.py <main.docx> <source.docx> <output.docx>
"""

import copy
import os
import re
import sys
import zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS = {'w': W, 'r': R, 'ct': CT, 'pr': PR}

def q(tag, ns=W):
    return f'{{{ns}}}{tag}'

def local(el):
    return etree.QName(el).localname

def txt_of(el):
    """Текст абзаца/элемента без кодов полей."""
    return ''.join(t.text or '' for t in el.findall('.//w:t', NS))

# ---------------------------------------------------------------------------
# Вспомогательная функция замены диапазона символов в абзаце на XML-узлы
# ---------------------------------------------------------------------------
def t_nodes(p):
    """Все w:t в абзаце в порядке документа (w:instrText не учитывается)."""
    return p.findall('.//w:t', NS)

def make_run_clone(template_run, text):
    """Создаёт <w:r> с rPr из template_run и единственным <w:t> text."""
    nr = etree.Element(q('r'))
    rpr = template_run.find('w:rPr', NS) if template_run is not None else None
    if rpr is not None:
        nr.append(copy.deepcopy(rpr))
    t = etree.SubElement(nr, q('t'))
    if text.startswith(' ') or text.endswith(' ') or '  ' in text:
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return nr

def offset_to_tnode(tlist, pos):
    """Возвращает (индекс w:t, смещение внутри его текста) для позиции pos."""
    acc = 0
    for i, t in enumerate(tlist):
        ln = len(t.text or '')
        if pos < acc + ln or i == len(tlist) - 1:
            return i, pos - acc
        acc += ln
    return len(tlist) - 1, 0

def parent_run(t):
    return t.getparent()

def replace_span(p, start, end, new_nodes):
    """
    Заменяет в абзаце p диапазон [start, end) (по конкатенации text у всех w:t)
    на список XML-узлов new_nodes, сохраняя форматирование оставшегося текста.
    new_nodes вставляются на уровне <w:p> (подходит для закладок и полей).
    """
    tlist = t_nodes(p)
    full = ''.join(t.text or '' for t in tlist)
    assert 0 <= start <= end <= len(full), (start, end, len(full))
    si, so = offset_to_tnode(tlist, start)
    ei, eo = offset_to_tnode(tlist, end)
    anchor_run = parent_run(tlist[si])

    if si == ei:
        # Весь диапазон внутри одного w:t -> разбиваем run на 3 части
        run = anchor_run
        orig = tlist[si].text or ''
        before, after = orig[:so], orig[eo:]
        pos_in_p = list(p).index(run)
        p.remove(run)
        insert_at = pos_in_p
        if before:
            br = make_run_clone(run, before)
            p.insert(insert_at, br)
            insert_at += 1
        for node in new_nodes:
            p.insert(insert_at, node)
            insert_at += 1
        if after:
            ar = make_run_clone(run, after)
            p.insert(insert_at, ar)
    else:
        # Диапазон захватывает несколько w:t
        first_t = tlist[si]
        first_run = parent_run(first_t)
        first_text = first_t.text or ''
        first_t.text = first_text[:so]
        if first_t.text:
            first_t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        pos = list(p).index(first_run)
        for node in new_nodes:
            pos += 1
            p.insert(pos, node)
        for k in range(si + 1, ei):
            mid = tlist[k]
            mid.text = ''
            if q('space', 'http://www.w3.org/XML/1998/namespace') in mid.attrib:
                del mid.attrib[q('space', 'http://www.w3.org/XML/1998/namespace')]
        last_t = tlist[ei]
        last_text = last_t.text or ''
        last_t.text = last_text[eo:]
        if last_t.text and (last_t.text.startswith(' ') or last_t.text.endswith(' ')):
            last_t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return anchor_run

def make_bookmark_nodes(bm_id, name, template_run, number_text):
    st = etree.Element(q('bookmarkStart'))
    st.set(q('id'), str(bm_id))
    st.set(q('name'), name)
    en = etree.Element(q('bookmarkEnd'))
    en.set(q('id'), str(bm_id))
    return [st, make_run_clone(template_run, number_text), en]

def make_ref_nodes(bm_name, cached, template_run):
    r"""Поле REF \h с кэшированным результатом."""
    def r_with(child_tag, text=None, fld_type=None):
        r = etree.Element(q('r'))
        rpr = template_run.find('w:rPr', NS) if template_run is not None else None
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        el = etree.SubElement(r, q(child_tag))
        if fld_type:
            el.set(q('fldCharType'), fld_type)
        if text is not None:
            if text.startswith(' ') or text.endswith(' '):
                el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            el.text = text
        return r
    return [
        r_with('fldChar', fld_type='begin'),
        r_with('instrText', text=f' REF {bm_name} \\h '),
        r_with('fldChar', fld_type='separate'),
        r_with('t', text=cached),
        r_with('fldChar', fld_type='end'),
    ]

# ---------------------------------------------------------------------------
# Загрузка
# ---------------------------------------------------------------------------
def read_xml(z, path):
    return etree.fromstring(z.read(path))

def serialize(el):
    return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)

def russian_upper(n):
    letters = 'АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ'
    if 1 <= n <= len(letters):
        return letters[n - 1]
    return str(n)

# ---------------------------------------------------------------------------
# Основная логика
# ---------------------------------------------------------------------------
def merge(main_path, source_path, out_path):
    zm = zipfile.ZipFile(main_path, 'r')
    zs = zipfile.ZipFile(source_path, 'r')

    m_doc = read_xml(zm, 'word/document.xml')
    m_styles = read_xml(zm, 'word/styles.xml')
    m_num = read_xml(zm, 'word/numbering.xml')
    m_rels = read_xml(zm, 'word/_rels/document.xml.rels')
    m_ct = read_xml(zm, '[Content_Types].xml')
    m_settings = read_xml(zm, 'word/settings.xml')
    m_body = m_doc.find('w:body', NS)

    s_doc = read_xml(zs, 'word/document.xml')
    s_styles = read_xml(zs, 'word/styles.xml')
    s_num = read_xml(zs, 'word/numbering.xml')
    s_rels = read_xml(zs, 'word/_rels/document.xml.rels')
    s_body = s_doc.find('w:body', NS)
    s_children = [c for c in s_body if local(c) != 'sectPr']

    # ---------- 1. Определяем номер последней таблицы/рисунка в main ----------
    style_by_id = {s.get(q('styleId')): s for s in m_styles.findall('w:style', NS)}
    def eff_numpr(p):
        ppr = p.find('w:pPr', NS)
        sid = ppr.find('w:pStyle', NS).get(q('val')) if (ppr is not None and ppr.find('w:pStyle', NS) is not None) else None
        s = style_by_id.get(sid)
        np = ppr.find('w:numPr', NS) if ppr is not None else None
        if np is None and s is not None:
            np = s.find('w:pPr/w:numPr', NS)
        if np is None:
            return None, None
        ni = np.find('w:numId', NS)
        il = np.find('w:ilvl', NS)
        return (ni.get(q('val')) if ni is not None else None,
                il.get(q('val')) if il is not None else None)

    tbl_numid = fig_numid = None
    for s in m_styles.findall('w:style', NS):
        nm_el = s.find('w:name', NS)
        nm = nm_el.get(q('val')) if nm_el is not None else ''
        np = s.find('w:pPr/w:numPr', NS)
        if np is None:
            continue
        ni = np.find('w:numId', NS)
        il = np.find('w:ilvl', NS)
        if ni is None or il is None:
            continue
        if 'Таблица Название' in nm and 'прил' in nm.lower():
            tbl_numid = (ni.get(q('val')), il.get(q('val')))
        if 'Рисунок Название' in nm and 'прил' in nm.lower():
            fig_numid = (ni.get(q('val')), il.get(q('val')))
    assert tbl_numid and fig_numid, 'Не найдены стили подписей таблиц/рисунков в main'
    main_tables = sum(1 for p in m_body.findall('.//w:p', NS) if eff_numpr(p) == tbl_numid)
    main_figs = sum(1 for p in m_body.findall('.//w:p', NS) if eff_numpr(p) == fig_numid)

    # Буква приложения из уровня 0 той же нумерации
    num_el = m_num.find(f"w:num[@w:numId='{tbl_numid[0]}']", NS)
    abs_id = num_el.find('w:abstractNumId', NS).get(q('val'))
    abs_el = m_num.find(f"w:abstractNum[@w:abstractNumId='{abs_id}']", NS)
    lvl0 = abs_el.find("w:lvl[@w:ilvl='0']", NS)
    start0 = int(lvl0.find('w:start', NS).get(q('val'))) if lvl0.find('w:start', NS) is not None else 1
    fmt0 = lvl0.find('w:numFmt', NS).get(q('val'))
    appendix = russian_upper(start0) if fmt0 == 'russianUpper' else str(start0)
    print(f'В main: таблиц {main_tables}, рисунков {main_figs}, приложение {appendix}')
    print(f'Переносимые номера: таблицы В.{main_tables+1}..В.{main_tables+25}, '
          f'рисунки В.{main_figs+1}..В.{main_figs+2}')

    # ---------- 2. Переименование стилей source (префикс SRC_) ----------
    MAX_ID = 40
    def src_style(sid):
        return ('SRC_' + sid)[:MAX_ID] if sid else sid

    s_style_ids = {s.get(q('styleId')) for s in s_styles.findall('w:style', NS)}
    for s in s_styles.findall('w:style', NS):
        s.set(q('styleId'), src_style(s.get(q('styleId'))))
        for tag in ('basedOn', 'next', 'link'):
            el = s.find(f'w:{tag}', NS)
            if el is not None and el.get(q('val')) in s_style_ids:
                el.set(q('val'), src_style(el.get(q('val'))))
    # Переносим все стили source в main
    for s in s_styles.findall('w:style', NS):
        m_styles.append(copy.deepcopy(s))
    # Переименовываем ссылки на стили в теле source
    for el in s_doc.iter():
        if local(el) in ('pStyle', 'rStyle', 'tblStyle', 'numStyleLink', 'styleLink'):
            v = el.get(q('val'))
            if v in s_style_ids:
                el.set(q('val'), src_style(v))

    # ---------- 3. Переименование нумерации source ----------
    def max_id(root, tag, attr):
        vals = [int(el.get(q(attr))) for el in root.findall(f'w:{tag}', NS)
                if (el.get(q(attr)) or '').isdigit()]
        return max(vals) if vals else 0
    next_abs = max_id(m_num, 'abstractNum', 'abstractNumId') + 1
    next_num = max_id(m_num, 'num', 'numId') + 1
    abs_map, num_map = {}, {}
    for a in s_num.findall('w:abstractNum', NS):
        old = a.get(q('abstractNumId'))
        abs_map[old] = str(next_abs)
        a.set(q('abstractNumId'), str(next_abs))
        next_abs += 1
    for n in s_num.findall('w:num', NS):
        old = n.get(q('numId'))
        num_map[old] = str(next_num)
        n.set(q('numId'), str(next_num))
        aid = n.find('w:abstractNumId', NS)
        if aid is not None and aid.get(q('val')) in abs_map:
            aid.set(q('val'), abs_map[aid.get(q('val'))])
        next_num += 1
    # styleLink / numStyleLink / pStyle внутри abstractNum:
    # уровни нумерации source ссылаются на ID стилей source — их тоже нужно
    # переименовать, иначе они привяжутся к чужим стилям main и «съедет» вёрстка
    for el in s_num.iter():
        if local(el) in ('styleLink', 'numStyleLink', 'pStyle'):
            v = el.get(q('val'))
            if v in s_style_ids:
                el.set(q('val'), src_style(v))
    for a in s_num.findall('w:abstractNum', NS):
        m_num.append(copy.deepcopy(a))
    for n in s_num.findall('w:num', NS):
        m_num.append(copy.deepcopy(n))
    # Обновляем все numId в теле И стилях source
    # ВАЖНО: копии стилей source уже добавлены в m_styles (строка 267) ДО этого
    # переименования, поэтому их тоже нужно обновить — иначе SRC_* стили ссылаются
    # на низкие numId main и « съезжает» нумерация пунктов/подписей.
    for root in (s_doc, s_styles):
        for np in root.findall('.//w:numPr', NS):
            ni = np.find('w:numId', NS)
            if ni is not None and ni.get(q('val')) in num_map:
                ni.set(q('val'), num_map[ni.get(q('val'))])
    # Копии стилей source уже лежат в m_styles с исходными (низкими) numId —
    # переименовываем ТОЛЬКО их, не трогая стили main.
    for s in m_styles.findall('w:style', NS):
        if not (s.get(q('styleId')) or '').startswith('SRC_'):
            continue
        for np in s.findall('.//w:numPr', NS):
            ni = np.find('w:numId', NS)
            if ni is not None and ni.get(q('val')) in num_map:
                ni.set(q('val'), num_map[ni.get(q('val'))])

    # ---------- 4. Переименование закладок source ----------
    max_bm = max([int(b.get(q('id'))) for b in m_doc.findall('.//w:bookmarkStart', NS)] or [-1])
    bm_names_m = {b.get(q('name')) for b in m_doc.findall('.//w:bookmarkStart', NS)}
    bm_map, next_bm = {}, max_bm + 1
    for b in s_doc.findall('.//w:bookmarkStart', NS):
        old_id, old_name = b.get(q('id')), b.get(q('name'))
        new_name = 'SRC_' + old_name
        while new_name in bm_names_m:
            new_name = 'SRC_' + new_name
        bm_map[old_id] = (str(next_bm), new_name)
        bm_names_m.add(new_name)
        b.set(q('id'), str(next_bm))
        b.set(q('name'), new_name)
        next_bm += 1
    for tag in ('bookmarkEnd', 'bookmarkStart', 'moveFromRangeStart', 'moveFromRangeEnd',
                'moveToRangeStart', 'moveToRangeEnd'):
        for el in s_doc.findall(f'.//w:{tag}', NS):
            oid = el.get(q('id'))
            if oid in bm_map:
                el.set(q('id'), bm_map[oid][0])

    # ---------- 5. Ресурсы (изображения, гиперссылки) ----------
    def max_rid(rels):
        return max([int(r.get('Id')[3:]) for r in rels
                    if (r.get('Id') or '').startswith('rId') and r.get('Id')[3:].isdigit()] or [0])
    rid_map = {}
    next_rid = max_rid(m_rels)
    m_media = set(zm.namelist())
    new_media = {}
    # Существующие внешние ссылки main (совпадают по URL со source)
    m_ext = {r.get('Target'): r.get('Id') for r in m_rels
             if r.get('TargetMode') == 'External'}
    for rel in s_rels:
        rtype = rel.get('Type').split('/')[-1]
        old_id, target = rel.get('Id'), rel.get('Target')
        if rtype == 'hyperlink' and rel.get('TargetMode') == 'External':
            rid_map[old_id] = m_ext.get(target)
            if rid_map[old_id] is None:
                next_rid += 1
                rid_map[old_id] = f'rId{next_rid}'
                nr = etree.SubElement(m_rels, q('Relationship', PR))
                nr.set('Id', rid_map[old_id]); nr.set('Type', rel.get('Type'))
                nr.set('Target', target); nr.set('TargetMode', 'External')
            continue
        if rtype == 'image':
            new_name = 'SRC_' + os.path.basename(target)
            zip_path = 'word/media/' + new_name
            if zip_path in m_media:
                new_name = f'SRC_{next_rid}_' + os.path.basename(target)
                zip_path = 'word/media/' + new_name
            new_media[zip_path] = zs.read('word/' + target)
            next_rid += 1
            rid_map[old_id] = f'rId{next_rid}'
            nr = etree.SubElement(m_rels, q('Relationship', PR))
            nr.set('Id', rid_map[old_id]); nr.set('Type', rel.get('Type'))
            nr.set('Target', 'media/' + new_name)
            continue
        # styles/numbering/header/footnotes/... не копируем — остаются от main
    for el in s_doc.iter():
        for k, v in list(el.attrib.items()):
            if k.startswith('{' + R + '}') and v in rid_map and rid_map[v]:
                el.set(k, rid_map[v])
    # Content_Types: добавляем недостающие расширения изображений
    existing_ext = {d.get('Extension').lower() for d in m_ct.findall('ct:Default', NS)}
    mime = {'png': 'image/png', 'jpg': 'image/jpeg', 'jpeg': 'image/jpeg',
            'gif': 'image/gif', 'bmp': 'image/bmp'}
    for zp in new_media:
        ext = os.path.splitext(zp)[1].lstrip('.').lower()
        if ext not in existing_ext and ext in mime:
            d = etree.SubElement(m_ct, q('Default', CT))
            d.set('Extension', ext); d.set('ContentType', mime[ext])
            existing_ext.add(ext)

    # ---------- 6. Пересчёт нумерации подписей + закладки на номера ----------
    cap_re = re.compile(r'(Таблица|Рисунок)\s+А\.4\.(\d+)')
    cap_bm = {}   # ('t'|'f', old_num) -> bookmark name
    new_bm_id = next_bm

    # Только подписи верхнего уровня (не строки сводной таблицы внутри tbl!)
    for p in s_body.findall('w:p', NS):
        full = txt_of(p)
        m = cap_re.search(full)
        if not m:
            continue
        kind = 't' if m.group(1).lower().startswith('таблиц') else 'f'
        old_num = int(m.group(2))
        new_num = (main_tables if kind == 't' else main_figs) + old_num
        new_label = f'{appendix}.{new_num}'
        bm_name = f'SRC_CAP_{"T" if kind == "t" else "F"}_{new_num}'
        cap_bm[(kind, old_num)] = bm_name
        # Диапазон только числа "А.4.<old_num>" (group 0 начинается со слова)
        num_start = full.index('А.4.', m.start())
        num_end = num_start + len(f'А.4.{old_num}')
        tlist = t_nodes(p)
        # Ищем run, на котором начинается число, чтобы взять его rPr
        _, so = offset_to_tnode(tlist, num_start)
        template_run = parent_run(tlist[offset_to_tnode(tlist, num_start)[0]])
        nodes = make_bookmark_nodes(new_bm_id, bm_name, template_run, new_label)
        new_bm_id += 1
        replace_span(p, num_start, num_end, nodes)
    print(f'Найдено подписей: таблиц {sum(1 for k in cap_bm if k[0]=="t")}, '
          f'рисунков {sum(1 for k in cap_bm if k[0]=="f")}')

    # ---------- 7. Заголовки разделов source: А.4 / А.4.1 / А.4.2 -> В.3.* ----------
    # Номер раздела вычисляем из первого заголовка 'А.4 ...' как main_subsections+1
    # В main два подраздела В.1 и В.2 -> source становится В.3
    main_level2 = sum(1 for p in m_body.findall('w:p', NS)
                      if eff_numpr(p) == (tbl_numid[0], '1'))
    new_sec = main_level2 + 1
    sec_re = re.compile(r'^А\.4(\.\d+)?\s')
    for p in s_body.findall('w:p', NS):
        full = txt_of(p)
        m = sec_re.match(full)
        if not m:
            continue
        suffix = m.group(1) or ''
        repl = f'{appendix}.{new_sec}{suffix} '
        tlist = t_nodes(p)
        template_run = parent_run(tlist[0])
        replace_span(p, 0, m.end(), [make_run_clone(template_run, repl)])
        print(f'Заголовок: {full[:20]!r} -> {repl.strip()}...')

    # ---------- 8. Особый случай: поле STYLEREF внутри таблицы source ----------
    styleref_paras = [p for p in s_body.findall('.//w:p', NS)
                      if any('STYLEREF' in (i.text or '') for i in p.findall('.//w:instrText', NS))]
    for p in styleref_paras:
        # Находим.run с fldChar begin одного поля и удаляем его вместе со всеми
        # последующими run до конца абзаца, заменяя на живой REF
        runs = [c for c in p if local(c) == 'r']
        begin_idx = None
        for idx, r in enumerate(runs):
            if any(fc.get(q('fldCharType')) == 'begin' for fc in r.findall('w:fldChar', NS)):
                begin_idx = idx
                break
        if begin_idx is None:
            continue
        # Номер таблицы А.4.17 из хвоста абзаца
        tail = ''.join(txt_of(r) for r in runs[begin_idx:])
        mm = re.search(r'А\.4\.(\d+)', tail)
        target_num = int(mm.group(1)) if mm else 17
        bm = cap_bm.get(('t', target_num))
        template_run = runs[begin_idx]
        last_run = runs[-1]
        for r in runs[begin_idx:]:
            p.remove(r)
        if bm:
            cached = f'{appendix}.{main_tables + target_num}'
            for node in make_ref_nodes(bm, cached, template_run):
                p.append(node)
            p.append(make_run_clone(last_run, ';'))
        print(f'STYLEREF заменён на REF -> {bm} ({appendix}.{main_tables + target_num})')

    # ---------- 9. Перекрёстные ссылки в тексте source -> живые поля REF ----------
    ref_re = re.compile(r'(А2\.4\.|А\.4\.)(\d+)')
    changes = 0
    for p in s_body.findall('.//w:p', NS):
        # Подписи уже переведены на В.XX и не содержат А.4.N,
        # поэтому обрабатываются все абзацы с А.4.N (в т.ч. сводная таблица)
        full = txt_of(p)
        matches = list(ref_re.finditer(full))
        if not matches:
            continue
        # Обрабатываем с конца, чтобы смещения не сдвигались
        for m in reversed(matches):
            prefix = full[max(0, m.start() - 14):m.start()]
            kind = 'f' if re.search(r'Рисун(ок|к)\w*\s*$', prefix, re.I) else 't'
            old_num = int(m.group(2))
            bm = cap_bm.get((kind, old_num))
            if not bm:
                continue
            cached = f'{appendix}.{(main_figs if kind == "f" else main_tables) + old_num}'
            tlist = t_nodes(p)
            si, _ = offset_to_tnode(tlist, m.start())
            template_run = parent_run(tlist[si])
            replace_span(p, m.start(), m.end(), make_ref_nodes(bm, cached, template_run))
            changes += 1
    print(f'Преобразовано текстовых перекрёстных ссылок в REF: {changes}')

    # ---------- 10. Вставка source в main перед финальным sectPr ----------
    sect = m_body.find('w:sectPr', NS)
    insert_pos = list(m_body).index(sect) if sect is not None else len(m_body)
    for i, child in enumerate(s_children):
        m_body.insert(insert_pos + i, copy.deepcopy(child))

    # ---------- 11. Обновление полей при открытии ----------
    uf = m_settings.find('w:updateFields', NS)
    if uf is None:
        uf = etree.SubElement(m_settings, q('updateFields'))
    uf.set(q('val'), 'true')

    # ---------- 12. Сборка нового DOCX ----------
    updated = {
        'word/document.xml': serialize(m_doc),
        'word/styles.xml': serialize(m_styles),
        'word/numbering.xml': serialize(m_num),
        'word/_rels/document.xml.rels': serialize(m_rels),
        '[Content_Types].xml': serialize(m_ct),
        'word/settings.xml': serialize(m_settings),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zm.infolist():
            data = updated.get(item.filename, zm.read(item.filename))
            zout.writestr(item, data)
        for zp, data in new_media.items():
            zout.writestr(zp, data)
    zm.close(); zs.close()
    print('Готово:', out_path)

if __name__ == '__main__':
    if len(sys.argv) != 4:
        print(__doc__)
        sys.exit(1)
    merge(sys.argv[1], sys.argv[2], sys.argv[3])
