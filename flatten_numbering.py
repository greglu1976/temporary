#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
Делает автонумерацию Приложения В переносимой между Word / LibreOffice / WPS.

Проблема:
  В основном документе подписи «Таблица В.N –» / «Рисунок В.N –» и пункты «В.1»,
  «В.1.1» генерируются многоуровневым списком abstractNumId=11 (numId=10 и 22),
  а ссылки на подписи — полями REF _Ref... \r \h (\r берёт автономер абзаца).
  В Word это работает, но в LibreOffice / WPS \r даёт «B.2.1» или
  «Error: Reference source not found», из-за чего «съезжают» пункты и номера рисунков.

Решение (без пересоздания документа, на уровне OOXML):
  1. Вычисляем для каждого автонумерованного абзаца его номер по правилам
     abstractNumId=11 (общий счётчик для numId=10 и numId=22).
  2. Вставляем этот номер ЛИТЕРАЛЬНЫМ текстом в начало абзаца и отключаем
     автонумерацию на абзаце (numId=0).
  3. Оборачиваем вставленный литеральный номер НОВОЙ закладкой FLAT_LBL_N
     и направляем на неё все поля REF, которые раньше ссылались на закладки
     этого абзаца с ключом \r. Кэш поля = литеральный номер.
     Поле остаётся «живым» REF \h, но теперь оно берёт текст закладки,
     а не автономер абзаца, и работает одинаково во всех просмотрщиках.
  4. Убираем updateFields, чтобы не пересчитывать поля не-Word движком.

Использование:
  python flatten_numbering.py <merged.docx> <out.docx>
"""

import copy
import re
import sys
import zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}
q = lambda t: f'{{{W}}}{t}'
local = lambda el: etree.QName(el).localname

RU = 'АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ'


def russian_upper(n):
    return RU[n - 1] if 1 <= n <= len(RU) else str(n)


def txt_of(el):
    return ''.join(t.text or '' for t in el.findall('.//w:t', NS))


def make_run(template_run, text):
    r = etree.Element(q('r'))
    rpr = template_run.find('w:rPr', NS) if template_run is not None else None
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = etree.SubElement(r, q('t'))
    if text.startswith(' ') or text.endswith(' '):
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return r


def make_bookmark(bm_id, name, label_run):
    st = etree.Element(q('bookmarkStart'))
    st.set(q('id'), str(bm_id))
    st.set(q('name'), name)
    en = etree.Element(q('bookmarkEnd'))
    en.set(q('id'), str(bm_id))
    return st, label_run, en


def flatten(src, dst):
    z = zipfile.ZipFile(src)
    doc = etree.fromstring(z.read('word/document.xml'))
    st = etree.fromstring(z.read('word/styles.xml'))
    num = etree.fromstring(z.read('word/numbering.xml'))
    styles = {s.get(q('styleId')): s for s in st.findall('w:style', NS)}
    body = doc.find('w:body', NS)

    # --- Находим abstractNumId и все numId нумерации Приложения В ---
    # Определяем по стилю подписи таблиц main («ДОК ПРИЛ Таблица Название»):
    # его numPr/w:numId ведёт в нужную нумерацию (в main это numId=22 -> abs 11),
    # а уровень 0 этой нумерации даёт букву «Приложение В».
    target_numid = None
    for s in st.findall('w:style', NS):
        nm = s.find('w:name', NS)
        if nm is not None and 'Таблица Название' in (nm.get(q('val')) or '') \
                and 'прил' in (nm.get(q('val')) or '').lower():
            ni = s.find('w:pPr/w:numPr/w:numId', NS)
            if ni is not None:
                target_numid = ni.get(q('val'))
                break
    assert target_numid is not None, 'Не найден стиль подписи таблиц Приложения'
    num_target = num.find(f"w:num[@w:numId='{target_numid}']", NS)
    target_abs = num_target.find('w:abstractNumId', NS).get(q('val'))
    target_numids = {n.get(q('numId')) for n in num.findall('w:num', NS)
                     if n.find('w:abstractNumId', NS) is not None
                     and n.find('w:abstractNumId', NS).get(q('val')) == target_abs}
    print('Нумерация Приложения: abstractNumId=', target_abs,
          'numId=', sorted(target_numids, key=int))

    absn = num.find(f"w:abstractNum[@w:abstractNumId='{target_abs}']", NS)
    lvlconf = {}
    for lvl in absn.findall('w:lvl', NS):
        il = int(lvl.get(q('ilvl')))
        lt = lvl.find('w:lvlText', NS)
        st_el = lvl.find('w:start', NS)
        nf = lvl.find('w:numFmt', NS)
        rs = lvl.find('w:lvlRestart', NS)
        lvlconf[il] = {
            'text': lt.get(q('val')) if lt is not None else '',
            'start': int(st_el.get(q('val'))) if st_el is not None else 1,
            'fmt': nf.get(q('val')) if nf is not None else 'decimal',
            'restart': int(rs.get(q('val'))) if rs is not None else None,
        }
    overrides = {}
    for n in num.findall('w:num', NS):
        if n.get(q('numId')) not in target_numids:
            continue
        for ov in n.findall('w:lvlOverride', NS):
            so = ov.find('w:startOverride', NS)
            if so is not None:
                overrides[int(ov.get(q('ilvl')))] = int(so.get(q('val')))

    def eff_numpr(p):
        pPr = p.find('w:pPr', NS)
        sid = (pPr.find('w:pStyle', NS).get(q('val'))
               if (pPr is not None and pPr.find('w:pStyle', NS) is not None) else None)
        s = styles.get(sid)
        np = pPr.find('w:numPr', NS) if pPr is not None else None
        if np is None and s is not None:
            np = s.find('w:pPr/w:numPr', NS)
        if np is None:
            return sid, None, None
        ni = np.find('w:numId', NS)
        il = np.find('w:ilvl', NS)
        return sid, (ni.get(q('val')) if ni is not None else None), \
               (il.get(q('val')) if il is not None else '0')

    # --- Счётчики уровней (общие для всех numId этой нумерации) ---
    counter = {}
    # old_bookmark -> (new_bookmark_name, cached_label)
    bm_map = {}
    label_events = []
    max_bm_id = max([int(b.get(q('id'))) for b in doc.findall('.//w:bookmarkStart', NS)] or [-1])
    bm_names = {b.get(q('name')) for b in doc.findall('.//w:bookmarkStart', NS)}
    next_bm_id = max_bm_id + 1
    flat_idx = 0

    def fmt_val(il, val):
        f = lvlconf[il]['fmt']
        if f == 'russianUpper':
            return russian_upper(val)
        if f == 'russianLower':
            return russian_upper(val).lower()
        if f == 'none':
            return ''
        return str(val)

    def expand(lvl_text, vals):
        out = []
        i = 0
        while i < len(lvl_text):
            if lvl_text[i] == '%' and i + 1 < len(lvl_text) and lvl_text[i + 1].isdigit():
                k = int(lvl_text[i + 1]) - 1
                if 0 <= k < 9:
                    out.append(fmt_val(k, vals.get(k, lvlconf[k]['start'])))
                i += 2
            else:
                out.append(lvl_text[i])
                i += 1
        return ''.join(out)

    def on_level_used(L):
        # Уровень k сбрасывается при инкременте уровня (r1-1), где
        # r1 = lvlRestart (1-based); по умолчанию r1 = k. r1=0 — никогда.
        for k in list(counter):
            if k <= L:
                continue
            r1 = lvlconf[k]['restart'] if lvlconf[k]['restart'] is not None else k
            if r1 != 0 and r1 == L + 1:
                del counter[k]

    for c in body:
        if local(c) != 'p':
            continue
        sid, ni, il_s = eff_numpr(c)
        if ni not in target_numids:
            continue
        il = int(il_s)
        if il not in lvlconf:
            continue
        conf = lvlconf[il]
        on_level_used(il)
        if il not in counter:
            counter[il] = overrides.get(il, conf['start'])
        else:
            counter[il] += 1
        label = expand(conf['text'], dict(counter))
        label_events.append((sid, il, label, txt_of(c)[:50]))

        # Литеральный номер в начало абзаца (после pPr)
        first_run = c.find('w:r', NS)
        label_run = make_run(first_run, label)
        pPr = c.find('w:pPr', NS)
        ins_pos = list(c).index(pPr) + 1 if pPr is not None else 0

        # Новая закладка вокруг литерального номера
        bm_name = f'FLAT_LBL_{flat_idx}'
        while bm_name in bm_names:
            flat_idx += 1
            bm_name = f'FLAT_LBL_{flat_idx}'
        bm_names.add(bm_name)
        st, label_run, en = make_bookmark(next_bm_id, bm_name, label_run)
        next_bm_id += 1
        flat_idx += 1

        for node in (st, label_run, en):
            c.insert(ins_pos, node)
            ins_pos += 1

        # Отключаем автонумерацию на абзаце (numId=0), оставляя ilvl/стиль
        if pPr is None:
            pPr = etree.Element(q('pPr'))
            c.insert(0, pPr)
        np = pPr.find('w:numPr', NS)
        if np is None:
            np = etree.Element(q('numPr'))
            pPr.insert(0, np)
        ni_el = np.find('w:numId', NS)
        if ni_el is None:
            ni_el = etree.SubElement(np, q('numId'))
        ni_el.set(q('val'), '0')

        # Старые закладки-цели REF \r на этом абзаце -> новая закладка + кэш
        cached = label.strip()
        for b in c.findall('.//w:bookmarkStart', NS):
            old = b.get(q('name'))
            if old and old != bm_name:
                bm_map[old] = (bm_name, cached)

    print('Обработано автонумерованных абзацев:', len(label_events))
    for sid, il, label, t in label_events[:10]:
        print(f'   lvl{il} {label!r} + {t!r}')
    print('   ...')
    for sid, il, label, t in label_events[-6:]:
        print(f'   lvl{il} {label!r} + {t!r}')

    # --- Переписываем поля REF _Ref... \r -> REF FLAT_LBL_N \h ---
    changed = 0

    def rewrite_paragraph_fields(p):
        nonlocal changed
        runs = [ch for ch in p if local(ch) == 'r']
        # Разбиваем на поля по fldChar begin/separate/end
        field = None
        for r in runs:
            fc = r.find('w:fldChar', NS)
            its = r.findall('w:instrText', NS)
            if fc is not None:
                ft = fc.get(q('fldCharType'))
                if ft == 'begin':
                    field = {'instr_runs': [], 'instr': '', 'sep': False,
                             'target': None, 'cache_written': False}
                elif ft == 'separate':
                    if field is not None:
                        m = re.search(r'REF\s+(_Ref\d+)', field['instr'])
                        if m and m.group(1) in bm_map and '\\r' in field['instr']:
                            field['target'] = bm_map[m.group(1)]
                            new_name, cached = field['target']
                            # Заменяем инструкцию в первом instrText, остальные очищаем
                            first = True
                            for ir in field['instr_runs']:
                                if first:
                                    suffix = r' \* MERGEFORMAT' if 'MERGEFORMAT' in field['instr'] else ''
                                    ir.text = f' REF {new_name} \\h{suffix} '
                                    first = False
                                else:
                                    ir.text = ''
                            changed += 1
                    if field is not None:
                        field['sep'] = True
                elif ft == 'end':
                    field = None
                continue
            if field is not None and not field['sep'] and its:
                for ir in its:
                    field['instr_runs'].append(ir)
                    field['instr'] += ir.text or ''
            elif field is not None and field['sep'] and field['target'] is not None:
                # Кэш поля часто разбит на несколько w:t в нескольких run —
                # пишем метку только в первый w:t, все остальные очищаем.
                ts = r.findall('w:t', NS)
                if not field['cache_written']:
                    if ts:
                        ts[0].text = field['target'][1]
                        for extra in ts[1:]:
                            extra.text = ''
                        field['cache_written'] = True
                else:
                    for t in ts:
                        t.text = ''

    for p in body.findall('.//w:p', NS):
        rewrite_paragraph_fields(p)
    print('Переписано полей REF \\r -> REF \\h:', changed,
          'уникальных старых закладок:', len(bm_map))

    # --- Исправляем устаревшие литеральные ссылки «Таблица А.N»/«Рисунок А.N» ---
    # В исходном main есть сводная таблица на ШЭТ 221.24-1 (В.4) с uncoordinated
    # заглушками А.1..А.26. В_iter Проверяем соответствие подписей и правим на В.N.
    tbl_caps = {}
    fig_caps = {}
    for c in body:
        if local(c) != 'p':
            continue
        t = txt_of(c)
        m = re.match(r'^(Таблица|Рисунок)\s+В\.(\d+)\s*[–-]', t)
        if m:
            num = int(m.group(2))
            caps = tbl_caps if m.group(1) == 'Таблица' else fig_caps
            # «Продолжение» не перезаписывает основную подпись
            if num not in caps or 'Продолжение' not in t:
                caps[num] = t
    stale_re = re.compile(r'(Таблица|Рисунок)\s+А\.(\d+)')
    stale_fixed = 0
    for p in body.findall('.//w:p', NS):
        if not stale_re.search(txt_of(p)):
            continue
        for tnode in reversed(p.findall('.//w:t', NS)):
            s = tnode.text or ''
            if not stale_re.search(s):
                continue
            def repl(mm):
                nonlocal stale_fixed
                kind, n = mm.group(1), int(mm.group(2))
                target = n + (2 if kind == 'Рисунок' else 26)
                caps = fig_caps if kind == 'Рисунок' else tbl_caps
                assert target in caps and 'ШЭТ 221.24-1' in caps[target], (kind, n, target)
                stale_fixed += 1
                return f'{kind} В.{target}'
            tnode.text = stale_re.sub(repl, s)
    # Короткие повторы без слова: «Таблица В.29, А.4» -> «Таблица В.29, В.30»
    bare_re = re.compile(r'(?<![\w.])А\.(\d+)')
    for p in body.findall('.//w:p', NS):
        ptext = txt_of(p)
        kind = 'Рисунок' if 'Рисунок' in ptext else 'Таблица'
        delta = 2 if kind == 'Рисунок' else 26
        caps = fig_caps if kind == 'Рисунок' else tbl_caps
        for tnode in p.findall('.//w:t', NS):
            s = tnode.text or ''
            if not bare_re.search(s):
                continue
            def repl2(mm):
                nonlocal stale_fixed
                n = int(mm.group(1))
                target = n + delta
                assert target in caps and 'ШЭТ 221.24-1' in caps[target], (kind, n, target)
                stale_fixed += 1
                return f'В.{target}'
            tnode.text = bare_re.sub(repl2, s)
    print('Исправлено устаревших литеральных ссылок А.N -> В.N:', stale_fixed)

    # --- Подавляем авто-подпись LibreOffice на абзацах «Продолжение» ---
    # Стиль afffff2 («ПРИЛ Рисунок Название») в LibreOffice получает
    # автопрефикс «Рисунок А.1 -», хотя в Word его нет. Явный numId=0
    # отключает любую неявную нумерацию в не-Word движках.
    cont_fixed = 0
    for c in body:
        if local(c) != 'p':
            continue
        pPr = c.find('w:pPr', NS)
        sid = (pPr.find('w:pStyle', NS).get(q('val'))
               if (pPr is not None and pPr.find('w:pStyle', NS) is not None) else None)
        if sid != 'afffff2' and 'Продолжение' not in txt_of(c):
            continue
        if pPr is None:
            pPr = etree.Element(q('pPr'))
            c.insert(0, pPr)
        np = pPr.find('w:numPr', NS)
        if np is None:
            np = etree.Element(q('numPr'))
            pPr.insert(0, np)
        ni_el = np.find('w:numId', NS)
        if ni_el is None:
            ni_el = etree.SubElement(np, q('numId'))
        if ni_el.get(q('val')) != '0':
            ni_el.set(q('val'), '0')
            cont_fixed += 1
    print('Подавлено автопрефиксов на подписях «Продолжение»:', cont_fixed)

    # --- Убираем updateFields ---
    settings = etree.fromstring(z.read('word/settings.xml'))
    uf = settings.find('w:updateFields', NS)
    if uf is not None:
        settings.remove(uf)

    updated = {
        'word/document.xml': etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True),
        'word/settings.xml': etree.tostring(settings, xml_declaration=True, encoding='UTF-8', standalone=True),
    }
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as out:
        for item in z.infolist():
            out.writestr(item, updated.get(item.filename, z.read(item.filename)))
    z.close()
    print('Готово:', dst)


if __name__ == '__main__':
    flatten(sys.argv[1], sys.argv[2])
