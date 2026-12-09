"""KPI_Comm 1203: operational slides by the summary file of 09.12 (12.09_Сводный).

Slide 3 (November): instead of СУВД on 02.12 + РР outside СУВД - November from the reconciliation by the bonus report
  (sheet 'ПБО_Ноя', 'Выделяем в учете, отражено в БиП'), split into bonuses and ШС; supplier flag - column 'Направление'.
  Forecast (E-com - as given to FT) and October fact unchanged.
New slide 4 (December), a copy of slide 3: СУВД on 09.12 (sheet 'Прогн_Дек', bonuses + ШС, flag - column 'Направление')
  + РР for December outside СУВД (sheet 'PP': rows whose 'КУ - план' is not among СУВД numbers, rows without a КУ included,
  as on 02.12; external clients and storno without a supplier - non-suppliers) against the December forecast of the master;
  reference column - November by the reconciliation.
Groups by РН: E-Commerce_* - E-com; *М-плюс* - M+ (outside total); other AdTech_* - non-E-com; not AdTech - left out.
Usage: python3 -I kpi_comm_oc_0912.py SRC.pptx oc_0912.xlsx master.xlsx E-Com_FC.xlsx OUT.pptx
"""
import sys, re, copy, collections, openpyxl
from pptx import Presentation
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn

SRC, OC, MASTER, FC, OUT = sys.argv[1:6]
NOV, DEC = 10, 11
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
# ---------------- data 09.12
wb = openpyxl.load_workbook(OC, read_only=True, data_only=True)
PBO = [r for r in wb['ПБО_Ноя'].iter_rows(min_row=3, values_only=True) if isinstance(r[4], (int, float)) and r[3]]
assert {r[1] for r in PBO} == {'Выделяем в учете, отражено в БиП'} and {r[5] for r in PBO} == {'Бонусы', 'ШС'}
assert abs(sum(r[4] for r in PBO) / 1e6 - 1442.82) < 0.01                       # = pivot 'Общий итог' of the sheet
NV = collections.Counter()                                                      # November: (group, flag, type)
for r in PBO:
    g, f, t = grp(r[7]), 'N' if r[6] == 'Не поставщики' else 'S', 'B' if r[5] == 'Бонусы' else 'Ш'
    assert r[6] in ('Поставщики', 'Не поставщики') and g != 'не AdTech', r
    NV[(g, f, t)] += r[4] / 1e6
SU = [r for r in wb['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[1] in ('ШС', 'БОНУС') and isinstance(r[6], (int, float))]
assert abs(sum(r[6] for r in SU) / 1e6 - 221.70) < 0.01                       # = pivot 'Общий итог' of the sheet
su_ku = {str(r[5]) for r in SU}
PP = [r for r in wb['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1])]
assert {r[9] for r in PP} == {12}
PPX = [r for r in PP if str(r[15]) not in su_ku]
DV = collections.Counter()                                                      # December: (group, flag, source)
for r in SU:
    assert r[7] in ('Поставщик', 'Не поставщик'), r
    DV[(grp(r[3]), 'N' if r[7] == 'Не поставщик' else 'S', 'СУВД')] += r[6] / 1e6
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
for r in PPX: DV[(grp(r[16]), pp_flag(r), 'РР')] += (r[11] or 0) / 1e6
no_ku = sum((r[11] or 0) for r in PPX if r[15] in (None, '') and grp(r[16]) in ('E-com', 'AdTech')) / 1e6
with_ku = sum((r[11] or 0) for r in PPX if r[15] not in (None, '') and grp(r[16]) in ('E-com', 'AdTech')) / 1e6
print(f'РР вне СУВД (E-com + AdTech): с КУ {with_ku:.2f} (= панель сводной 61,45), без КУ {no_ku:.2f}; не AdTech {sum(v for k, v in DV.items() if k[0] == "не AdTech"):.2f}')
# ---------------- forecasts: November (E-com = FT, as given to FT), December (master)
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
rows = lambda sh, r0, r1, c0, c1, k=1.0: {i: [(x or 0) / k for x in r] for i, r in enumerate(wm[sh].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True), r0)}
PL = rows('10 PL', 5, 16, 5, 16, 1e6); SD = rows('13 Для слайда', 10, 20, 20, 31)
sm = lambda ks, m: sum(SD[k][m] for k in ks)
ft = openpyxl.load_workbook(FC, data_only=True)['E-COM']
FT = {ft.cell(r, 2).value: [ft.cell(r, c).value for c in range(3, 15)] for r in range(4, 7)}
FCST = {}
for m in (NOV, DEC):
    tS, tN = sm((13, 14, 17, 18), m) - PL[15][m], sm((15, 16, 19, 20), m)
    eN = sm((15, 16), m); eS = PL[5][m] - eN
    if m == NOV: neS, neN, eS, eN = tS - eS, tN - eN, FT['Поставщики'][m], FT['Не поставщики'][m]
    else: neS, neN = tS - eS, tN - eN
    FCST[m] = {('E-com', 'S'): eS, ('E-com', 'N'): eN, ('AdTech', 'S'): neS, ('AdTech', 'N'): neN, ('М+', 'S'): PL[15][m], ('М+', 'N'): 0.0}

# ---------------- pptx helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace(' ', ' ').strip()
def num(v, nb=True):
    n = round(v); s = f'{abs(n):,}'.replace(',', ' ' if nb else ' ')
    return ('-' + s) if n < 0 else s
def put(cell, text):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
def put_shape(sh, text):
    pr = sh.text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text; pr.runs[0]._r.get_or_add_rPr().set('lang', lang(text))
def dup_slide(prs, src, pos):
    """Copy of a slide (shapes and own parts: OLE, tags, images are copied as new parts), inserted at position pos."""
    new = prs.slides.add_slide(src.slide_layout)
    for sh in list(new.shapes): sh._element.getparent().remove(sh._element)
    rid_map = {}
    for rid, rel in src.part.rels.items():
        if rel.reltype.endswith('/slideLayout') or rel.reltype.endswith('/notesSlide'): continue
        if rel.is_external:
            rid_map[rid] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True); continue
        tp = rel.target_part
        ext = tp.partname.ext; base = re.sub(r'\d+\.' + ext + '$', '%d.' + ext, tp.partname)
        part = Part(prs.part.package.next_partname(base), tp.content_type, prs.part.package, tp.blob)
        rid_map[rid] = new.part.relate_to(part, rel.reltype)
    tree = new.shapes._spTree
    for el in src.shapes._spTree:
        if el.tag in (qn('p:nvGrpSpPr'), qn('p:grpSpPr')): continue
        tree.append(copy.deepcopy(el))
    for el in new._element.iter():
        for a in list(el.attrib):
            if a.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}') and el.attrib[a] in rid_map:
                el.attrib[a] = rid_map[el.attrib[a]]
    cdl = src._element.find(qn('p:cSld')).find(qn('p:custDataLst'))            # slide tags (think-cell)
    if cdl is not None:
        new_cdl = copy.deepcopy(cdl)
        for el in new_cdl.iter():
            for a_ in list(el.attrib):
                if a_.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}') and el.attrib[a_] in rid_map:
                    el.attrib[a_] = rid_map[el.attrib[a_]]
        new._element.find(qn('p:cSld')).find(qn('p:spTree')).addnext(new_cdl)
    lst = prs.slides._sldIdLst; items = list(lst)
    me = [e for e in items if prs.part.related_part(e.get(qn('r:id'))) is new.part][0]
    lst.remove(me); lst.insert(pos, me)
    return new

p = Presentation(SRC)
s3 = p.slides[2]
tab = lambda s: [sh for sh in s.shapes if sh.has_table][0].table
title = lambda s: [sh for sh in s.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0]
t3 = tab(s3)
L = [norm(t3.cell(r, 0).text) for r in range(len(t3.rows))]
assert L == ['Ноябрь 2026, млн руб.', 'Общая выручка (без М+)', 'Поставщики', 'Не поставщики', 'E-com', 'Поставщики', 'Не поставщики',
             'Не E-com', 'Поставщики', 'Не поставщики', 'Справочно: М+ (вне общей выручки)'], L
ROWS = {1: (('E-com', 'AdTech'), 'SN'), 2: (('E-com', 'AdTech'), 'S'), 3: (('E-com', 'AdTech'), 'N'), 4: (('E-com',), 'SN'), 5: (('E-com',), 'S'),
        6: (('E-com',), 'N'), 7: (('AdTech',), 'SN'), 8: (('AdTech',), 'S'), 9: (('AdTech',), 'N'), 10: (('М+',), 'SN')}
agg = lambda D, gs, fs, k: sum(v for (g, f, x), v in D.items() if g in gs and f in fs and x == k)
fsum = lambda m, gs, fs: sum(FCST[m][(g, f)] for g in gs for f in fs)
def fill(t, m, cols, ref):
    """cols: two (data, key) sources for columns 2 and 3; ref: function(row) for column 7 or None (keep)."""
    out = {}
    for r, (gs, fs) in ROWS.items():
        fc = fsum(m, gs, fs); a, b = (agg(D, gs, fs, k) for D, k in cols); tot = a + b
        put(t.cell(r, 1), num(fc)); put(t.cell(r, 2), num(a)); put(t.cell(r, 3), num(b)); put(t.cell(r, 4), num(tot))
        put(t.cell(r, 5), f'{round(tot / fc * 100)}%')
        d = tot - fc; put(t.cell(r, 6), ('+' if round(d) > 0 else '') + num(d))
        if ref: put(t.cell(r, 7), num(ref(gs, fs)))
        out[r] = (fc, a, b, tot)
    return out
# ================= slide 3: November by the reconciliation
assert norm(t3.cell(1, 1).text) == num(fsum(NOV, ('E-com', 'AdTech'), 'SN'), nb=False) and norm(t3.cell(4, 1).text) == num(FT['Итог'][NOV], nb=False)
old3 = {r: [norm(t3.cell(r, c).text) for c in range(1, 8)] for r in ROWS}
nov = fill(t3, NOV, ((NV, 'B'), (NV, 'Ш')), None)
put(t3.cell(0, 2), 'Бонусы, сверка на 09.12'); put(t3.cell(0, 3), 'ШС, сверка на 09.12')
tot = nov[1][3]
put_shape(title(s3), f'Прогноз по заведённым операциям ноябрь. По сверке на 09.12 = {num(tot)} млн руб. = {round(tot / nov[1][0] * 100)}% прогноза')
put_shape([sh for sh in s3.shapes if sh.name == 'TextBox 327'][0], 'Сверка по бонусному отчёту на 09.12 против прогноза')
# ================= new slide 4: December
s4 = dup_slide(p, s3, 3)
t4 = tab(s4)
dec = fill(t4, DEC, ((DV, 'СУВД'), (DV, 'РР')), lambda gs, fs: sum(v for (g, f, x), v in NV.items() if g in gs and f in fs))
def put_hdr(cell, main, sub):
    """Header with the deck's two sizes: main text in the first run's size, the note in brackets in the smaller run's size."""
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    small = [r for r in runs if r.font.size and r.font.size < runs[0].font.size][0]
    runs[0].text = main; small.text = sub
    for r in runs[1:]:
        if r is not small: r._r.getparent().remove(r._r)
    for r in (runs[0], small): r._r.get_or_add_rPr().set('lang', lang(r.text))
for c, h in ((0, 'Декабрь 2026, млн руб.'), (2, 'СУВД на 09.12'), (3, 'РР вне СУВД')):
    put(t4.cell(0, c), h)
put_hdr(t4.cell(0, 1), 'Прогноз ', '(мастер, вкл ФинТех)')
put_hdr(t4.cell(0, 7), 'Справочно: ноябрь по сверке ', '(искл М+ и ФинТех)')
tot4 = dec[1][3]
put_shape(title(s4), f'Прогноз по заведённым операциям декабрь. В СУВД и РР на 09.12 = {num(tot4)} млн руб. = {round(tot4 / dec[1][0] * 100)}% прогноза')
put_shape([sh for sh in s4.shapes if sh.name == 'TextBox 327'][0], 'СУВД на 09.12 и реестр РР вне СУВД против прогноза')
[sh for sh in s4.shapes if sh.has_table][0].name = 'Table Dec plan vs FC'
for s in (s3, s4):
    for sh in s.shapes:
        tfs = [c.text_frame for r_ in sh.table.rows for c in r_.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for run in pa.runs:
                    if run.text.strip(): run._r.get_or_add_rPr().set('lang', lang(run.text))
p.save(OUT)
names = {r: L[r] for r in ROWS}
print('November (fc, бонусы, ШС, итог):'); [print(f'  {names[r]:36}', [round(x, 2) for x in v], '| было', old3[r]) for r, v in nov.items()]
print('December (fc, СУВД, РР, итог):'); [print(f'  {names[r]:36}', [round(x, 2) for x in v]) for r, v in dec.items()]
print('saved', OUT)
