"""KPI_Comm (user's version of 10.12): December run-rate.

Slide 4 (December operational): new column 'Ранрейт на полный декабрь на базе 01-09.12' = entered on 09.12 (СУВД + РР outside
  СУВД, as in the column 'Итого заведено') × 31 / 9 (calendar days); '% от прогноза' and 'Отклонение' now compare the run-rate
  with the forecast (given to FT).
Slide 5 (E-com steps), the user's placeholders: December = run-rate of E-com (suppliers / non-suppliers, by РН as on slide 4);
  M+ on РН E-com in December - 0 (the December register has no M+ rows); fintech - forecast 37,2 (no data, as in November);
  targets of suppliers / non-suppliers - the FT file (2026); deviations recomputed; the user's empty column kept empty.
Usage: python3 -I kpi_comm_rr_1210.py DECK.pptx oc_0912.xlsx master_upd.xlsx E-Com_FC.xlsx OUT.pptx
"""
import sys, re, copy, collections, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, OC, MASTER, FC, OUT = sys.argv[1:6]
NOV, DEC = 10, 11
RR = 31 / 9
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
# ---------------- December entered on 09.12 (as kpi_comm_oc_0912.py)
wb = openpyxl.load_workbook(OC, read_only=True, data_only=True)
SU = [r for r in wb['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[1] in ('ШС', 'БОНУС') and isinstance(r[6], (int, float))]
assert abs(sum(r[6] for r in SU) / 1e6 - 221.70) < 0.01
su_ku = {str(r[5]) for r in SU}
PP = [r for r in wb['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1])]
PPX = [r for r in PP if str(r[15]) not in su_ku]
assert not [r for r in PP if r[0] == 'М+']                          # no M+ rows in the December register
DV = collections.Counter()
for r in SU: DV[(grp(r[3]), 'N' if r[7] == 'Не поставщик' else 'S')] += r[6] / 1e6
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
for r in PPX: DV[(grp(r[16]), pp_flag(r))] += (r[11] or 0) / 1e6
# ---------------- forecast given to FT, December: E-com - FT file, the rest - master (vF_upd)
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
rows = lambda sh, r0, r1, c0, c1, k=1.0: {i: [(x or 0) / k for x in r] for i, r in enumerate(wm[sh].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True), r0)}
PL = rows('10 PL', 5, 16, 5, 16, 1e6); SD = rows('13 Для слайда', 10, 20, 20, 31)
sm = lambda ks: sum(SD[k][DEC] for k in ks)
ft = openpyxl.load_workbook(FC, data_only=True)['E-COM']
FT = {ft.cell(r, 2).value: [ft.cell(r, c).value for c in range(3, 16)] for r in range(4, 7)}
eN = sm((15, 16)); eS = PL[5][DEC] - eN
FCD = {('E-com', 'S'): FT['Поставщики'][DEC], ('E-com', 'N'): FT['Не поставщики'][DEC],
       ('AdTech', 'S'): sm((13, 14, 17, 18)) - PL[15][DEC] - eS, ('AdTech', 'N'): sm((15, 16, 19, 20)) - eN, ('М+', 'S'): PL[15][DEC], ('М+', 'N'): 0.0}
R4 = {1: (('E-com', 'AdTech'), 'SN'), 2: (('E-com', 'AdTech'), 'S'), 3: (('E-com', 'AdTech'), 'N'), 4: (('E-com',), 'SN'), 5: (('E-com',), 'S'),
      6: (('E-com',), 'N'), 7: (('AdTech',), 'SN'), 8: (('AdTech',), 'S'), 9: (('AdTech',), 'N'), 10: (('М+',), 'SN')}
val = lambda D, gs, fs: sum(D[(g, f)] for g in gs for f in fs)

# ---------------- pptx helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace(' ', ' ').strip()
def fmt(v, sign=False, nb=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    s = f'{abs(n):,}'.replace(',', ' ' if nb else ' '); s = ('-' + s) if n < 0 else s
    return ('+' + s) if sign and n > 0 else s
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):                                                     # deck scheme of 10.12
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
def put(cell, text, fill=None):
    paras = cell.text_frame.paragraphs
    runs = [r for pp in paras for r in pp.runs]
    if not runs:                                                    # empty cell: add a run with the cell's end-paragraph properties
        r = paras[0].add_run(); runs = [r]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    for p_ in paras[1:]: p_._p.getparent().remove(p_._p)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))]
        el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', fill)
        if old: old[0].addprevious(el); pr.remove(old[0])
        else: pr.append(el)
def put_two(cell, main, sub, small_from):
    """Header in the deck's two sizes; the small run copied from another header cell."""
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = main
    for r in runs[1:]: r._r.getparent().remove(r._r)
    small = copy.deepcopy([r for pp in small_from.text_frame.paragraphs for r in pp.runs if r.font.size and r.font.size < Presentation_size][0]._r)
    small.find(qn('a:t')).text = sub; runs[0]._r.addnext(small)
    for r in (runs[0]._r, small): r.get_or_add_rPr().set('lang', lang(r.find(qn('a:t')).text))
Presentation_size = 177800
p = Presentation(DECK)
SL = list(p.slides)
# ================= slide 4: run-rate column
s4 = SL[3]; gf = [sh for sh in s4.shapes if sh.has_table][0]; t4 = gf.table
H = [norm(t4.cell(0, c).text) for c in range(len(t4.columns))]
assert H[0] == 'Декабрь 2026, млн руб.' and H[4].startswith('Итого заведено') and H[5] == '% от прогноза' and H[6] == 'Отклонение' and len(H) == 8, H
tbl = t4._tbl
grid = tbl.find(qn('a:tblGrid')); gcs = grid.findall(qn('a:gridCol')); gcs[4].addnext(copy.deepcopy(gcs[4]))
for tr in tbl.findall(qn('a:tr')):
    tcs = tr.findall(qn('a:tc')); tcs[4].addnext(copy.deepcopy(tcs[4]))
W = [2800000, 1000000, 950000, 950000, 1100000, 1150000, 950000, 1300000, 1255400]
assert sum(W) == gf.width
for g, w in zip(grid.findall(qn('a:gridCol')), W): g.set('w', str(w))
put_two(t4.cell(0, 5), 'Ранрейт на полный декабрь ', 'на базе 01-09.12', t4.cell(0, 1))
put_two(t4.cell(0, 6), '% от прогноза ', '(ранрейт)', t4.cell(0, 1))
put_two(t4.cell(0, 7), 'Отклонение ', '(ранрейт)', t4.cell(0, 1))
num_ = lambda s: int(norm(s).replace(' ', '').replace('+', ''))
res4 = {}
for r, (gs, fs) in R4.items():
    fc, fa = val(FCD, gs, fs), val(DV, gs, fs); rr = fa * RR
    assert abs(num_(t4.cell(r, 1).text) - fc) <= 0.51 and abs(num_(t4.cell(r, 4).text) - fa) <= 0.51, (r, t4.cell(r, 1).text, fc, t4.cell(r, 4).text, fa)
    put(t4.cell(r, 5), fmt(rr, nb=True)); put(t4.cell(r, 6), f'{round(rr / fc * 100)}%')
    d = rr - fc; put(t4.cell(r, 7), ('+' if d >= 0.5 else '') + fmt(d, nb=True))
    res4[r] = (fc, fa, rr)
# ================= slide 5: December run-rate, FT targets
s5 = SL[4]; t5 = [sh for sh in s5.shapes if sh.has_table][0].table
LAB = ['E-com: основной КПЭ (без М+ и финтех)', 'Поставщики', 'Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
       '+ Финтех подтверждённый в выручке', 'E-com с М+ и финтехом']
assert [norm(t5.cell(r, 0).text) for r in range(2, 9)] == LAB
assert norm(t5.cell(1, 3).text) == 'Дек, ранрейт по 01-09.12' and norm(t5.cell(0, 6).text) == 'Таргет, отданный в ФТ'
assert all(norm(t5.cell(r, 3).text) == 'вставить' for r in range(2, 9))
assert [norm(t5.cell(r, 6).text) for r in range(2, 9)] == ['6 100', 'Сюда вставить из файла ФТ', 'Сюда вставить из файла ФТ', '-', '6 100', '-', '6 100']
MP_NOV, FO = 5.90, (25.24 + 32.27 + 54.18) / 3
K10 = {'S': 3316.37 - 62.40, 'N': 566.06}
Pn = wb['ПБО_Ноя']
PBO = [r for r in Pn.iter_rows(min_row=3, values_only=True) if isinstance(r[4], (int, float)) and r[3]]
EN_ = {g: sum(r[4] for r in PBO if str(r[7]).startswith('E-Commerce') and r[6] == f) / 1e6 for g, f in (('S', 'Поставщики'), ('N', 'Не поставщики'))}
DE = {g: DV[('E-com', g)] * RR for g in 'SN'}
MP_DEC = 0.0
WW = {'S': [K10['S'], EN_['S'] - MP_NOV, DE['S'] - MP_DEC], 'N': [K10['N'], EN_['N'], DE['N']]}
WW['K'] = [a + b for a, b in zip(WW['S'], WW['N'])]
WW['mp'] = [62.40, MP_NOV, MP_DEC]; WW['fo'] = [131.90, FO, FO]
WW['c1'] = [a + b for a, b in zip(WW['K'], WW['mp'])]; WW['c2'] = [a + b for a, b in zip(WW['c1'], WW['fo'])]
ROWS = [WW[k] for k in ('K', 'S', 'N', 'mp', 'c1', 'fo', 'c2')]
yr = [sum(a) for a in ROWS]
for i, a in enumerate(ROWS):
    r = 2 + i; add = i in (3, 5)
    assert norm(t5.cell(r, 1).text) == fmt(a[0], sign=add) and norm(t5.cell(r, 2).text) == fmt(a[1], sign=add), (LAB[i], t5.cell(r, 1).text, t5.cell(r, 2).text)
    put(t5.cell(r, 3), fmt(a[2], sign=add) if round(a[2]) else '0'); put(t5.cell(r, 4), fmt(yr[i], sign=add))
    ref = [x for pp in t5.cell(r, 2).text_frame.paragraphs for x in pp.runs][0]._r.find(qn('a:rPr'))
    for c in (3, 4):                                                # the user's placeholders lost the row style: take it from November
        run = [x for pp in t5.cell(r, c).text_frame.paragraphs for x in pp.runs][0]._r
        old = run.find(qn('a:rPr')); new = copy.deepcopy(ref); new.set('lang', lang(run.find(qn('a:t')).text))
        if old is not None: old.addprevious(new); run.remove(old)
        else: run.insert(0, new)
TG = {0: 6100.0, 1: FT['Поставщики'][12], 2: FT['Не поставщики'][12], 4: 6100.0, 6: 6100.0}
assert '2026' in str(ft['O3'].value)
put(t5.cell(3, 6), fmt(TG[1])); put(t5.cell(4, 6), fmt(TG[2]))
for i, tg in TG.items(): x = yr[i] / tg - 1; put(t5.cell(2 + i, 7), fpct(x), colour(x))
tp = [sh for sh in s5.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0].text_frame.paragraphs[0]
for r_ in tp.runs[1:]: r_._r.getparent().remove(r_._r)
nb = lambda v: fmt(v, nb=True)
tp.runs[0].text = f'E-com 10+2, декабрь по ранрейту: КПЭ {nb(yr[0])} млн, с М+ и финтехом – до {nb(yr[6])} млн руб.'
tp.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')
for s in (s4, s5):
    for sh in s.shapes:
        tfs = [c.text_frame for r_ in sh.table.rows for c in r_.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for run in pa.runs:
                    if run.text.strip(): run._r.get_or_add_rPr().set('lang', lang(run.text))
p.save(OUT)
names = ['Общая', '  S', '  N', 'E-com', '  S', '  N', 'Не E-com', '  S', '  N', 'М+']
for r, v in res4.items(): print('s4', names[r - 1], [round(x, 2) for x in v], f'{v[2] / v[0]:.0%}')
for i, a in enumerate(ROWS): print('s5', f'{LAB[i]:40}', [round(x, 2) for x in a], round(yr[i], 2), (f'vs {TG[i]:.1f}: {yr[i] / TG[i] - 1:+.1%}' if i in TG else ''))
print('saved', OUT)
