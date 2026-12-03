"""KPI_Comm 1202: E-com forecast Nov-Dec replaced by the FT forecast (E-Com_FC_102_1113, sheet E-COM, 'с учётом М+ и Финтех').

Base: the deck before the FT column (commit 5b7a1cc). E-com Nov / Dec = FT suppliers / non-suppliers on all slides:
  slide 2, 6, 7 - 'РН E-com' Nov-Dec = FT; total = master Gross − М+ with APP replaced by FT (non-E-com unchanged);
                   'с не РН AdTech' = FT + master non-RN AdTech forecast (unchanged);
  slide 3        - November forecast of E-com = FT November, total = non-E-com (master) + FT;
  slide 4        - Nov and Dec = FT in the KPI rows; M+ and confirmed fintech rows 'в ФТ' (included in FT);
                   excluded fintech (not revenue) keeps the old forecast 97.7 a month;
  slide 5        - December = FT the same way; November (02.12 data) unchanged.
10M values not in the master (РН E-com from the revenue export, colleagues' raw amounts) are constants below (0.01 mln).
Usage: python3 -I kpi_comm_ft_fc.py BASE.pptx E-Com_FC.xlsx master.xlsx OUT.pptx [values.json]
"""
import sys, re, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, FC, MASTER, OUT = sys.argv[1:5]
NOV, DEC = 10, 11
# ---------------- FT forecast
ws = openpyxl.load_workbook(FC, data_only=True)['E-COM']
FT = {ws.cell(r, 2).value: [ws.cell(r, c).value for c in range(3, 15)] for r in range(4, 7)}
assert list(FT) == ['Поставщики', 'Не поставщики', 'Итог'] and [ws.cell(2, c).value for c in (13, 14)] == ['Прогноз', 'Прогноз']
ftS, ftN = FT['Поставщики'], FT['Не поставщики']
for m in (NOV, DEC): assert abs(ftS[m] + ftN[m] - FT['Итог'][m]) < 0.01
# ---------------- master (Oct vF): '10 PL' rub -> mln, '13 Для слайда' monthly (T..AE), '12 Сегменты' risk by segment
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
rows = lambda sh, r0, r1, c0, c1, k=1.0: {i: [(x or 0) / k for x in r] for i, r in
                                          enumerate(wb[sh].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True), r0)}
PL = rows('10 PL', 5, 16, 5, 16, 1e6); RK = rows('10 PL', 72, 84, 5, 16, 1e6)
SD = rows('13 Для слайда', 10, 20, 20, 31); SDY = rows('13 Для слайда', 9, 20, 14, 14)      # column N = BU year
SG = rows('12 Сегменты', 59, 67, 3, 14)
sm = lambda D, ks, m: sum(D[k][m] for k in ks)
M10 = range(10)
# old forecast (master): E-com = APP, non-suppliers = segments 'Еком/Не поставщики'; total = Gross − М+
old = {}
for m in (NOV, DEC):
    eN = sm(SD, (15, 16), m); old[('ecom', 'N', m)] = eN; old[('ecom', 'S', m)] = PL[5][m] - eN
    old[('total', 'S', m)] = sm(SD, (13, 14, 17, 18), m) - PL[15][m]; old[('total', 'N', m)] = sm(SD, (15, 16, 19, 20), m)
    assert abs(old[('total', 'S', m)] + old[('total', 'N', m)] - (PL[16][m] - PL[15][m])) < 0.01
    assert abs(PL[5][m] - SD[10][m]) < 0.01
# new forecast: E-com = FT; total = old total − old E-com + FT (non-E-com unchanged)
new = {}
for m, sS, sN in ((NOV, ftS[NOV], ftN[NOV]), (DEC, ftS[DEC], ftN[DEC])):
    new[('ecom', 'S', m)], new[('ecom', 'N', m)] = sS, sN
    for g, v in (('S', sS), ('N', sN)): new[('total', g, m)] = old[('total', g, m)] - old[('ecom', g, m)] + v
# 10M (unchanged): total from master segments; РН E-com from the revenue export (slide 1: 3 882,4 / 3 316,4 / 566,1)
B10 = {('total', 'S'): sum(sm(SD, (13, 14, 17, 18), m) - PL[15][m] for m in M10), ('total', 'N'): sum(sm(SD, (15, 16, 19, 20), m) for m in M10),
       ('ecom', 'S'): 3316.37, ('ecom', 'N'): 566.06}
# non-RN AdTech (risk): 10M and forecast by month, as on slides 1-2 / 6-7
R = {('total', 'S'): [sm(SG, (60, 61, 64, 65), m) - RK[82][m] for m in range(12)], ('total', 'N'): [sm(SG, (62, 63, 66, 67), m) for m in range(12)],
     ('ecom', 'S'): [RK[72][m] for m in range(12)], ('ecom', 'N'): [0.0] * 12}
assert all(abs(sm(SG, (62, 63), m)) < 1e-9 for m in range(12))                 # no non-RN E-com non-suppliers -> all to suppliers
for k in ('total', 'ecom'):
    for g in 'ST': pass
def val(k, g, which):                       # dict: 10M, Nov, Dec, YR for base (без не РН) and with risk
    if g == 'T': return {x: val(k, 'S', which)[x] + val(k, 'N', which)[x] for x in ('10M', 'Nov', 'Dec', 'YR', 'R10', 'RYR')}
    D = new if which == 'new' else old
    out = {'10M': B10[(k, g)], 'Nov': D[(k, g, NOV)], 'Dec': D[(k, g, DEC)]}
    out['YR'] = out['10M'] + out['Nov'] + out['Dec']
    out['R10'] = sum(R[(k, g)][:10]); out['RYR'] = sum(R[(k, g)]); out['RNov'] = R[(k, g)][NOV]; out['RDec'] = R[(k, g)][DEC]
    return out
V = {(k, g): val(k, g, 'new') for k in ('total', 'ecom') for g in 'SNT'}
O = {(k, g): val(k, g, 'old') for k in ('total', 'ecom') for g in 'SNT'}
for key in V:
    if key[1] == 'T':
        for x in ('RNov', 'RDec'): V[key][x] = V[(key[0], 'S')][x] + V[(key[0], 'N')][x]; O[key][x] = V[key][x]
# old values must reproduce the deck before the change (slides 2 / 6 / 7)
EXP_OLD = {('total', 'T'): (1466, 1771, 10340, 11536), ('total', 'S'): (1327, 1613, 9133, 10325), ('total', 'N'): (138, 158, 1207, 1211),
           ('ecom', 'T'): (880, 1174, 5937, 6016), ('ecom', 'S'): (805, 1079, 5200, 5279), ('ecom', 'N'): (75, 95, 736, 736)}
for key, e in EXP_OLD.items():
    o = O[key]; got = tuple(round(x) for x in (o['Nov'], o['Dec'], o['YR'], o['YR'] + o['RYR']))
    assert got == e, (key, got, e)
BU = {('total', 'T'): SDY[12][0], ('total', 'S'): sm(SDY, (13, 14, 17, 18), 0), ('total', 'N'): sm(SDY, (15, 16, 19, 20), 0),
      ('ecom', 'T'): SDY[10][0], ('ecom', 'S'): sm(SDY, (13, 14), 0), ('ecom', 'N'): sm(SDY, (15, 16), 0)}
TG = {('total', 'T'): 9770.0, ('total', 'S'): 8470.0, ('total', 'N'): 1300.0, ('ecom', 'S'): 4831.0}
near = []
def chk(label, v):                                                              # flag values close to x.5 (rounding not robust)
    if abs(abs(v - int(v)) - 0.5) < 0.06: near.append((label, round(v, 3)))
    return v

# ---------------- pptx helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace(' ', ' ').strip()
def fmt(v, nb=False, sign=False):
    n = round(v); s = f'{n:,}'.replace(',', ' ' if nb else ' ') if n else '0'
    return ('+' + s) if sign and n > 0 else s
def fpct(x):
    n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def fill_of(txt):
    n = int(txt.replace('%', '').replace('+', '')); return 'CCFFCC' if n > 5 else ('FFEB9C' if n >= -5 else 'FFC7CE')
def put(cell, text, fill=None):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old_ = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))][0]
        el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', fill)
        old_.addprevious(el); pr.remove(old_)
def table(s): return [sh for sh in s.shapes if sh.has_table][0].table
def title(s): return [sh for sh in s.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0]
def set_title(s, text):
    pr = title(s).text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text; pr.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')
log = []
def upd(slide_no, t, r, c, text, fill=None):
    was = norm(t.cell(r, c).text)
    if was != norm(text) or fill:
        put(t.cell(r, c), text, fill); log.append((slide_no, norm(t.cell(r, 0).text), c, was, norm(text)))

p = Presentation(SRC)
sl = list(p.slides)
ROWS = [(('total', 'T'), 'Общая выручка (без М+)'), (('total', 'S'), 'Поставщики'), (('total', 'N'), 'Не поставщики'),
        (('ecom', 'T'), 'РН E-com'), (('ecom', 'S'), 'Поставщики'), (('ecom', 'N'), 'Не поставщики')]
# ================= slide 2: 10+2
t2 = table(sl[1])
for i, (key, lab) in enumerate(ROWS):
    r = 2 + i; v = V[key]
    assert norm(t2.cell(r, 0).text) == lab, (t2.cell(r, 0).text, lab)
    b, w = chk(f's2 {key} без', v['YR']), chk(f's2 {key} с', v['YR'] + v['RYR'])
    upd(2, t2, r, 1, fmt(b)); upd(2, t2, r, 2, fmt(w))
    bu, tg = BU[key], TG.get(key)
    assert norm(t2.cell(r, 3).text) == fmt(bu) and norm(t2.cell(r, 4).text) == (fmt(tg) if tg else '-')
    for c, x in ((6, b / bu - 1), (7, w / bu - 1)) + (((8, b / tg - 1), (9, w / tg - 1)) if tg else ()):
        txt = fpct(x); upd(2, t2, r, c, txt, fill_of(txt))
# ================= slides 6-7: by month
for si, with_r in ((5, False), (6, True)):
    t = table(sl[si])
    assert norm(t.cell(1, 11).text) == 'Ноя' and norm(t.cell(1, 12).text) == 'Дек' and norm(t.cell(1, 15).text) == '10+2'
    for i, (key, lab) in enumerate(ROWS):
        r = 2 + i; v = V[key]
        assert norm(t.cell(r, 0).text) == lab
        add = (lambda x: v['R' + x]) if with_r else (lambda x: 0)
        upd(si + 1, t, r, 11, fmt(chk(f's{si + 1} {key} Nov', v['Nov'] + add('Nov'))))
        upd(si + 1, t, r, 12, fmt(chk(f's{si + 1} {key} Dec', v['Dec'] + add('Dec'))))
        upd(si + 1, t, r, 15, fmt(v['YR'] + (v['RYR'] if with_r else 0)))
        assert norm(t.cell(r, 15).text) == norm(t2.cell(r, 2 if with_r else 1).text)            # ties to slide 2
# ================= slide 3: November vs forecast
t3 = table(sl[2])
L3 = [norm(t3.cell(r, 0).text) for r in range(len(t3.rows))]
assert L3[1:7] == ['Общая выручка (без М+)', 'Поставщики', 'Не поставщики', 'E-com', 'Поставщики', 'Не поставщики'] and L3[7] == 'Не E-com'
# fact on 02.12 (СУВД + РР вне СУВД), 0.01 mln - from the operational control file (kpi_comm_oc_1202.py)
FACT = {('total', 'S'): 570.71 + 556.41 + 77.43 + 51.49, ('total', 'N'): 62.13 + 18.90 - 2.77 + 6.43,
        ('ecom', 'S'): 570.71 + 77.43, ('ecom', 'N'): 62.13 - 2.77}
for k in ('total', 'ecom'): FACT[(k, 'T')] = FACT[(k, 'S')] + FACT[(k, 'N')]
for i, key in enumerate([('total', 'T'), ('total', 'S'), ('total', 'N'), ('ecom', 'T'), ('ecom', 'S'), ('ecom', 'N')]):
    r = 1 + i; fc, fa = V[key]['Nov'], FACT[key]
    assert norm(t3.cell(r, 1).text) == fmt(O[key]['Nov']) and norm(t3.cell(r, 4).text) == fmt(fa), (key, t3.cell(r, 4).text)
    upd(3, t3, r, 1, fmt(chk(f's3 {key} fc', fc), nb=True))
    upd(3, t3, r, 5, f'{round(fa / fc * 100)}%')
    d = chk(f's3 {key} gap', fa - fc)
    upd(3, t3, r, 6, ('-' + fmt(-d, nb=True)) if d < 0 else ('+' + fmt(d, nb=True)))
tot3 = FACT[('total', 'T')]
set_title(sl[2], title(sl[2]).text_frame.text.replace('= 91% прогноза', f'= {round(tot3 / V[("total", "T")]["Nov"] * 100)}% прогноза'))
# ================= slides 4-5: E-com waterfall
LAB = ['E-com: основной КПЭ (без М+)', 'Поставщики', 'Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
       '+ Финтех подтверждённый (в выручке)', 'E-com с М+ и финтехом', '+ Финтех исключённый (риск зачёта Мпэй)', 'E-com со всем финтехом']
MP10, FO10, FX10 = 62.40, 131.90, 275.94                          # colleagues' raw amounts 10M (М+ непоставщики, ФинТех, убрано)
FO_M, FX_M = (25.24 + 32.27 + 54.18) / 3, (35.68 + 70.90 + 186.58) / 3   # old forecast a month: average Aug-Oct
K10 = {'S': B10[('ecom', 'S')] - MP10, 'N': B10[('ecom', 'N')]}
OC_NOV = {'S': 642.24, 'N': 59.36, 'mp': 5.90}                    # November on 02.12 (slide 5), as before
def waterfall(nov_kind):
    """columns: 10M, Nov, Dec; None = 'в ФТ'. nov_kind: 'ft' (slide 4) or 'oc' (slide 5)."""
    if nov_kind == 'ft': nS, nN, nmp, nfo = ftS[NOV], ftN[NOV], None, None
    else: nS, nN, nmp, nfo = OC_NOV['S'], OC_NOV['N'], OC_NOV['mp'], FO_M
    rows_ = {'S': [K10['S'], nS, ftS[DEC]], 'N': [K10['N'], nN, ftN[DEC]]}
    rows_['K'] = [a + b for a, b in zip(rows_['S'], rows_['N'])]
    rows_['mp'] = [MP10, nmp, None]; rows_['fo'] = [FO10, nfo, None]; rows_['fx'] = [FX10, FX_M, FX_M]
    z = lambda a: [x or 0 for x in a]
    rows_['c1'] = [a + b for a, b in zip(rows_['K'], z(rows_['mp']))]
    rows_['c2'] = [a + b for a, b in zip(rows_['c1'], z(rows_['fo']))]
    rows_['c3'] = [a + b for a, b in zip(rows_['c2'], z(rows_['fx']))]
    return [rows_[k] for k in ('K', 'S', 'N', 'mp', 'c1', 'fo', 'c2', 'fx', 'c3')]
TG_E = 6100.0
for si, kind in ((3, 'ft'), (4, 'oc')):
    s = sl[si]; t = table(s)
    assert [norm(t.cell(r, 0).text) for r in range(2, 11)] == LAB
    W = waterfall(kind)
    yr = [sum(x or 0 for x in a) for a in W]
    for i, a in enumerate(W):
        r = 2 + i; add = i in (3, 5, 7)
        assert norm(t.cell(r, 1).text) == fmt(a[0], sign=add), (si, LAB[i], t.cell(r, 1).text, a[0])        # 10M unchanged
        for c, x in ((2, a[1]), (3, a[2])):
            if c == 2 and kind == 'oc':
                assert norm(t.cell(r, c).text) == fmt(x, sign=add), (LAB[i], t.cell(r, c).text, x); continue   # Nov on 02.12 unchanged
            upd(si + 1, t, r, c, 'в ФТ' if x is None else fmt(chk(f's{si + 1} {LAB[i]} c{c}', x), sign=add))
        upd(si + 1, t, r, 4, fmt(chk(f's{si + 1} {LAB[i]} 10+2', yr[i]), sign=add))
    for i in (0, 4, 6, 8): txt = fpct(yr[i] / TG_E - 1); upd(si + 1, t, 2 + i, 7, txt, fill_of(txt))
    txt = fpct(yr[1] / 4831.0 - 1); upd(si + 1, t, 3, 7, txt, fill_of(txt))
    for i in (3, 5, 7): upd(si + 1, t, 2 + i, 8, fpct(yr[i] / yr[0]))
    for i in (4, 6, 8): upd(si + 1, t, 2 + i, 8, fpct(yr[i] / yr[0] - 1))
    hdr = (0, 2, 'Прогноз', 'Прогноз ФТ') if kind == 'ft' else (0, 2, 'Предв. / прогноз', 'Предв. / прогноз ФТ')
    assert norm(t.cell(hdr[0], hdr[1]).text) == hdr[2]; upd(si + 1, t, hdr[0], hdr[1], hdr[3])
    nb = lambda v: fmt(v, nb=True)
    head = 'E-com 10+2' if kind == 'ft' else 'E-com 10+2, ноябрь по данным на 02.12'
    set_title(s, f'{head}: КПЭ {nb(yr[0])} млн, с М+ и финтехом – до {nb(yr[8])} млн руб.')
    print(f'slide {si + 1}:'); [print(f'  {LAB[i]:42}', [None if x is None else round(x, 2) for x in W[i]], round(yr[i], 2)) for i in range(9)]
# proofing language for every run in changed tables / titles
for s in sl:
    for sh in s.shapes:
        if sh.has_text_frame or sh.has_table:
            tfs = [c.text_frame for r_ in sh.table.rows for c in r_.cells] if sh.has_table else [sh.text_frame]
            for tf in tfs:
                for pa in tf.paragraphs:
                    for run in pa.runs:
                        if run.text.strip(): run._r.get_or_add_rPr().set('lang', lang(run.text))
p.save(OUT)
if len(sys.argv) > 5:                                                           # values for the backup document
    import json
    WF = {si + 1: waterfall(kind) for si, kind in ((3, 'ft'), (4, 'oc'))}
    dump = {'V': {f'{k}_{g}': v for (k, g), v in V.items()}, 'O': {f'{k}_{g}': v for (k, g), v in O.items()},
            'BU': {f'{k}_{g}': v for (k, g), v in BU.items()}, 'TG': {f'{k}_{g}': v for (k, g), v in TG.items()},
            'FACT': {f'{k}_{g}': v for (k, g), v in FACT.items()}, 'WF': WF, 'FT': FT, 'FO_M': FO_M, 'FX_M': FX_M}
    json.dump(dump, open(sys.argv[5], 'w'), ensure_ascii=False, indent=1)
for x in log: print(x)
print('near .5:', near)
print('saved', OUT)
