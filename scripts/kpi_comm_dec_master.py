"""KPI_Comm 1203 (user's 6-slide version): December back to our usual forecast (master), November stays FT; totals recomputed.

Slides found by table name: 'Commerce KPI 10M' with '10+2' header (10+2 metrics), 'E-com KPI and add-ons 02.12'
(November on 02.12, December = master: APP, segments 'Еком/Не поставщики', M+ / fintech / excluded fintech = average Aug-Oct),
'Commerce KPI by month 1/2'. Slide 3 (November only) is not touched. User's labels are kept; only number cells and
the forecast header of the E-com slide change (December is no longer FT).
Usage: python3 -I kpi_comm_dec_master.py USER.pptx E-Com_FC.xlsx master.xlsx OUT.pptx [values.json]
"""
import sys, re, json, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, FC, MASTER, OUT = sys.argv[1:5]
NOV, DEC = 10, 11
ws = openpyxl.load_workbook(FC, data_only=True)['E-COM']
FT = {ws.cell(r, 2).value: [ws.cell(r, c).value for c in range(3, 15)] for r in range(4, 7)}
assert list(FT) == ['Поставщики', 'Не поставщики', 'Итог']
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
rows = lambda sh, r0, r1, c0, c1, k=1.0: {i: [(x or 0) / k for x in r] for i, r in
                                          enumerate(wb[sh].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True), r0)}
PL = rows('10 PL', 5, 16, 5, 16, 1e6); RK = rows('10 PL', 72, 84, 5, 16, 1e6)
SD = rows('13 Для слайда', 10, 20, 20, 31); SDY = rows('13 Для слайда', 9, 20, 14, 14)
SG = rows('12 Сегменты', 59, 67, 3, 14)
sm = lambda D, ks, m: sum(D[k][m] for k in ks)
# master forecast (our usual) and FT, by month
MST, FTV = {}, {}
for m in (NOV, DEC):
    eN = sm(SD, (15, 16), m); MST[('ecom', 'N', m)] = eN; MST[('ecom', 'S', m)] = PL[5][m] - eN
    MST[('total', 'S', m)] = sm(SD, (13, 14, 17, 18), m) - PL[15][m]; MST[('total', 'N', m)] = sm(SD, (15, 16, 19, 20), m)
    assert abs(MST[('total', 'S', m)] + MST[('total', 'N', m)] - (PL[16][m] - PL[15][m])) < 0.01
    FTV[('ecom', 'S', m)], FTV[('ecom', 'N', m)] = FT['Поставщики'][m], FT['Не поставщики'][m]
    for g in 'SN': FTV[('total', g, m)] = MST[('total', g, m)] - MST[('ecom', g, m)] + FTV[('ecom', g, m)]
SRCM = {NOV: FTV, DEC: MST}                                                     # November - FT, December - master
B10 = {('total', 'S'): sum(sm(SD, (13, 14, 17, 18), m) - PL[15][m] for m in range(10)), ('total', 'N'): sum(sm(SD, (15, 16, 19, 20), m) for m in range(10)),
       ('ecom', 'S'): 3316.37, ('ecom', 'N'): 566.06}                       # РН E-com 10M from the revenue export (slide 1)
R = {('total', 'S'): [sm(SG, (60, 61, 64, 65), m) - RK[82][m] for m in range(12)], ('total', 'N'): [sm(SG, (62, 63, 66, 67), m) for m in range(12)],
     ('ecom', 'S'): [RK[72][m] for m in range(12)], ('ecom', 'N'): [0.0] * 12}
V = {}
for k in ('total', 'ecom'):
    for g in 'SN':
        v = {'10M': B10[(k, g)], 'Nov': SRCM[NOV][(k, g, NOV)], 'Dec': SRCM[DEC][(k, g, DEC)],
             'RNov': R[(k, g)][NOV], 'RDec': R[(k, g)][DEC], 'R10': sum(R[(k, g)][:10])}
        v['YR'] = v['10M'] + v['Nov'] + v['Dec']; v['RYR'] = v['R10'] + v['RNov'] + v['RDec']; V[(k, g)] = v
    V[(k, 'T')] = {x: V[(k, 'S')][x] + V[(k, 'N')][x] for x in V[(k, 'S')]}
BU = {('total', 'T'): SDY[12][0], ('total', 'S'): sm(SDY, (13, 14, 17, 18), 0), ('total', 'N'): sm(SDY, (15, 16, 19, 20), 0),
      ('ecom', 'T'): SDY[10][0], ('ecom', 'S'): sm(SDY, (13, 14), 0), ('ecom', 'N'): sm(SDY, (15, 16), 0)}
TG = {('total', 'T'): 9770.0, ('total', 'S'): 8470.0, ('total', 'N'): 1300.0, ('ecom', 'S'): 4831.0}
# displayed totals must add up: if a total sits on x.5 (10M from 0.1 rounding), take the rounding that equals S + N
def disp(k, x):
    t, s, n = (V[(k, g)][x] if not isinstance(x, tuple) else sum(V[(k, g)][y] for y in x) for g in 'TSN')
    rs, rn, rt = round(s), round(n), round(t)
    if rt != rs + rn and abs(abs(n - int(n)) - 0.5) < 0.06: rn = rt - rs
    if rt != rs + rn and abs(abs(t - int(t)) - 0.5) < 0.06: rt = rs + rn
    return {'T': rt, 'S': rs, 'N': rn}

lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace(' ', ' ').strip()
def fmt(n, sign=False):
    n = round(n); s = f'{n:,}'.replace(',', ' ') if n else '0'
    return ('+' + s) if sign and n > 0 else s
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def fill_of(txt): n = int(txt.replace('%', '').replace('+', '')); return 'CCFFCC' if n > 5 else ('FFEB9C' if n >= -5 else 'FFC7CE')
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
log = []
def upd(sn, t, r, c, text, fill=None):
    was = norm(t.cell(r, c).text)
    if was != norm(text) or (fill and was != norm(text)): log.append((sn, norm(t.cell(r, 0).text), c, was, norm(text)))
    if was != norm(text) or fill: put(t.cell(r, c), text, fill)
def tab(s, name): return [sh for sh in s.shapes if sh.has_table and sh.name == name][0].table
def title(s): return [sh for sh in s.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0]

p = Presentation(SRC)
SL = list(p.slides)
by = lambda name: [(i, s) for i, s in enumerate(SL, 1) if any(sh.has_table and sh.name == name for sh in s.shapes)]
s2 = [(i, s) for i, s in by('Commerce KPI 10M') if title(s).text_frame.text.strip().endswith('10+2 2026')]
assert len(s2) == 1; n2, s2 = s2[0]
ROWS = [(('total', 'T'), 'Общая выручка (без М+)'), (('total', 'S'), 'Поставщики'), (('total', 'N'), 'Не поставщики'),
        (('ecom', 'T'), 'РН E-com'), (('ecom', 'S'), 'Поставщики'), (('ecom', 'N'), 'Не поставщики')]
# ================= 10+2 metrics
t2 = tab(s2, 'Commerce KPI 10M')
for k in ('total', 'ecom'):
    db, dw = disp(k, 'YR'), {g: round(V[(k, g)]['YR'] + V[(k, g)]['RYR']) for g in 'TSN'}
    for g in 'TSN':                                       # no non-RN part -> same number in both columns
        if abs(V[(k, g)]['RYR']) < 1e-9: dw[g] = db[g]
    for i, (key, lab) in enumerate(ROWS):
        if key[0] != k: continue
        r = 2 + i; g = key[1]
        assert norm(t2.cell(r, 0).text) == lab and norm(t2.cell(r, 3).text) == fmt(BU[key])
        b, w = db[g], dw[g]
        upd(n2, t2, r, 1, fmt(b)); upd(n2, t2, r, 2, fmt(w))
        bx, wx = V[key]['YR'], V[key]['YR'] + V[key]['RYR']
        cols = ((6, bx / BU[key] - 1), (7, wx / BU[key] - 1)) + (((8, bx / TG[key] - 1), (9, wx / TG[key] - 1)) if key in TG else ())
        for c, x in cols: txt = fpct(x); upd(n2, t2, r, c, txt, fill_of(txt))
# ================= by month
for name, with_r in (('Commerce KPI by month 1', False), ('Commerce KPI by month 2', True)):
    (nm, sm_), = by(name); t = tab(sm_, name)
    assert norm(t.cell(1, 11).text) == 'Ноя' and norm(t.cell(1, 12).text) == 'Дек' and norm(t.cell(1, 15).text) == '10+2'
    for i, (key, lab) in enumerate(ROWS):
        r = 2 + i; v = V[key]; assert norm(t.cell(r, 0).text) == lab
        add = (lambda x: v['R' + x]) if with_r else (lambda x: 0)
        assert norm(t.cell(r, 11).text) == fmt(v['Nov'] + add('Nov')), (name, lab, t.cell(r, 11).text)     # November (FT) unchanged
        upd(nm, t, r, 12, fmt(v['Dec'] + add('Dec')))
        upd(nm, t, r, 15, norm(t2.cell(r, 2 if with_r else 1).text))                                    # = 10+2 slide
    for r in range(2, 8):                                                                                # rows add up on screen
        tot = sum(int(norm(t.cell(r, c).text).replace(' ', '')) for c in range(1, 13))
        assert abs(tot - int(norm(t.cell(r, 15).text).replace(' ', ''))) <= 2, (name, r, tot, t.cell(r, 15).text)
# ================= E-com, November on 02.12, December = our usual forecast
(n4, s4), = by('E-com KPI and add-ons 02.12'); t4 = tab(s4, 'E-com KPI and add-ons 02.12')
assert norm(t4.cell(1, 2).text) == 'Ноя на 02.12' and norm(t4.cell(1, 3).text) == 'Дек' and norm(t4.cell(2, 0).text) == 'E-com: основной КПЭ (без М+)' and len(t4.rows) == 11
MP10, FO10, FX10 = 62.40, 131.90, 275.94
MP_M, FO_M, FX_M = 29.5 / 3, (25.24 + 32.27 + 54.18) / 3, (35.68 + 70.90 + 186.58) / 3   # average Aug-Oct (M+ on РН E-com: 25,2 + 4,0 + 0,3)
OC = {'S': 642.24, 'N': 59.36, 'mp': 5.90}
col = {'S': [B10[('ecom', 'S')] - MP10, OC['S'], MST[('ecom', 'S', DEC)]], 'N': [B10[('ecom', 'N')], OC['N'], MST[('ecom', 'N', DEC)]]}
col['K'] = [a + b for a, b in zip(col['S'], col['N'])]
col['mp'] = [MP10, OC['mp'], MP_M]; col['fo'] = [FO10, FO_M, FO_M]; col['fx'] = [FX10, FX_M, FX_M]
col['c1'] = [a + b for a, b in zip(col['K'], col['mp'])]; col['c2'] = [a + b for a, b in zip(col['c1'], col['fo'])]; col['c3'] = [a + b for a, b in zip(col['c2'], col['fx'])]
W = [col[k] for k in ('K', 'S', 'N', 'mp', 'c1', 'fo', 'c2', 'fx', 'c3')]
yr = [sum(a) for a in W]
for i, a in enumerate(W):
    r = 2 + i; add = i in (3, 5, 7)
    for c in (1, 2): assert norm(t4.cell(r, c).text) == fmt(a[c - 1], sign=add), (i, c, t4.cell(r, c).text, a[c - 1])   # 10M, Nov unchanged
    upd(n4, t4, r, 3, fmt(a[2], sign=add)); upd(n4, t4, r, 4, fmt(yr[i], sign=add))
for i in (0, 4, 6, 8): txt = fpct(yr[i] / 6100 - 1); upd(n4, t4, 2 + i, 7, txt, fill_of(txt))
txt = fpct(yr[1] / 4831 - 1); upd(n4, t4, 3, 7, txt, fill_of(txt))
for i in (3, 5, 7): upd(n4, t4, 2 + i, 8, fpct(yr[i] / yr[0]))
for i in (4, 6, 8): upd(n4, t4, 2 + i, 8, fpct(yr[i] / yr[0] - 1))
if norm(t4.cell(0, 2).text) in ('Предв. / прогноз для ФТ', 'Предв. / прогноз ФТ'): upd(n4, t4, 0, 2, 'Предв. / прогноз')
tp = title(s4).text_frame.paragraphs[0]
for r_ in tp.runs[1:]: r_._r.getparent().remove(r_._r)
nb = lambda v: fmt(v).replace(' ', ' ')
tp.runs[0].text = f'E-com 10+2, ноябрь по данным на 02.12: КПЭ {nb(yr[0])} млн, с М+ и финтехом – до {nb(yr[8])} млн руб.'
tp.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')
# proofing language: every run
for s in SL:
    for sh in s.shapes:
        tfs = [c.text_frame for r_ in sh.table.rows for c in r_.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for run in pa.runs:
                    if run.text.strip(): run._r.get_or_add_rPr().set('lang', lang(run.text))
p.save(OUT)
for x in log: print(x)
for i, a in enumerate(W): print('E-com 02.12', i, [round(x, 2) for x in a], round(yr[i], 2))
for key in V: print(key, {x: round(y, 2) for x, y in V[key].items() if x in ('Nov', 'Dec', 'YR', 'RYR')})
if len(sys.argv) > 5:
    json.dump({'V': {f'{k}_{g}': v for (k, g), v in V.items()}, 'W': W, 'MST': {f'{k}_{g}_{m}': v for (k, g, m), v in MST.items()},
               'FT': FT, 'MP_M': MP_M, 'FO_M': FO_M, 'FX_M': FX_M}, open(sys.argv[5], 'w'), ensure_ascii=False, indent=1)
print('saved', OUT)
