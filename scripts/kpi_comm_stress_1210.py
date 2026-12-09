"""KPI_Comm 1209 -> 1210: forecasts by slide (user, 10.12).

Slides 1-2 and 6-7 (KPI metrics, 10M / 10+2 / by month): the master Master_AT_Oct_vF_Stress (lower Nov-Dec forecast;
  its 10M fact also has the colleagues' split of 1С «М+», +10,0 to non-suppliers Jun-Oct). Total rows = master segments − M+,
  РН E-com forecast = APP (non-suppliers - segments), non-RN AdTech - master risk rows; directions' fact (export) unchanged.
Slides 3-5 (operational: November by the reconciliation, December СУВД + РР, E-com steps): the forecast given to FT -
  E-com from E-Com_FC_102_1113, the rest from the master as it was (Master_AT_Oct_vF_upd). Slide 3 already is on it.
  Slide 5: December = FT, M+ and fintech rows in December 'В не поставщиках' (user's wording, 03.12).
Usage: python3 -I kpi_comm_stress_1210.py DECK_1209.pptx STRESS.xlsx UPD.xlsx E-Com_FC.xlsx OUT.pptx
"""
import sys, re, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, STRESS, UPD, FC, OUT = sys.argv[1:6]
NOV, DEC = 10, 11
SEG = ['Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
       'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент']
ES, EN, NS, NN = SEG[0:2], SEG[2:4], SEG[4:6], SEG[6:8]
def load(path):
    """Rows by label (row numbers differ between versions: Instore digital_2.0 merged in the newer ones)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rev, risk = {}, {}
    for r in wb['10 PL'].iter_rows(min_row=4, max_row=90, max_col=16, values_only=True):
        v = [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[4:16]]
        if r[0] == 'Revenue' and r[1] == 'Выручка': rev[r[3]] = v
        elif r[1] == 'Gross Revenue': rev['Gross'] = v
        elif r[0] == 'Риск' and r[1] == 'Выручка': risk[r[3]] = v
    sd = {r[0]: [x or 0 for x in r[19:31]] for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=21, max_col=31, values_only=True)}
    bu10 = {r[0]: r[5] or 0 for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=21, max_col=14, values_only=True)}
    buy = {r[0]: r[13] or 0 for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=21, max_col=14, values_only=True)}
    sg = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=59, max_row=67, max_col=14, values_only=True)}
    s = lambda D, ks, m: sum(D[k][m] for k in ks)
    M = {}
    for m in range(12):
        M[('total', 'S', m)] = s(sd, ES + NS, m) - rev['М+ поставщики'][m]; M[('total', 'N', m)] = s(sd, EN + NN, m)
        M[('Rtotal', 'S', m)] = s(sg, ES + NS, m) - risk['М+'][m]; M[('Rtotal', 'N', m)] = s(sg, EN + NN, m)
        assert abs(M[('total', 'S', m)] + M[('total', 'N', m)] - (rev['Gross'][m] - rev['М+ поставщики'][m])) < 0.01, (path, m)
        assert abs(s(sg, EN, m)) < 1e-9
        M[('ecom', 'N', m)] = s(sd, EN, m); M[('ecom', 'S', m)] = rev['APP'][m] - M[('ecom', 'N', m)]
        M[('Recom', 'S', m)] = risk['APP'][m]; M[('Recom', 'N', m)] = 0.0
    M['other_fc'] = [rev['Instore digital'][m] + rev.get('Instore digital_2.0', [0] * 12)[m] for m in (NOV, DEC)] + \
                    [rev[k][m] for k in ('DMP+ Analitycs', 'DMP+Online') for m in (NOV, DEC)] + \
                    [risk['Instore digital'][m] + risk.get('Instore digital_2.0', [0] * 12)[m] for m in (NOV, DEC)] + \
                    [risk[k][m] for k in ('DMP+ Analitycs', 'DMP+Online') for m in (NOV, DEC)]
    M['bu10'] = {'S': sum(bu10[k] for k in ES + NS), 'N': sum(bu10[k] for k in EN + NN)}
    M['buy'] = {('total', 'S'): sum(buy[k] for k in ES + NS), ('total', 'N'): sum(buy[k] for k in EN + NN),
                ('ecom', 'S'): sum(buy[k] for k in ES), ('ecom', 'N'): sum(buy[k] for k in EN)}
    M['mplus'] = rev['М+ поставщики']
    return M
ST, UP = load(STRESS), load(UPD)
assert all(abs(a - b) < 0.01 for a, b in zip(ST['other_fc'], UP['other_fc'])), 'Instore / DMP / Online forecast changed'
ft = openpyxl.load_workbook(FC, data_only=True)['E-COM']
FT = {ft.cell(r, 2).value: [ft.cell(r, c).value for c in range(3, 15)] for r in range(4, 7)}
E10 = {'S': 3316.37, 'N': 566.06}                                    # РН E-com 10M from the revenue export (slide 1)

def series(M, k, g, ecom_nov_ft=False):
    """12 months: total - master all months; ecom - forecast months only (fact months: export, not touched)."""
    if k == 'total':
        v = [M[('total', g, m)] for m in range(12)]
        if ecom_nov_ft: v[NOV] += FT['Поставщики' if g == 'S' else 'Не поставщики'][NOV] - M[('ecom', g, NOV)]
        return v
    if k == 'ecom':
        v = [None] * 10 + [M[('ecom', g, NOV)], M[('ecom', g, DEC)]]
        if ecom_nov_ft: v[NOV] = FT['Поставщики' if g == 'S' else 'Не поставщики'][NOV]
        return v
    return [M[(k, g, m)] for m in range(12)]
def tot(M, k, g, ft_nov=False):
    """10M, 10+2 without / with non-RN AdTech, monthly without / with."""
    b = series(M, k, g, ft_nov); rk = 'R' + k
    r = [M[(rk, g, m)] for m in range(12)]
    b10 = sum(b[:10]) if k == 'total' else E10[g]
    r10 = sum(r[:10])
    yr = b10 + b[NOV] + b[DEC]
    return {'b10': b10, 'w10': b10 + r10, 'yr': yr, 'wyr': yr + sum(r), 'b': b, 'w': [None if x is None else x + y for x, y in zip(b, r)]}
def both(M, ft_nov=False):
    out = {}
    for k in ('total', 'ecom'):
        for g in 'SN': out[(k, g)] = tot(M, k, g, ft_nov)
        out[(k, 'T')] = {x: (out[(k, 'S')][x] + out[(k, 'N')][x]) if not isinstance(out[(k, 'S')][x], list) else
                         [None if a is None else a + b for a, b in zip(out[(k, 'S')][x], out[(k, 'N')][x])] for x in out[(k, 'S')]}
    return out
OLD, NEW = both(UP, ft_nov=True), both(ST)                          # OLD reproduces the deck 1209 (Nov E-com = FT, Dec = master)

# ---------------- pptx helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace(' ', ' ').strip()
def fmt(v, sign=False, nb=False):
    n = round(v); s = f'{abs(n):,}'.replace(',', ' ' if nb else ' ')
    s = ('-' + s) if n < 0 else s
    return ('+' + s) if sign and n > 0 else s
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def fill_of(txt): n = int(txt.replace('%', '').replace('+', '')); return 'CCFFCC' if n > 5 else ('FFEB9C' if n >= -5 else 'FFC7CE')
log = []
def put(cell, text, fill=None, sn=None):
    was = norm(cell.text)
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old_ = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))][0]
        el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', fill)
        old_.addprevious(el); pr.remove(old_)
    if was != norm(text): log.append((sn, was, norm(text)))
def put_hdr(cell, main, sub):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    small = [r for r in runs if r.font.size and r.font.size < runs[0].font.size][0]
    runs[0].text = main; small.text = sub
    for r in runs[1:]:
        if r is not small: r._r.getparent().remove(r._r)
    for r in (runs[0], small): r._r.get_or_add_rPr().set('lang', lang(r.text))
num_ = lambda s: int(norm(s).replace(' ', '').replace('+', ''))
close = lambda cell, v: abs(num_(cell.text) - v) <= 0.51                       # old value on the slide (0.5 rounding cases kept as shown)
def table(s): return [sh for sh in s.shapes if sh.has_table][0].table
def title(s): return [sh for sh in s.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0]
def set_title(s, text):
    pr = title(s).text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text; pr.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')

p = Presentation(DECK)
SL = list(p.slides); assert len(SL) == 7
ROWS = [(('total', 'T'), 'Общая выручка (без М+)'), (('total', 'S'), 'Поставщики'), (('total', 'N'), 'Не поставщики'),
        (('ecom', 'T'), 'РН E-com'), (('ecom', 'S'), 'Поставщики'), (('ecom', 'N'), 'Не поставщики')]
# ================= slide 1 (10M): total rows - fact of the stress master
t1 = table(SL[0])
TG10 = {'S': 5809.2, 'N': 932.3}                                     # targets Jan-Oct ('2026 Plan AdTech'), as on the slide
for i, (key, lab) in enumerate(ROWS[:3]):
    r = 2 + i; g = key[1]; assert norm(t1.cell(r, 0).text) == lab
    o, n = OLD[key], NEW[key]
    assert norm(t1.cell(r, 1).text) == fmt(o['b10']) and norm(t1.cell(r, 2).text) == fmt(o['w10']), (lab, t1.cell(r, 1).text, o['b10'])
    bu = UP['bu10']['S'] + UP['bu10']['N'] if g == 'T' else UP['bu10'][g]; tg = TG10['S'] + TG10['N'] if g == 'T' else TG10[g]
    assert norm(t1.cell(r, 3).text) == fmt(bu) and norm(t1.cell(r, 4).text) == fmt(tg)
    put(t1.cell(r, 1), fmt(n['b10']), sn=1); put(t1.cell(r, 2), fmt(n['w10']), sn=1)
    for c, x in ((6, n['b10'] / bu - 1), (7, n['w10'] / bu - 1), (8, n['b10'] / tg - 1), (9, n['w10'] / tg - 1)):
        txt = fpct(x); put(t1.cell(r, c), txt, fill_of(txt), sn=1)
# ================= slide 2 (10+2)
t2 = table(SL[1])
TGY = {('total', 'T'): 9770.0, ('total', 'S'): 8470.0, ('total', 'N'): 1300.0, ('ecom', 'S'): 4831.0}
BUY = dict(UP['buy']); BUY[('total', 'T')] = BUY[('total', 'S')] + BUY[('total', 'N')]
BUY[('ecom', 'T')] = BUY[('ecom', 'S')] + BUY[('ecom', 'N')]
for i, (key, lab) in enumerate(ROWS):
    r = 2 + i; assert norm(t2.cell(r, 0).text) == lab
    o, n = OLD[key], NEW[key]
    assert close(t2.cell(r, 1), o['yr']) and close(t2.cell(r, 2), o['wyr']), (lab, t2.cell(r, 1).text, o['yr'], t2.cell(r, 2).text, o['wyr'])
    assert norm(t2.cell(r, 3).text) == fmt(BUY[key])
    put(t2.cell(r, 1), fmt(n['yr']), sn=2); put(t2.cell(r, 2), fmt(n['wyr']), sn=2)
    cols = [(6, n['yr'] / BUY[key] - 1), (7, n['wyr'] / BUY[key] - 1)]
    if key in TGY: cols += [(8, n['yr'] / TGY[key] - 1), (9, n['wyr'] / TGY[key] - 1)]
    for c, x in cols: txt = fpct(x); put(t2.cell(r, c), txt, fill_of(txt), sn=2)
assert norm(t2.cell(0, 1).text) == 'Факт + прогноз (ноябрь Еком = как отдали ФТ)'
put_hdr_plain = lambda cell, text: put(cell, text, sn=2)
put_hdr_plain(t2.cell(0, 1), 'Факт + прогноз')
# ================= slides 6-7 (by month)
for si, with_r in ((5, False), (6, True)):
    t = table(SL[si])
    assert [norm(t.cell(1, c).text) for c in (11, 12, 14, 15)] == ['Ноя', 'Дек', '10М', '10+2']
    for i, (key, lab) in enumerate(ROWS):
        r = 2 + i; assert norm(t.cell(r, 0).text) == lab
        o, n = OLD[key], NEW[key]; ser = 'w' if with_r else 'b'
        months = range(12) if key[0] == 'total' else (NOV, DEC)
        for m in months:
            assert close(t.cell(r, 1 + m), o[ser][m]), (si + 1, lab, m, t.cell(r, 1 + m).text, o[ser][m])
            put(t.cell(r, 1 + m), fmt(n[ser][m]), sn=si + 1)
        put(t.cell(r, 14), norm(t1.cell(r, 2 if with_r else 1).text), sn=si + 1)
        put(t.cell(r, 15), norm(t2.cell(r, 2 if with_r else 1).text), sn=si + 1)
# ================= slide 4 (December operational): forecast given to FT
t4 = table(SL[3])
assert norm(t4.cell(0, 0).text) == 'Декабрь 2026, млн руб.'
FCD = {('E-com', 'S'): FT['Поставщики'][DEC], ('E-com', 'N'): FT['Не поставщики'][DEC],
       ('AdTech', 'S'): UP[('total', 'S', DEC)] - UP[('ecom', 'S', DEC)], ('AdTech', 'N'): UP[('total', 'N', DEC)] - UP[('ecom', 'N', DEC)],
       ('М+', 'S'): UP['mplus'][DEC], ('М+', 'N'): 0.0}
R4 = {1: (('E-com', 'AdTech'), 'SN'), 2: (('E-com', 'AdTech'), 'S'), 3: (('E-com', 'AdTech'), 'N'), 4: (('E-com',), 'SN'), 5: (('E-com',), 'S'),
      6: (('E-com',), 'N'), 7: (('AdTech',), 'SN'), 8: (('AdTech',), 'S'), 9: (('AdTech',), 'N'), 10: (('М+',), 'SN')}
for r, (gs, fs) in R4.items():
    fc = sum(FCD[(g, f)] for g in gs for f in fs)
    put(t4.cell(r, 1), fmt(fc, nb=True), sn=4)
DEC_FACT = {1: 376.50, 2: 341.97, 3: 34.54, 4: 191.52, 5: 183.69, 6: 7.83, 7: 184.98, 8: 158.27, 9: 26.71, 10: 22.55}   # kpi_comm_oc_0912.py, 0.01
for r, (gs, fs) in R4.items():
    fc = sum(FCD[(g, f)] for g in gs for f in fs); fa = DEC_FACT[r]
    assert close(t4.cell(r, 4), fa), (r, t4.cell(r, 4).text, fa)
    put(t4.cell(r, 5), f'{round(fa / fc * 100)}%', sn=4)
    d = fa - fc; put(t4.cell(r, 6), ('+' if round(d) > 0 else '') + fmt(d, nb=True), sn=4)
put_hdr(t4.cell(0, 1), 'Прогноз ', '(отдали ФТ, вкл М+ и ФинТех)')
fc_tot = sum(FCD[(g, f)] for g in ('E-com', 'AdTech') for f in 'SN')
tt = title(SL[3]).text_frame.text
set_title(SL[3], re.sub(r'= \d+% прогноза', f'= {round(DEC_FACT[1] / fc_tot * 100)}% прогноза', tt))
# ================= slide 5 (E-com steps): December = FT
t5 = table(SL[4])
LAB5 = ['E-com: основной КПЭ (без М+ и финтех)', 'Поставщики', 'Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
        '+ Финтех подтверждённый в выручке', 'E-com с М+ и финтехом']
assert [norm(t5.cell(r, 0).text) for r in range(2, 9)] == LAB5 and len(t5.rows) == 9
K10 = {'S': E10['S'] - 62.40, 'N': E10['N']}
W = {'S': [K10['S'], 642.24, FT['Поставщики'][DEC]], 'N': [K10['N'], 59.36, FT['Не поставщики'][DEC]]}
W['K'] = [a + b for a, b in zip(W['S'], W['N'])]
W['mp'] = [62.40, 5.90, None]; W['fo'] = [131.90, (25.24 + 32.27 + 54.18) / 3, None]
W['c1'] = [a + (b or 0) for a, b in zip(W['K'], W['mp'])]; W['c2'] = [a + (b or 0) for a, b in zip(W['c1'], W['fo'])]
rows5 = [W[k] for k in ('K', 'S', 'N', 'mp', 'c1', 'fo', 'c2')]
yr = [sum(x or 0 for x in a) for a in rows5]
for i, a in enumerate(rows5):
    r = 2 + i; add = i in (3, 5)
    for c in (1, 2): assert norm(t5.cell(r, c).text) == fmt(a[c - 1], sign=add), (LAB5[i], c, t5.cell(r, c).text)
    put(t5.cell(r, 3), 'В не поставщиках' if a[2] is None else fmt(a[2], sign=add), sn=5)
    put(t5.cell(r, 4), fmt(yr[i], sign=add), sn=5)
for i in (0, 4, 6): txt = fpct(yr[i] / 6100 - 1); put(t5.cell(2 + i, 7), txt, fill_of(txt), sn=5)
txt = fpct(yr[1] / 4831 - 1); put(t5.cell(3, 7), txt, fill_of(txt), sn=5)
for i in (3, 5): put(t5.cell(2 + i, 8), fpct(yr[i] / yr[0]), sn=5)
for i in (4, 6): put(t5.cell(2 + i, 8), fpct(yr[i] / yr[0] - 1), sn=5)
assert norm(t5.cell(0, 2).text) == 'Предв. / прогноз'; put(t5.cell(0, 2), 'Предв. / прогноз для ФТ', sn=5)
nb = lambda v: fmt(v, nb=True)
set_title(SL[4], f'E-com 10+2, ноябрь по данным на 02.12: КПЭ {nb(yr[0])} млн, с М+ и финтехом – до {nb(yr[6])} млн руб.')
# proofing language
for s in SL:
    for sh in s.shapes:
        tfs = [c.text_frame for r_ in sh.table.rows for c in r_.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for run in pa.runs:
                    if run.text.strip(): run._r.get_or_add_rPr().set('lang', lang(run.text))
p.save(OUT)
for x in log: print(x)
for key in OLD: print(key, 'OLD 10M/10+2', round(OLD[key]['b10'], 2), round(OLD[key]['yr'], 2), '| NEW', round(NEW[key]['b10'], 2), round(NEW[key]['yr'], 2), round(NEW[key]['wyr'], 2))
print('Dec FT forecast', {k: round(v, 2) for k, v in FCD.items()}, 'slide 5 10+2', [round(x, 2) for x in yr])
print('saved', OUT)
