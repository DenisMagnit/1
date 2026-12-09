"""KPI_Comm (user's version of 10.12): slide 5 (E-com steps) - November by the reconciliation of 09.12 instead of 02.12.

November: E-com by РН from the preliminary bonus report (12.09_Сводный, sheet 'ПБО_Ноя': suppliers / non-suppliers by column
'Направление'), as on slide 3. M+ on РН E-com cannot be singled out in the report - kept as on 02.12 (5,9: СУВД rows with
direction М+ in the register + register М+), so the KPI = E-com − M+. Fintech for November - forecast, as before (not in the
report). December and 10M unchanged (December = FT). Deviation colours - the deck's scheme of 10.12.
Usage: python3 -I kpi_comm_s5_pbo.py DECK.pptx oc_0912.xlsx E-Com_FC.xlsx OUT.pptx
"""
import sys, re, openpyxl
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, OC, FC, OUT = sys.argv[1:5]
DEC = 11
wb = openpyxl.load_workbook(OC, read_only=True, data_only=True)
PBO = [r for r in wb['ПБО_Ноя'].iter_rows(min_row=3, values_only=True) if isinstance(r[4], (int, float)) and r[3]]
assert abs(sum(r[4] for r in PBO) / 1e6 - 1442.82) < 0.01
E = {g: sum(r[4] for r in PBO if str(r[7]).startswith('E-Commerce') and r[6] == f) / 1e6 for g, f in (('S', 'Поставщики'), ('N', 'Не поставщики'))}
assert abs(E['S'] + E['N'] - 649.19) < 0.01, E
ft = openpyxl.load_workbook(FC, data_only=True)['E-COM']
FT = {ft.cell(r, 2).value: [ft.cell(r, c).value for c in range(3, 15)] for r in range(4, 7)}
MP_NOV = 5.90                                                       # M+ on РН E-com, November, data of 02.12 (kpi_comm_oc_1202.py)
FO_NOV = (25.24 + 32.27 + 54.18) / 3                                # fintech, November forecast (average Aug-Oct)
K10 = {'S': 3316.37 - 62.40, 'N': 566.06}
W = {'S': [K10['S'], E['S'] - MP_NOV, FT['Поставщики'][DEC]], 'N': [K10['N'], E['N'], FT['Не поставщики'][DEC]]}
W['K'] = [a + b for a, b in zip(W['S'], W['N'])]
W['mp'] = [62.40, MP_NOV, None]; W['fo'] = [131.90, FO_NOV, None]
W['c1'] = [a + (b or 0) for a, b in zip(W['K'], W['mp'])]; W['c2'] = [a + (b or 0) for a, b in zip(W['c1'], W['fo'])]
ROWS = [W[k] for k in ('K', 'S', 'N', 'mp', 'c1', 'fo', 'c2')]
yr = [sum(x or 0 for x in a) for a in ROWS]

lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace(' ', ' ').strip()
def fmt(v, sign=False, nb=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)                   # half up
    s = f'{abs(n):,}'.replace(',', ' ' if nb else ' '); s = ('-' + s) if n < 0 else s
    return ('+' + s) if sign and n > 0 else s
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):                                                      # scheme of 10.12 (kpi_comm_recolor.py)
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
log = []
def put(cell, text, fill=None):
    was = norm(cell.text)
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
    if fill:
        f = cell._tc.find(qn('a:tcPr')).find(qn('a:solidFill')); assert f is not None; f[0].set('val', fill)
    if was != norm(text): log.append((was, norm(text)))

p = Presentation(DECK)
s = p.slides[4]
t = [sh for sh in s.shapes if sh.has_table and sh.name == 'E-com KPI and add-ons 02.12'][0].table
LAB = ['E-com: основной КПЭ (без М+ и финтех)', 'Поставщики', 'Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
       '+ Финтех подтверждённый в выручке', 'E-com с М+ и финтехом']
assert [norm(t.cell(r, 0).text) for r in range(2, 9)] == LAB and norm(t.cell(1, 2).text) == 'Ноя на 02.12'
for i, a in enumerate(ROWS):
    r = 2 + i; add = i in (3, 5)
    assert norm(t.cell(r, 1).text) == fmt(a[0], sign=add), (LAB[i], t.cell(r, 1).text)                          # 10M unchanged
    assert norm(t.cell(r, 3).text) == ('В не поставщиках' if a[2] is None else fmt(a[2], sign=add)), (LAB[i], t.cell(r, 3).text)   # Dec unchanged
    put(t.cell(r, 2), fmt(a[1], sign=add)); put(t.cell(r, 4), fmt(yr[i], sign=add))
for i in (0, 4, 6): x = yr[i] / 6100 - 1; put(t.cell(2 + i, 7), fpct(x), colour(x))
x = yr[1] / 4831 - 1; put(t.cell(3, 7), fpct(x), colour(x))
for i in (3, 5): put(t.cell(2 + i, 8), fpct(yr[i] / yr[0]))
for i in (4, 6): put(t.cell(2 + i, 8), fpct(yr[i] / yr[0] - 1))
put(t.cell(1, 2), 'Ноя, сверка 09.12')
tp = [sh for sh in s.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0].text_frame.paragraphs[0]
for r_ in tp.runs[1:]: r_._r.getparent().remove(r_._r)
nb = lambda v: fmt(v, nb=True)
tp.runs[0].text = f'E-com 10+2, ноябрь по сверке на 09.12: КПЭ {nb(yr[0])} млн, с М+ и финтехом – до {nb(yr[6])} млн руб.'
tp.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')
p.save(OUT)
for x in log: print(x)
for i, a in enumerate(ROWS): print(f'{LAB[i]:40}', [None if v is None else round(v, 2) for v in a], round(yr[i], 2))
print('saved', OUT)
