"""KPI_Comm: slide 5 (E-com steps) - December run-rate × 1,15, as on slide 4 (entries speed up towards the month end).
Run-rate rows (KPI suppliers / non-suppliers, M+ = 0) × 1,15; fintech is a forecast (37,2) - not multiplied. 10+2, deviations, title recomputed.
Usage: python3 -I kpi_comm_s5_rr115.py DECK.pptx OUT.pptx
"""
import sys, re
from pptx import Presentation
from pptx.oxml.ns import qn
IN, OUT = sys.argv[1:3]
RR = {'S': 183.69 * 31 / 9, 'N': 7.83 * 31 / 9}                     # E-com entered on 09.12 × 31/9 (kpi_comm_rr_1210.py)
K = 1.15
FO = (25.24 + 32.27 + 54.18) / 3
W = {'S': [3316.37 - 62.40, 587.54 - 5.90, RR['S'] * K], 'N': [566.06, 61.65, RR['N'] * K]}
W['K'] = [a + b for a, b in zip(W['S'], W['N'])]; W['mp'] = [62.40, 5.90, 0.0]; W['fo'] = [131.90, FO, FO]
W['c1'] = [a + b for a, b in zip(W['K'], W['mp'])]; W['c2'] = [a + b for a, b in zip(W['c1'], W['fo'])]
ROWS = [W[k] for k in ('K', 'S', 'N', 'mp', 'c1', 'fo', 'c2')]; yr = [sum(a) for a in ROWS]
norm = lambda s: s.replace(' ', ' ').strip()
def fmt(v, sign=False, nb=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    t = f'{abs(n):,}'.replace(',', ' ' if nb else ' '); t = ('-' + t) if n < 0 else t
    return ('+' + t) if sign and n > 0 else t
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
def put(cell, text, fill=None):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]; was = norm(cell.text)
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU' if re.search('[А-Яа-яЁё]', text) else 'en-US')
    if fill: cell._tc.find(qn('a:tcPr')).find(qn('a:solidFill'))[0].set('val', fill)
    if was != norm(text): print(was, '->', text)
p = Presentation(IN); s = p.slides[4]; t = [sh for sh in s.shapes if sh.has_table][0].table
assert norm(t.cell(1, 3).text) == 'Дек, ранрейт по 01-09.12'
for i, a in enumerate(ROWS):
    r = 2 + i; add = i in (3, 5)
    assert norm(t.cell(r, 1).text) == fmt(a[0], sign=add) and norm(t.cell(r, 2).text) == fmt(a[1], sign=add)
    put(t.cell(r, 3), fmt(a[2], sign=add) if round(a[2]) else '0'); put(t.cell(r, 4), fmt(yr[i], sign=add))
TG = {0: 6100.0, 1: 4885.34986, 2: 1036.737862, 4: 6100.0, 6: 6100.0}
for i, tg in TG.items(): x = yr[i] / tg - 1; put(t.cell(2 + i, 7), fpct(x), colour(x))
put(t.cell(1, 3), 'Дек, ранрейт по 01-09.12 × 1,15')
tp = [sh for sh in s.shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0].text_frame.paragraphs[0]
for r_ in tp.runs[1:]: r_._r.getparent().remove(r_._r)
tp.runs[0].text = f'E-com 10+2, декабрь по ранрейту: КПЭ {fmt(yr[0], nb=True)} млн, с М+ и финтехом – до {fmt(yr[6], nb=True)} млн руб.'
p.save(OUT); print([round(x, 1) for x in yr])
