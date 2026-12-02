"""KPI_Comm 1202: E-com slide 4 numbers from the user's KPI_Comm_102_1201_v2 (raw amounts from colleagues:
М+ 62, fintech in PL 132, fintech excluded 276 for 10M); slide 5 gets the same 10M column, Nov / Dec unchanged.

10+2 = 10M + Nov + Dec for add / KPI rows; running totals = previous total + add row (as on the user's slide 4).
Usage: python3 -I kpi_comm_ecom_v2_numbers.py SRC.pptx V2.pptx OUT.pptx
"""
import sys, re
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, V2, OUT = sys.argv[1:4]
TG_E = 6100
norm = lambda s: s.replace(' ', ' ').strip()
toint = lambda s: int(norm(s).replace(' ', '').replace('+', ''))
fmt = lambda v: f'{v:,}'.replace(',', ' ')
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def pct(a, b):
    n = round((a / b - 1) * 100)
    return ('0%' if n == 0 else f'{n:+d}%'), ('CCFFCC' if n > 5 else 'FFEB9C' if n >= -5 else 'FFC7CE')
def put(cell, text, fill=None):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.find(qn('a:rPr')).set('lang', lang(text))
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))][0]
        new = etree.Element(qn('a:solidFill')); etree.SubElement(new, qn('a:srgbClr')).set('val', fill)
        old.addprevious(new); pr.remove(old)
def ecom_table(prs, name):
    s = [x for x in prs.slides if any(sh.name == name for sh in x.shapes)][0]
    return s, [sh for sh in s.shapes if sh.name == name][0].table
def set_title(s, text):
    for sh in s.shapes:
        if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5:
            pr = sh.text_frame.paragraphs[0]
            for r in pr.runs[1:]: r._r.getparent().remove(r._r)
            pr.runs[0].text = text; pr.runs[0]._r.find(qn('a:rPr')).set('lang', 'ru-RU'); return
LAB = ['E-com: основной КПЭ (без М+)', 'Поставщики', 'Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
       '+ Финтех подтверждённый (в выручке)', 'E-com с М+ и финтехом', '+ Финтех исключённый (риск зачёта Мпэй)', 'E-com со всем финтехом']

p, v2 = Presentation(SRC), Presentation(V2)
s4, t4 = ecom_table(p, 'E-com KPI and add-ons'); sv, tv = ecom_table(v2, 'E-com KPI and add-ons')
assert [norm(t4.cell(r, 0).text) for r in range(2, 11)] == LAB == [norm(tv.cell(r, 0).text) for r in range(2, 11)]
# ---------------- slide 4: all numbers from v2
chg = []
for r in range(2, 11):
    for c in (1, 2, 3, 4, 6, 7, 8):
        a, b = norm(t4.cell(r, c).text), norm(tv.cell(r, c).text)
        if re.fullmatch(r'[+\-]?\d[\d ]*', b): b = ('+' if b.startswith('+') else '') + fmt(toint(b))   # '3254' -> '3 254'
        if a != b:
            fill = pct(toint(norm(tv.cell(r, 4).text)), toint(norm(tv.cell(r, 6).text)))[1] if c == 7 and b.endswith('%') else None
            put(t4.cell(r, c), b, fill); chg.append((LAB[r - 2], c, a, b))
# v2 arithmetic checks: rows add up, running totals = previous total + add row
g = lambda t, r, c: toint(t.cell(r, c).text)
for r in (2, 3, 4, 5, 7, 9): assert g(t4, r, 1) + g(t4, r, 2) + g(t4, r, 3) == g(t4, r, 4), LAB[r - 2]
for rc, ra, rp in ((6, 5, 2), (8, 7, 6), (10, 9, 8)):
    for c in (1, 2, 3, 4):
        d = g(t4, rc, c) - g(t4, rp, c) - g(t4, ra, c)
        assert abs(d) <= 1, (LAB[rc - 2], c, d)
        if d: print('rounding in v2:', LAB[rc - 2], 'col', c, f'{g(t4, rc, c)} vs {g(t4, rp, c)} + {g(t4, ra, c)}')
assert g(t4, 3, 1) + g(t4, 4, 1) == g(t4, 2, 1)
set_title(s4, ''.join(r.text for r in [x for x in sv.shapes if x.is_placeholder and x.has_text_frame and len(x.text_frame.text) > 5][0].text_frame.paragraphs[0].runs))
# recompute the % columns of slide 4 from its numbers (v2 kept some percentages from the old numbers)
def fix_pct(t, r, c, text, fill=None):
    if norm(t.cell(r, c).text) != text:
        print('slide 4 % fixed:', LAB[r - 2], 'col', c, norm(t.cell(r, c).text), '->', text); put(t.cell(r, c), text, fill)
k2 = g(t4, 2, 4)
for r in (2, 6, 8, 10): fix_pct(t4, r, 7, *pct(g(t4, r, 4), TG_E))
fix_pct(t4, 3, 7, *pct(g(t4, 3, 4), g(t4, 3, 6)))
for r in (5, 7, 9): n = round(g(t4, r, 4) / k2 * 100); fix_pct(t4, r, 8, f'{n:+d}%' if n else '0%')
for r in (6, 8, 10): n = round((g(t4, r, 4) / k2 - 1) * 100); fix_pct(t4, r, 8, f'{n:+d}%' if n else '0%')
for x in chg: print('slide 4', x)
# ---------------- slide 5: same 10M column, Nov / Dec as they are
s5, t5 = ecom_table(p, 'E-com KPI and add-ons 02.12')
assert [norm(t5.cell(r, 0).text) for r in range(2, 11)] == LAB
for r in range(2, 11):
    put(t5.cell(r, 1), t4.cell(r, 1).text.replace(' ', ' '))
val = {r: [g(t5, r, c) for c in (1, 2, 3)] for r in range(2, 11)}
tot = {}
for r in (2, 3, 4, 5, 7, 9): tot[r] = sum(val[r])
tot[6] = tot[2] + tot[5]; tot[8] = tot[6] + tot[7]; tot[10] = tot[8] + tot[9]
for r in range(2, 11):
    sign = '+' if r in (5, 7, 9) else ''
    put(t5.cell(r, 4), sign + fmt(tot[r]))
for r in (2, 6, 8, 10): put(t5.cell(r, 7), *pct(tot[r], TG_E))
put(t5.cell(3, 7), *pct(tot[3], toint(t5.cell(3, 6).text)))
for r in (5, 7, 9): n = round(tot[r] / tot[2] * 100); put(t5.cell(r, 8), f'{n:+d}%' if n else '0%')
for r in (6, 8, 10): n = round((tot[r] / tot[2] - 1) * 100); put(t5.cell(r, 8), f'{n:+d}%' if n else '0%')
nb = lambda v: fmt(v).replace(' ', ' ')
set_title(s5, f'E-com 10+2, ноябрь по данным на 02.12: КПЭ {nb(tot[2])} млн, с М+ и финтехом – до {nb(tot[10])} млн руб.')
for r in range(2, 11): print('slide 5', LAB[r - 2], [t5.cell(r, c).text for c in (1, 2, 3, 4, 6, 7, 8)])
p.save(OUT); print('saved', OUT)
