"""KPI_Comm E-com slide: target for total E-com revenue (user: 6 100 млн) in the total rows, 10+2 vs target with colour fill.

Usage: python3 -I kpi_comm_ecom_target.py SRC.pptx OUT.pptx 6100
"""
import sys
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, OUT, TG = sys.argv[1], sys.argv[2], float(sys.argv[3])
TOTAL_ROWS = ('E-com: основной КПЭ (без М+)', 'E-com с М+', 'E-com с М+ и финтехом', 'E-com со всем финтехом')
fmt = lambda v: f'{round(v):,}'.replace(',', ' ')
def pct(a, b):
    n = round((a / b - 1) * 100)
    return ('0%' if n == 0 else f'{n:+d}%'), ('CCFFCC' if n > 5 else 'FFEB9C' if n >= -5 else 'FFC7CE')
def put(cell, text, fill=None):
    runs = cell.text_frame.paragraphs[0].runs
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.find(qn('a:rPr')).set('lang', 'en-US')
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))][0]
        new = etree.SubElement(pr, qn('a:solidFill')); etree.SubElement(new, qn('a:srgbClr')).set('val', fill)
        old.addprevious(new); pr.remove(old)

p = Presentation(SRC)
s = [x for x in p.slides if any(sh.name == 'E-com KPI and add-ons' for sh in x.shapes)][0]
t = [sh for sh in s.shapes if sh.name == 'E-com KPI and add-ons'][0].table
assert t.cell(0, 6).text == 'Таргет' and t.cell(1, 4).text == '10+2' and t.cell(1, 7).text == '10+2 vs таргет'
labels = [t.cell(r, 0).text.strip('  ') for r in range(len(t.rows))]
for name in TOTAL_ROWS:
    r = labels.index(name)
    assert t.cell(r, 6).text == '-' and t.cell(r, 7).text == '-', (name, t.cell(r, 6).text, t.cell(r, 7).text)
    v = float(t.cell(r, 4).text.replace(' ', '').replace(' ', ''))
    put(t.cell(r, 6), fmt(TG))
    put(t.cell(r, 7), *pct(v, TG))
    print(f'{name:28} 10+2 {fmt(v):>6}  target {fmt(TG)}  {t.cell(r, 7).text}')
p.save(OUT)
print('saved', OUT)
