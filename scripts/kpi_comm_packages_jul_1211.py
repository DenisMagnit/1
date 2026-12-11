"""KPI_Comm 10+2, slides 6-7 (by month): the Instore packages 95 млн on top go to July (user, 11.12).
Row 'Пакеты': July = 95, other months '-'; Instore digital and 'Общая выручка (без М+)' July + 95.
Columns 10М / 10+2 already include the 95 (kpi_comm_packages_1211.py) - checked, not changed.
Usage: python3 -I kpi_comm_packages_jul_1211.py DECK.pptx OUT.pptx
"""
import sys, re
from pptx import Presentation
from pptx.oxml.ns import qn

IN, OUT = sys.argv[1:3]
PK, JUL = 95, 7                                                        # July = column 7 (Jan = 1)
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace('\xa0', ' ').strip()
num = lambda s: int(norm(s).replace(' ', ''))
fmt = lambda n: f'{n:,}'.replace(',', '\xa0')
def put(cell, text):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    print(norm(cell.text), '->', norm(text))
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
p = Presentation(IN)
for si in (5, 6):
    t = [sh for sh in p.slides[si].shapes if sh.has_table][0].table
    assert norm(t.cell(1, JUL).text) == 'Июл' and [norm(t.cell(1, c).text) for c in (14, 15)] == ['10М', '10+2']
    assert [norm(t.cell(r, 0).text) for r in (2, 8, 11)] == ['Общая выручка (без М+)', 'Instore digital', 'Пакеты']
    assert all(norm(t.cell(11, c).text) == '-' for c in range(1, 13)) and num(t.cell(11, 14).text) == PK == num(t.cell(11, 15).text)
    for r in (2, 8):                                                   # 10М = sum of months + 95 before the move
        assert sum(num(t.cell(r, c).text) for c in range(1, 11)) + PK - num(t.cell(r, 14).text) in (-2, -1, 0, 1, 2), (si, r)
        put(t.cell(r, JUL), fmt(num(t.cell(r, JUL).text) + PK))
    put(t.cell(11, JUL), fmt(PK))
p.save(OUT)
