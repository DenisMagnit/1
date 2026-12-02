"""KPI_Comm 1202, slide 3: October fact of the non-E-com row = total − E-com (master, 771) instead of the manual 445;
row label 'Не E-com (Instore, DMP)' -> 'Не E-com' (the row holds the whole non-E-com part, incl. Other, POSM, packages).
Usage: python3 -I kpi_comm_s3_oct_fix.py SRC.pptx OUT.pptx master.xlsx
"""
import sys, os, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oct_data
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, OUT, MASTER = sys.argv[1:4]
S, PL = oct_data.load(MASTER)
OCT = 9
total = PL[16]['fact'][OCT] - PL[15]['fact'][OCT]; ecom = S[10]['fact'][OCT]; non = total - ecom
parts = {'Instore digital': PL[10]['fact'][OCT] + PL[11]['fact'][OCT], 'Online+DMP': PL[9]['fact'][OCT], 'DMP': PL[8]['fact'][OCT],
         'Other': PL[13]['fact'][OCT], 'пакеты': PL[14]['fact'][OCT], 'POSM': PL[12]['fact'][OCT], 'MIP + Magnit Market': PL[6]['fact'][OCT] + PL[7]['fact'][OCT]}
assert abs(sum(parts.values()) - non) < 0.05, (sum(parts.values()), non)
num = lambda v: f'{round(v):,}'.replace(',', ' ')
norm = lambda s: s.replace(' ', ' ').strip()
p = Presentation(SRC)
t = [sh for sh in p.slides[2].shapes if sh.has_table][0].table
labels = [norm(t.cell(r, 0).text) for r in range(len(t.rows))]
ri = labels.index('Не E-com (Instore, DMP)')
assert norm(t.cell(0, 7).text).startswith('Справочно') and norm(t.cell(ri, 7).text) == '445', (t.cell(0, 7).text, t.cell(ri, 7).text)
def put(cell, text):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.find(qn('a:rPr')).set('lang', 'ru-RU' if re.search('[А-Яа-яЁё]', text) else 'en-US')
put(t.cell(ri, 0), 'Не E-com'); put(t.cell(ri, 7), num(non))
# October column now adds up: total = E-com + non-E-com, and each group = suppliers + non-suppliers
v = lambda r: int(norm(t.cell(r, 7).text).replace(' ', ''))
L = [norm(t.cell(r, 0).text) for r in range(len(t.rows))]
i_tot, i_ec, i_non = L.index('Общая выручка (без М+)'), L.index('E-com'), L.index('Не E-com')
print('Oct:', {L[r]: v(r) for r in range(1, len(t.rows))})
assert abs(v(i_tot) - v(i_ec) - v(i_non)) <= 1
for i in (i_tot, i_ec, i_non): assert abs(v(i) - v(i + 1) - v(i + 2)) <= 1, L[i]
print({k: round(x, 1) for k, x in parts.items()}, 'non-E-com', round(non, 1))
p.save(OUT); print('saved', OUT)
