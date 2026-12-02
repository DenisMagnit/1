"""KPI_Comm 1202: reference row 'Справочно: М+ поставщики (вне общей выручки)' on slides 1, 2 (10M, 10+2) and 6, 7 (monthly).

без не РН AdTech = М+ on our RN ('10 PL' row 15); с не РН AdTech = + М+ on other units' RN ('10 PL' row 82);
column 'с не РН AdTech и поставщиками М+' = the same as 'с не РН'. No BU / target for М+ (BU = 0).
Usage: python3 -I kpi_comm_mplus_row.py SRC.pptx OUT.pptx master.xlsx
"""
import sys, os, re, copy, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oct_data
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, OUT, MASTER = sys.argv[1:4]
S, PL = oct_data.load(MASTER)
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
RK82 = [(x or 0) / 1e6 for x in next(wb['10 PL'].iter_rows(min_row=82, max_row=82, min_col=5, max_col=16, values_only=True))]
OWN = PL[15]['fact']                                                   # М+ поставщики on our RN, Jan-Oct fact + Nov-Dec forecast
assert all(abs(x) < 1e-9 for x in PL[15]['bu']), 'М+ has a BU'
LABEL = 'Справочно: М+ поставщики'
GREY = '7F7F7F'
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
num = lambda v, sep: (f'{round(v):,}'.replace(',', sep) if round(v) else '0')

def set_text(tc, text):
    runs = list(tc.iter(qn('a:r')))
    runs[0].find(qn('a:t')).text = text
    for r in runs[1:]: r.getparent().remove(r)
    runs[0].find(qn('a:rPr')).set('lang', lang(text))

def add_row(gf, template_idx, cells):
    """Copy row template_idx to the end of the table, grey non-bold text, set cell texts {col: text}."""
    tbl = gf.table._tbl
    trs = tbl.findall(qn('a:tr'))
    new = copy.deepcopy(trs[template_idx]); trs[-1].addnext(new)
    for rp in new.iter(qn('a:rPr')):
        rp.set('b', '0')
        fill = rp.find(qn('a:solidFill'))
        if fill is not None:
            for c in list(fill): fill.remove(c)
            fill.append(rp.makeelement(qn('a:srgbClr'), {'val': GREY}))
    tcs = new.findall(qn('a:tc'))
    for c, text in cells.items(): set_text(tcs[c], text)
    gf.height = sum(int(tr.get('h')) for tr in tbl.findall(qn('a:tr')))
    return int(new.get('h'))

p = Presentation(SRC)
# ---------------- slides 1-2: columns 0 label, 1 без, 2 с, 3 с не РН и М+, 4 BU, 5 таргет, 7-10 отклонения
for si, n in ((0, 10), (1, 12)):
    gf = [sh for sh in p.slides[si].shapes if sh.has_table][0]; t = gf.table
    labels = [t.cell(r, 0).text.strip('  ') for r in range(len(t.rows))]
    assert LABEL not in labels, 'row already there'
    ti = 10; assert labels[ti] == 'Не поставщики' and labels[ti - 2] == 'Instore digital', labels
    assert all(t.cell(ti, c).text == '-' for c in (4, 5, 7, 8, 9, 10)), [t.cell(ti, c).text for c in range(11)]
    sep = ' ' if ' ' in t.cell(2, 1).text else ' '
    own, other = sum(OWN[:n]), sum(RK82[:n])
    add_row(gf, ti, {0: LABEL, 1: num(own, sep), 2: num(own + other, sep), 3: num(own + other, sep)})
    print(si + 1, LABEL, num(own, ' '), num(own + other, ' '))
# ---------------- slides 6-7: 0 label, 1-12 months, 13 spacer, 14 10М, 15 10+2, 16 10+2 с не РН и М+
for si, with_r in ((5, False), (6, True)):
    sl = p.slides[si]
    gf = [sh for sh in sl.shapes if sh.has_table][0]; t = gf.table
    labels = [t.cell(r, 0).text.strip('  ') for r in range(len(t.rows))]
    assert LABEL not in labels and labels[10] == 'Не поставщики' and t.cell(1, 16).text.startswith('10+2 с не РН'), labels
    m = [OWN[i] + (RK82[i] if with_r else 0) for i in range(12)]
    cells = {0: LABEL, **{i + 1: num(m[i], ' ') for i in range(12)}, 14: num(sum(m[:10]), ' '), 15: num(sum(m), ' '),
             16: num(sum(OWN) + sum(RK82), ' ')}
    h = add_row(gf, 10, cells)
    note = [sh for sh in sl.shapes if sh.name == 'Примечания'][0]
    note.top = note.top + h
    print(si + 1, [cells[k] for k in sorted(cells)][1:])
# proofing language of the new rows already set per run; save
p.save(OUT)
print('saved', OUT)
