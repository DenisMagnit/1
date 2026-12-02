"""KPI_Comm 1202: column 'с не РН AdTech и поставщиками М+' on slides 1, 2 (10M, 10+2) and 6, 7 (monthly: 10+2 total).

М+ поставщики = М+ on our RN ('10 PL' row 15) + М+ on other units' RN ('10 PL' row 82, non-RN AdTech); all of it is suppliers.
It changes only 'Общая выручка' and its 'Поставщики' row; other rows = 'с не РН AdTech' (М+ on e-com RN is already in 'РН E-com').
Usage: python3 -I kpi_comm_mplus_col.py SRC.pptx OUT.pptx mon.pkl master.xlsx
"""
import sys, os, re, copy, pickle, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oct_data
from pptx import Presentation
from pptx.util import Emu
from pptx.oxml.ns import qn

SRC, OUT, MON, MASTER = sys.argv[1:5]
D = pickle.load(open(MON, 'rb')); B, R = D['B'], D['R']
S, PL = oct_data.load(MASTER)
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
RK82 = [(x or 0) / 1e6 for x in next(wb['10 PL'].iter_rows(min_row=82, max_row=82, min_col=5, max_col=16, values_only=True))]
MP = [PL[15]['fact'][m] + RK82[m] for m in range(12)]                  # М+ поставщики: our RN + other units' RN
KEYS = [('total', 'T'), ('total', 'S'), ('total', 'N'), ('ecom', 'T'), ('ecom', 'S'), ('ecom', 'N'),
        ('instore', 'T'), ('instore', 'S'), ('instore', 'N'), ('dmp', 'T'), ('online', 'T')]
LABELS = ['Общая выручка (без М+)', 'Поставщики', 'Не поставщики', 'РН E-com', 'Поставщики', 'Не поставщики',
          'Instore digital', 'Поставщики', 'Не поставщики', 'DMP', 'Online+DMP']
def full(key, n):                                                       # с не РН AdTech и поставщиками М+, months [0, n)
    add = sum(MP[:n]) if key in (('total', 'T'), ('total', 'S')) else 0
    return sum(B[key][:n]) + sum(R[key][:n]) + add
num = lambda v, sep: f'{round(v):,}'.replace(',', sep)
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
HDR = 'с не РН AdTech и поставщиками М+'

def set_tc(tc, text, sz=None):
    runs = list(tc.iter(qn('a:r')))
    if not runs:                                                        # empty cell: build a run from endParaRPr
        p = tc.find('.//' + qn('a:p')); end = p.find(qn('a:endParaRPr'))
        r = copy.deepcopy(end) if end is not None else None
        from lxml import etree
        run = etree.SubElement(p, qn('a:r')); rp = etree.SubElement(run, qn('a:rPr'))
        if r is not None:
            for k, v in r.attrib.items(): rp.set(k, v)
            for ch in r: rp.append(copy.deepcopy(ch))
        etree.SubElement(run, qn('a:t'))
        if end is not None: end.addprevious(run)
        runs = [run]
    runs[0].find(qn('a:t')).text = text
    for r_ in runs[1:]: r_.getparent().remove(r_)
    rp = runs[0].find(qn('a:rPr')); rp.set('lang', lang(text))
    if sz: rp.set('sz', str(sz))

def insert_col(gf, after, widths, header_text, values, hdr_sz=None):
    """Insert a column after index `after` (row 0 cell there must be a continuation of a merged group)."""
    tbl = gf.table._tbl
    grid = tbl.find(qn('a:tblGrid')); cols = grid.findall(qn('a:gridCol'))
    cols[after].addnext(copy.deepcopy(cols[after]))
    trs = tbl.findall(qn('a:tr'))
    for i, tr in enumerate(trs):
        tcs = tr.findall(qn('a:tc')); new = copy.deepcopy(tcs[after]); tcs[after].addnext(new)
        if i == 0:
            assert new.get('hMerge') == '1', 'header cell is not a merged continuation'
            start = [t for t in tcs[:after + 1] if t.get('gridSpan')][-1]
            start.set('gridSpan', str(int(start.get('gridSpan')) + 1))
        elif i == 1:
            set_tc(new, header_text, hdr_sz)
        else:
            set_tc(new, values[i - 2])
    for g, w in zip(grid.findall(qn('a:gridCol')), widths): g.set('w', str(w))
    gf.width = sum(widths)

p = Presentation(SRC)
E = 914400
# ---------------- slides 1-2
for si, n in ((0, 10), (1, 12)):
    gf = [sh for sh in p.slides[si].shapes if sh.has_table][0]; t = gf.table
    labels = [t.cell(r, 0).text.strip('  ') for r in range(2, len(t.rows))]
    assert labels == LABELS, labels
    assert t.cell(1, 2).text.replace('\n', ' ').strip().startswith('с не РН'), t.cell(1, 2).text
    sep = ' ' if ' ' in t.cell(2, 2).text else ' '
    vals = []
    for r, key in enumerate(KEYS, 2):
        withr = sum(B[key][:n]) + sum(R[key][:n])
        assert t.cell(r, 2).text.replace(' ', ' ') == num(withr, ' '), (si, key, t.cell(r, 2).text, withr)
        vals.append(num(full(key, n), sep))
    W = [int(2.25 * E)] + [int(1.128 * E)] * 5 + [int(0.12 * E)] + [int(1.128 * E)] * 4
    W[0] += int(12.53 * E) - sum(W)
    insert_col(gf, 2, W, HDR, vals, hdr_sz=1000)
    gf.left = Emu(int(0.40 * E))
    print(si + 1, 'new column:', vals)
# ---------------- slides 6-7 (monthly): '10+2 с не РН AdTech и поставщиками М+' in the 'Итого' group
for si in (5, 6):
    sl = p.slides[si]
    gf = [sh for sh in sl.shapes if sh.has_table][0]; t = gf.table
    assert t.cell(1, 15).text == '10+2' and t.cell(0, 14).text == 'Итого'
    labels = [t.cell(r, 0).text.strip('  ') for r in range(2, len(t.rows))]
    assert labels == LABELS, labels
    vals = [num(full(key, 12), ' ') for key in KEYS]
    W = [int(2.2 * E)] + [int(0.66 * E)] * 12 + [int(0.08 * E)] + [int(0.66 * E)] * 2 + [int(1.01 * E)]
    W[0] += int(12.53 * E) - sum(W)
    insert_col(gf, 15, W, '10+2 ' + HDR, vals, hdr_sz=900)
    trs = t._tbl.findall(qn('a:tr'))
    old_h = int(trs[1].get('h')); trs[1].set('h', str(int(0.62 * E)))
    gf.height = sum(int(tr.get('h')) for tr in trs)
    note = [sh for sh in sl.shapes if sh.name == 'Примечания'][0]
    note.top = note.top + int(0.62 * E) - old_h
    para = note.text_frame.paragraphs[0]
    run = para.runs[-1]
    add = (' Последний столбец – с не РН AdTech и поставщиками М+: плюс М+ на наших РН («10 PL» стр. 15) и на РН других подразделений (стр. 82); '
           'меняет только общую выручку и поставщиков, М+ на РН E-com уже в строке РН E-com.')
    if 'поставщиками М+' not in run.text: run.text = run.text + add
    print(si + 1, 'new column:', vals)
p.save(OUT)
print('saved', OUT)
