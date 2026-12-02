"""KPI_Comm 1202, E-com slides 4-5: column 'Прогноз 10+2 для ФТ с учётом М+ и Финтех' from E-Com_FC_102_1113 (sheet E-COM, 2026 total).

Values go to the top block (total / suppliers / non-suppliers, as split in the FT file); add-on rows get '-'.
Usage: python3 -I kpi_comm_ft_col.py SRC.pptx E-Com_FC.xlsx OUT.pptx
"""
import sys, re, copy, openpyxl
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, FC, OUT = sys.argv[1:4]
HDR = 'Прогноз 10+2 для ФТ с учётом М+ и Финтех'
ws = openpyxl.load_workbook(FC, data_only=True)['E-COM']
rows = {ws.cell(r, 2).value: [ws.cell(r, c).value for c in range(3, 16)] for r in range(4, 7)}
assert '2026' in str(ws['O3'].value) and list(rows) == ['Поставщики', 'Не поставщики', 'Итог'], (ws['O3'].value, list(rows))
FT = {k: v[12] for k, v in rows.items()}                                 # column O = 2026 (10 fact + 2 forecast)
for k, v in rows.items(): assert abs(sum(v[:12]) - v[12]) < 0.01, k
assert abs(FT['Поставщики'] + FT['Не поставщики'] - FT['Итог']) < 0.01
print({k: round(v, 2) for k, v in FT.items()}, '10M', {k: round(sum(v[:10]), 2) for k, v in rows.items()}, 'Nov-Dec', {k: round(v[10] + v[11], 2) for k, v in rows.items()})
fmt = lambda v: f'{round(v):,}'.replace(',', ' ')
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def set_tc(tc, text, sz=None):
    runs = list(tc.iter(qn('a:r')))
    if not runs: return
    runs[0].find(qn('a:t')).text = text
    for r in runs[1:]: r.getparent().remove(r)
    rp = runs[0].find(qn('a:rPr')); rp.set('lang', lang(text))
    if sz: rp.set('sz', str(sz))
E = 914400
p = Presentation(SRC)
for name in ('E-com KPI and add-ons', 'E-com KPI and add-ons 02.12'):
    s = [x for x in p.slides if any(sh.name == name for sh in x.shapes)][0]
    gf = [sh for sh in s.shapes if sh.name == name][0]; t = gf.table
    assert t.cell(1, 4).text == '10+2' and t.cell(0, 4).text.replace('\n', ' ').startswith('Факт + прогноз') and t.cell(1, 5).text == ''
    assert HDR not in ''.join(t.cell(1, c).text for c in range(len(t.columns)))
    tbl = t._tbl; trs = tbl.findall(qn('a:tr'))
    grid = tbl.find(qn('a:tblGrid')); gc = grid.findall(qn('a:gridCol')); gc[4].addnext(copy.deepcopy(gc[4]))
    vals = {2: fmt(FT['Итог']), 3: fmt(FT['Поставщики']), 4: fmt(FT['Не поставщики'])}
    for i, tr in enumerate(trs):
        tcs = tr.findall(qn('a:tc')); new = copy.deepcopy(tcs[4]); tcs[4].addnext(new)
        if i == 0:                                                       # 'Факт + прогноз' spans 10+2 and the FT column
            tcs[4].set('gridSpan', '2')
            for r_ in list(new.iter(qn('a:r'))): r_.getparent().remove(r_)
            new.set('hMerge', '1')
        elif i == 1:
            set_tc(new, HDR, 900)
        else:
            set_tc(new, vals.get(i, '-'))
    W = [int(3.0 * E)] + [int(1.06 * E)] * 5 + [int(0.12 * E)] + [int(1.06 * E)] * 3
    W[0] += int(12.53 * E) - sum(W)
    for g, w in zip(grid.findall(qn('a:gridCol')), W): g.set('w', str(w))
    gf.width = sum(W)
    hdr = [''.join(x.text or '' for x in tc.iter(qn('a:t'))) for tc in trs[1].findall(qn('a:tc'))]
    print(name, hdr, [t.cell(r, 5).text for r in range(2, len(t.rows))])
p.save(OUT); print('saved', OUT)
