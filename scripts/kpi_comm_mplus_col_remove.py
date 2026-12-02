"""KPI_Comm 1202: remove the column 'с не РН AdTech и поставщиками М+' from slides 1, 2, 6, 7 (the М+ reference row stays).

Column widths, table position, header height and the monthly note are restored from the deck before the column was added.
Usage: python3 -I kpi_comm_mplus_col_remove.py SRC.pptx REF_before_column.pptx OUT.pptx
"""
import sys
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, REF, OUT = sys.argv[1:4]
p, ref = Presentation(SRC), Presentation(REF)
for si, col in ((0, 3), (1, 3), (5, 16), (6, 16)):
    gf = [sh for sh in p.slides[si].shapes if sh.has_table][0]
    rg = [sh for sh in ref.slides[si].shapes if sh.has_table][0]
    tbl = gf.table._tbl; trs = tbl.findall(qn('a:tr'))
    assert 'поставщиками М+' in ''.join(t.text or '' for t in trs[1].findall(qn('a:tc'))[col].iter(qn('a:t'))), (si, col)
    # header row 0: the removed cell is a merged continuation -> shrink the group span
    tcs0 = trs[0].findall(qn('a:tc'))
    assert tcs0[col].get('hMerge') == '1'
    start = [t for t in tcs0[:col] if t.get('gridSpan')][-1]
    start.set('gridSpan', str(int(start.get('gridSpan')) - 1))
    for tr in trs:
        tc = tr.findall(qn('a:tc'))[col]; tr.remove(tc)
    grid = tbl.find(qn('a:tblGrid')); gc = grid.findall(qn('a:gridCol')); grid.remove(gc[col])
    rw = [g.get('w') for g in rg.table._tbl.find(qn('a:tblGrid')).findall(qn('a:gridCol'))]
    assert len(rw) == len(grid.findall(qn('a:gridCol')))
    for g, w in zip(grid.findall(qn('a:gridCol')), rw): g.set('w', w)
    gf.left, gf.width = rg.left, rg.width
    if si in (5, 6):                                                    # monthly: header height and note as before
        rtrs = rg.table._tbl.findall(qn('a:tr'))
        trs[1].set('h', rtrs[1].get('h'))
        note, rnote = [[sh for sh in s.shapes if sh.name == 'Примечания'][0] for s in (p.slides[si], ref.slides[si])]
        note.top = rnote.top + int(trs[-1].get('h'))                     # + the М+ reference row
        run = note.text_frame.paragraphs[0].runs[-1]; rrun = rnote.text_frame.paragraphs[0].runs[-1]
        run.text = rrun.text
    gf.height = sum(int(tr.get('h')) for tr in trs)
    hdr = [''.join(x.text or '' for x in tc.iter(qn('a:t'))) for tc in trs[1].findall(qn('a:tc'))]
    print(si + 1, 'columns:', len(hdr), hdr[1:4] if si < 2 else hdr[13:])
p.save(OUT)
print('saved', OUT)
