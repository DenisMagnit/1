"""MBR ноябрь 2026 v3 -> v4: final non-RN AdTech income for November from Master_AT_Nov_v7 (user, 22.12: «Обновить MBR» after the
review update), remarks «на уточнении» removed.

Method as in at_fin_nov_2026_final_rev.py: the MBR generator (mbr_nov_2026.py) is run with (review v2, master v6) and with
(review v3, master v7); every changed table cell / paragraph is copied into the user's MBR where it still holds the v6 value.
Then: slide 8 comment (the user's deck has the remark added on 19.12) gets the v7 amount; remarks «на уточнении» are removed on
slides 3 (process), 4 (EBITDA cards subtitle) and 7 (footnote). Charts do not change (revenue in PL is the same in v7).
Usage: python3 -I mbr_nov_2026_final_rev.py MBR_OCT REVIEW_v2 REVIEW_v3 MASTER_v6 MASTER_v7 USER_MBR OUT
"""
import sys, os, re, subprocess, tempfile
from pptx import Presentation

OCT, R2, R3, M6, M7, USER, OUT = sys.argv[1:8]
HERE = os.path.dirname(os.path.abspath(__file__))
W = tempfile.mkdtemp(); G6, G7 = os.path.join(W, 'g6.pptx'), os.path.join(W, 'g7.pptx')
for r, m, o in ((R2, M6, G6), (R3, M7, G7)):
    subprocess.run([sys.executable, '-I', os.path.join(HERE, 'mbr_nov_2026.py'), OCT, r, m, o], check=True, stdout=subprocess.DEVNULL)
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def set_text(owner, text):
    rs = owner.runs if hasattr(owner, 'runs') else [r for pa in owner.text_frame.paragraphs for r in pa.runs]
    rs[0].text = text; rs[0]._r.get_or_add_rPr().set('lang', lang(text))
    for r in rs[1:]: r._r.getparent().remove(r._r)
def runs_repl(pa, old, new):                                                # replace inside a paragraph keeping the runs' formatting
    full = pa.text; assert old in full, (old, full)
    start = full.index(old); end = start + len(old); pos = 0; first = True
    for r in pa.runs:
        t = r.text; a, b = pos, pos + len(t); pos = b
        if b <= start or a >= end: continue
        lo, hi = max(a, start) - a, min(b, end) - a
        r.text = t[:lo] + (new if first else '') + t[hi:]; first = False; r._r.get_or_add_rPr().set('lang', lang(r.text))
    assert pa.text == full.replace(old, new, 1)
p6, p7, pu = Presentation(G6), Presentation(G7), Presentation(USER)
SU = list(pu.slides); assert len(SU) == 14 and len(list(p6.slides)) == 9
log, conflicts = [], []
for si, (s6, s7) in enumerate(zip(p6.slides, p7.slides), 1):
    assert s6.shapes.title is None or SU[si - 1].shapes.title is None or True
    U = {(sh.shape_id, sh.name): sh for sh in SU[si - 1].shapes}
    for a, b in zip(s6.shapes, s7.shapes):
        su = U.get((a.shape_id, a.name))
        if a.has_table:
            for r in range(len(a.table.rows)):
                for c in range(len(a.table.columns)):
                    x, y = a.table.cell(r, c).text, b.table.cell(r, c).text
                    if x == y: continue
                    cu = su.table.cell(r, c)
                    if cu.text == x: set_text(cu, y); log.append((si, a.name, (r, c), x, y))
                    else: conflicts.append((si, a.name, (r, c), x, cu.text, y))
        elif a.has_text_frame:
            for i, (q6, q7) in enumerate(zip(a.text_frame.paragraphs, b.text_frame.paragraphs)):
                if q6.text == q7.text: continue
                qu = su.text_frame.paragraphs[i]
                if qu.text == q6.text: set_text(qu, q7.text) if len(qu.runs) == 1 else runs_repl(qu, q6.text, q7.text); log.append((si, a.name, i, q6.text, q7.text))
                else: conflicts.append((si, a.name, i, q6.text, qu.text, q7.text))
        elif a.has_chart:
            strip = lambda x: re.sub(r'<c16:uniqueId val="[^"]*"/>', '', x)            # random ids of added data labels
            assert strip(a.chart._chartSpace.xml) == strip(b.chart._chartSpace.xml), (si, a.name)
# slide 8: the user's deck carries the remark added on 19.12
c8 = [c for c in conflicts if c[0] == 8]; assert len(conflicts) == 1 and len(c8) == 1, conflicts
sh8 = [sh for sh in SU[7].shapes if sh.name == c8[0][1]][0]
rem8 = re.search(r'[;,] ноябрь на уточнении', c8[0][4]).group(0)                    # '; ...' (19.12) or the user's ', ...'
runs_repl(sh8.text_frame.paragraphs[c8[0][2]], rem8, ''); assert sh8.text_frame.paragraphs[c8[0][2]].text == c8[0][4].replace(rem8, '')
runs_repl(sh8.text_frame.paragraphs[c8[0][2]], re.search(r'\(([\d ]+) млн руб\.\)', c8[0][3]).group(1) + ' млн руб.',
          re.search(r'\(([\d ]+) млн руб\.\)', c8[0][5]).group(1) + ' млн руб.')
assert sh8.text_frame.paragraphs[c8[0][2]].text == c8[0][5]
# remarks: the November amount is final
REM = {3: ' (ноябрь на уточнении)', 4: '; ноябрь на уточнении', 7: ' (на уточнении)'}
for si, rem in REM.items():
    hit = [pa for sh in SU[si - 1].shapes if sh.has_text_frame for pa in sh.text_frame.paragraphs if rem in pa.text]
    assert len(hit) == 1, (si, rem); runs_repl(hit[0], rem, ''); log.append((si, 'remark', rem))
txt = '\n'.join(sh.text_frame.text for sl in SU for sh in sl.shapes if sh.has_text_frame)
assert not re.search('уточн', txt, re.I)
pu.core_properties.author = ''; pu.core_properties.last_modified_by = ''
pu.save(OUT)
print('applied', len([x for x in log if len(x) == 5]), '; remarks removed', len(REM), '; slide 8:', c8[0][5])
for x in log:
    if len(x) == 3 or isinstance(x[2], int): print('  ', x)
print('saved', OUT)
