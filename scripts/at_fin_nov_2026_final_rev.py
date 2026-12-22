"""AT FIN Nov 2026, user's v2 -> v3: final income outside AdTech RN (non-RN AdTech) for November from Master_AT_Nov_v7 (user, 22.12:
«обнови слайды по финальной выручке, мастер тоже обновлён в части доходов»).

v7 vs v6: revenue in PL, EBITDA, KPI - the same; non-RN AdTech: November 144,6 -> 434,7 (final, = 'Доходы_AdTech_11м2026v3'),
December forecast 139,3 -> 109,8, its split by segment re-done (Расш_PL supplier flags).
Method: the review generator (at_fin_nov_2026.py) is run on the October deck with v6 and with v7; every element that differs
(table cells, paragraphs, chart caches and data labels, chart workbooks) is copied into the user's deck where the user's deck still
holds the v6 value (charts - numerically). Elements the user changed are kept or rewritten in the user's wording:
- 'Доход не РН AdTech', column ACT vs BU: the user's '-' is kept;
- footnotes of the PL slides: user's wording, E-com / Non-E-com as the user had it ('13 Для слайда' rows 84-85), no «на уточнении»;
- title «... (с не РН AdTech). Уточняется» -> without «Уточняется»;
- comments of the revenue dynamics slides: user's wording with the new non-RN amounts and the new overrun.
Usage: python3 -I at_fin_nov_2026_final_rev.py OCT_DECK MASTER_v6 MASTER_v7 USER_DECK OUT
"""
import sys, os, re, io, subprocess, tempfile, openpyxl
from pptx import Presentation

OCT, M6, M7, USER, OUT = sys.argv[1:6]
HERE = os.path.dirname(os.path.abspath(__file__))
W = tempfile.mkdtemp(); A6, A7 = os.path.join(W, 'a6.pptx'), os.path.join(W, 'a7.pptx')
for m, o in ((M6, A6), (M7, A7)):
    subprocess.run([sys.executable, '-I', os.path.join(HERE, 'at_fin_nov_2026.py'), OCT, m, o], check=True, stdout=subprocess.DEVNULL)
C_ = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'; A_ = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
MAP = {1: 3, 2: 5, 3: 6, 4: 7, 5: 8, 6: 9, 7: 10, 8: 11, 9: 12, 10: 13, 11: 14}            # user's slide -> generated slide
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
fnum = lambda v: float(v) if v not in (None, '') else None

def shapes(p, si): return {(sh.shape_id, sh.name): sh for sh in list(p.slides)[si - 1].shapes}
def set_text(tf_owner, text):                                               # cell / paragraph: first run gets the text
    rs = tf_owner.runs if hasattr(tf_owner, 'runs') else [r for pa in tf_owner.text_frame.paragraphs for r in pa.runs]
    rs[0].text = text; rs[0]._r.get_or_add_rPr().set('lang', lang(text))
    for r in rs[1:]: r._r.getparent().remove(r._r)
def series(ch): return list(ch._chartSpace.iter(C_ + 'ser'))
def cache(s, tag):
    el = s.find(C_ + tag)
    return None if el is None else {int(pt.get('idx')): pt.find(C_ + 'v').text for pt in el.iter(C_ + 'pt')}
def labels(s):
    dl = s.find(C_ + 'dLbls')
    return {} if dl is None else {int(x.find(C_ + 'idx').get('val')): x for x in dl.findall(C_ + 'dLbl')}
def same_vals(a, b):
    if a is None or b is None or set(a) != set(b): return a == b
    for k in a:
        x, y = a[k], b[k]
        try:
            if abs(float(x) - float(y)) > 1e-6: return False
        except (ValueError, TypeError):
            if x != y: return False
    return True

p6, p7, pu = Presentation(A6), Presentation(A7), Presentation(USER)
assert len(list(pu.slides)) == 12
log, conflicts = [], []
for us, gs in MAP.items():
    S6, S7, SU = shapes(p6, gs), shapes(p7, gs), shapes(pu, us)
    for key, s6 in S6.items():
        s7 = S7[key]; su = SU.get(key)
        if s6.has_table:
            t6, t7 = s6.table, s7.table
            for r in range(len(t6.rows)):
                for c in range(len(t6.columns)):
                    a, b = t6.cell(r, c).text, t7.cell(r, c).text
                    if a == b: continue
                    cu = su.table.cell(r, c)
                    if cu.text == a: set_text(cu, b); log.append((us, key[1], (r, c), a, b))
                    else: conflicts.append((us, key[1], (r, c), a, cu.text, b))
        elif s6.has_text_frame:
            for i, (pa6, pa7) in enumerate(zip(s6.text_frame.paragraphs, s7.text_frame.paragraphs)):
                if pa6.text == pa7.text: continue
                pus = su.text_frame.paragraphs if su is not None else []
                if i < len(pus) and pus[i].text == pa6.text: set_text(pus[i], pa7.text); log.append((us, key[1], i, pa6.text, pa7.text))
                else: conflicts.append((us, key[1], i, pa6.text, pus[i].text if i < len(pus) else None, pa7.text))
        elif s6.has_chart:
            c6, c7, cu = s6.chart, s7.chart, su.chart
            changed = False
            for j, (x6, x7, xu) in enumerate(zip(series(c6), series(c7), series(cu))):
                for tag in ('cat', 'val'):
                    v6, v7, vu = cache(x6, tag), cache(x7, tag), cache(xu, tag)
                    if v6 == v7: continue
                    assert same_vals(vu, v6), (us, key, j, tag)
                    el = xu.find(C_ + tag); pts = {int(pt.get('idx')): pt for pt in el.iter(C_ + 'pt')}
                    assert set(pts) == set(v7)
                    for k, v in v7.items(): pts[k].find(C_ + 'v').text = v
                    changed = True; log.append((us, key[1], (j, tag), '', ''))
                l6, l7, lu = labels(x6), labels(x7), labels(xu)
                for k in l6:
                    t6 = ''.join(t.text or '' for t in l6[k].iter(A_ + 't')); t7 = ''.join(t.text or '' for t in l7[k].iter(A_ + 't'))
                    if t6 == t7: continue
                    tu = [t for t in lu[k].iter(A_ + 't')]; assert ''.join(t.text or '' for t in tu) == t6 and len(tu) == 1
                    tu[0].text = t7; changed = True; log.append((us, key[1], (j, 'dLbl', k), t6, t7))
            if changed:                                                     # chart workbook: the user's = v6 -> v7
                b6 = c6.part.chart_workbook.xlsx_part.blob; bu = cu.part.chart_workbook.xlsx_part.blob
                rows = lambda b: [list(r) for r in openpyxl.load_workbook(io.BytesIO(b), data_only=True).worksheets[0].iter_rows(values_only=True)]
                assert len(rows(b6)) == len(rows(bu)) and all(same_vals(dict(enumerate(x)), dict(enumerate(y))) for x, y in zip(rows(b6), rows(bu))), key
                cu.part.chart_workbook.update_from_xlsx_blob(c7.part.chart_workbook.xlsx_part.blob)

# ======================= elements the user changed
wm = openpyxl.load_workbook(M7, read_only=True, data_only=True)
SD = {str(r[0]).strip(): r for r in wm['13 Для слайда'].iter_rows(min_row=80, max_row=85, max_col=31, values_only=True) if r[0]}
RK = [r for r in SD if r.startswith('Риск: доход')][0]; EC = [r for r in SD if 'E-comm' in r and 'Non' not in r][0]; NE = [r for r in SD if 'Non-E-comm' in r][0]
nov = {k: SD[k][2] for k in (RK, EC, NE)}; ytd = {k: SD[k][6] for k in (RK, EC, NE)}; yr = SD[RK][14]
assert abs(nov[EC] + nov[NE] - nov[RK]) < 1e-6 and abs(ytd[EC] + ytd[NE] - ytd[RK]) < 1e-6
def n0(v):
    x = int(abs(v) + 0.5); t = f'{x:,}'.replace(',', ' '); return ('-' if v < 0 and x else '') + t
RISK = {r[3]: (r[16] or 0) / 1e6 for r in wm['10 PL'].iter_rows(min_row=4, max_row=95, max_col=17, values_only=True) if r[0] == 'Риск' and r[1] == 'Выручка'}
assert abs(sum(RISK.values()) - yr) < 1e-6
def runs_repl(sh, pi, old, new):                                            # replace inside a paragraph keeping the runs' formatting
    pa = sh.text_frame.paragraphs[pi]; full = pa.text; assert old in full, (sh.name, old, full)
    rs = pa.runs; start = full.index(old); end = start + len(old); pos = 0; first = True
    for r in rs:
        t = r.text; a, b = pos, pos + len(t); pos = b
        if b <= start or a >= end: continue
        lo, hi = max(a, start) - a, min(b, end) - a
        r.text = t[:lo] + (new if first else '') + t[hi:]; first = False
        r._r.get_or_add_rPr().set('lang', lang(r.text))
    assert pa.text == full.replace(old, new, 1); log.append(('custom', sh.name, pi, old, new))
def by_name(si, name): return [sh for sh in list(pu.slides)[si - 1].shapes if sh.name == name][0]
# slide 2 / 3 footnotes
f2 = by_name(2, 'Rounded Rectangle 4'); f3 = by_name(3, 'Rounded Rectangle 6')
runs_repl(f2, 0, '145 млн руб. за ноябрь (E-com 8, Non-E-com 137), данные на уточнении.',
          f'{n0(nov[RK])} млн руб. за ноябрь (E-com {n0(nov[EC])}, Non-E-com {n0(nov[NE])}).')
runs_repl(f3, 0, '1 627 млн руб. за 11М (E-com 73, Non-E-com 1 554; ноябрь на уточнении).',
          f'{n0(ytd[RK])} млн руб. за 11М (E-com {n0(ytd[EC])}, Non-E-com {n0(ytd[NE])}).')
# slide 5 title
t5 = [sh for sh in list(pu.slides)[4].shapes if sh.has_text_frame and 'Уточняется' in sh.text_frame.text][0]
runs_repl(t5, 0, '(с не РН AdTech). Уточняется', '(с не РН AdTech)')
# slide 10 / 11 comments
c10 = by_name(10, 'TextBox 67'); c11 = by_name(11, 'TextBox 67')
i10 = [i for i, pa in enumerate(c10.text_frame.paragraphs) if 'не РН AdTech (1 767 млн руб.)' in pa.text][0]
runs_repl(c10, i10, '(1 767 млн руб.)', f'({n0(yr)} млн руб.)')
ov7 = [t for sh in list(p7.slides)[13].shapes if sh.has_text_frame for t in [pa.text for pa in sh.text_frame.paragraphs] if t.startswith('Перевыполнение')][0]
v_over = re.search(r'на ([\d ]+) млн руб\.', ov7).group(1)
i3 = [i for i, pa in enumerate(c11.text_frame.paragraphs) if pa.text.startswith('Перевыполнение')][0]
runs_repl(c11, i3, 'на 7 574 млн руб.', f'на {v_over} млн руб.')
oth = yr - RISK['Instore digital'] - RISK['М+'] - RISK['DMP+Online'] - RISK['APP']
i7 = [i for i, pa in enumerate(c11.text_frame.paragraphs) if pa.text.startswith('В т.ч. доход')][0]
runs_repl(c11, i7, '1 767 млн руб. (Instore digital 663, М+ 533, DMP+Online 453, APP 93, прочие 25)',
          f'{n0(yr)} млн руб. (Instore digital {n0(RISK["Instore digital"])}, М+ {n0(RISK["М+"])}, DMP+Online {n0(RISK["DMP+Online"])}, '
          f'APP {n0(RISK["APP"])}, прочие {n0(oth)})')
# expected conflicts only: the user's '-' in the ACT vs BU column of 'Доход не РН AdTech', footnotes, comments
for c in conflicts:
    us, sid, where, a, u, b = c
    if (us in (2, 3) and where == (26, 4) and u == '-') or (us in (2, 3) and isinstance(where, int) and u and u.startswith('Учитывается')) \
       or (us == 11 and u is not None and (u.startswith('Перевыполнение') or u == '')) or (us in (10, 11) and u is None): continue
    raise SystemExit(f'unexpected conflict {c}')
text_all = '\n'.join(sh.text_frame.text for sl in pu.slides for sh in sl.shapes if sh.has_text_frame)
assert not re.search('уточн', text_all, re.I), 'remark left'
pu.core_properties.author = ''; pu.core_properties.last_modified_by = ''
pu.save(OUT)
print('applied from the generator:', sum(1 for x in log if x[0] != 'custom'), '; custom:', sum(1 for x in log if x[0] == 'custom'))
for x in log:
    if x[0] == 'custom' or (isinstance(x[2], tuple) and len(x[2]) == 3): print('  ', x)
print('kept (user):', [(c[0], c[2], c[4]) for c in conflicts if c[4] == '-'])
print(f'non-RN Nov {nov[RK]:.1f} (E-com {nov[EC]:.1f}, Non-E-com {nov[NE]:.1f}); 11M {ytd[RK]:.1f}; year {yr:.1f}; by direction {dict((k, round(v, 1)) for k, v in RISK.items())}')
print('saved', OUT)
