"""Full check of KPI_Comm 11+1 (17.12): every number against its source and the deck's own arithmetic.

Sources: the 1211 deck (Jan-Oct, December forecast, FT forecasts, BU year, targets, October), Master_AT_Nov_v5 (November,
BU 11М, '11a Еком'), 12.17_Сводный (December СУВД / РР), 12.09_Сводный (reconciliation of 09.12), plan file targets.
Usage: python3 -I kpi_comm_11_1_1217_check.py DECK.pptx DECK_1211.pptx MASTER_v5.xlsx SVOD_1217.xlsx OC_0912.xlsx
"""
import sys, re, collections, openpyxl
from pptx import Presentation

DECK, OLD, MASTER, SVOD, OC = sys.argv[1:6]
fails, n_ok = [], 0
def ok(cond, msg):
    global n_ok
    if cond: n_ok += 1
    else: fails.append(msg)
norm = lambda s: s.replace('\xa0', ' ').strip()
def num(t):
    t = norm(t).replace(' ', '').replace('+', '').replace('%', '')
    return None if t in ('-', '') else float(t)
def tab(p, i): return [sh for sh in p.slides[i].shapes if sh.has_table][0].table
def grid(t): return [[norm(t.cell(r, c).text) for c in range(len(t.columns))] for r in range(len(t.rows))]
P, P0 = Presentation(DECK), Presentation(OLD)
G = {i: grid(tab(P, i)) for i in range(7)}; G0 = {i: grid(tab(P0, i)) for i in range(7)}
v = lambda i, r, c: num(G[i][r][c]); v0 = lambda i, r, c: num(G0[i][r][c])
near = lambda a, b, tol=0.5: a is not None and b is not None and abs(a - b) <= tol + 1e-9
pct = lambda x: round(x * 100)
# ---------------- sources
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
sd = {str(r[0]).strip(): [x or 0 for x in r[19:31]] for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=20, max_col=31, values_only=True)}
sdF = {str(r[0]).strip(): r[5] or 0 for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=20, max_col=31, values_only=True)}
rev, bu, risk = {}, {}, {}
for r in wb['10 PL'].iter_rows(min_row=4, max_row=95, max_col=36, values_only=True):
    m = lambda a, b: [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[a:b]]
    if r[0] == 'Revenue' and r[1] == 'Выручка': rev[r[3]] = m(4, 16); bu[r[3]] = m(24, 36)
    elif r[1] == 'Gross Revenue': rev['Gross'] = m(4, 16); bu['Gross'] = m(24, 36)
    elif r[0] == 'Риск' and r[1] == 'Выручка': risk[r[3]] = m(4, 16)
sg = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=59, max_row=67, max_col=14, values_only=True)}
MOS = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь']
PLA = [r for r in wb['Расш_PL (вход)'].iter_rows(min_row=2, values_only=True) if isinstance(r[2], (int, float))]
UOA = [r for r in wb['Расшифровка'].iter_rows(min_row=12, values_only=True) if isinstance(r[5], (int, float)) and r[1] == 'Не РН AdTech, отражено в БиП']
PL = [r for r in PLA if r[3] == 'Ноябрь']; UO = [r for r in UOA if r[2] == 'ноябрь']
E11 = list(wb['11a Еком'].iter_rows(min_row=1, max_row=38, min_col=2, max_col=9, values_only=True))
e11 = {r[0]: r[1:] for r in E11[30:36] if r[0]}
SEG = list(sd)[5:13]
S_, N_ = SEG[0:2] + SEG[4:6], SEG[2:4] + SEG[6:8]
pl = lambda f: sum(r[2] for r in PL if f(r)) / 1e6
uo = lambda f: sum(r[5] for r in UO if f(r)) / 1e6
mp = rev['М+ поставщики'][10] + rev['М+ поставщики на РН Еком'][10]
NB = {'tS': sum(sd[k][10] for k in S_) - mp, 'tN': sum(sd[k][10] for k in N_),
      'eS': pl(lambda r: r[6] == 'Ecom' and r[5] == 'Поставщик'), 'eN': pl(lambda r: r[6] == 'Ecom' and r[5] == 'Не поставщик'),
      'iS': pl(lambda r: r[4] == 'Digital Instore' and r[5] == 'Поставщик'), 'iN': pl(lambda r: r[4] == 'Digital Instore' and r[5] == 'Не поставщик'),
      'd': pl(lambda r: r[4] == 'DMP'), 'o': pl(lambda r: r[4] == 'Online+DMP'), 'm': mp}
NR = {'tS': sum(sg[k][10] for k in S_) - risk['М+'][10], 'tN': sum(sg[k][10] for k in N_),
      'eS': uo(lambda r: r[7] == 'E-comm' and r[3] == 'Поставщики'), 'eN': uo(lambda r: r[7] == 'E-comm' and r[3] == 'Не поставщики'),
      'iS': uo(lambda r: r[7] == 'Digital Instore' and r[3] == 'Поставщики'), 'iN': uo(lambda r: r[7] == 'Digital Instore' and r[3] == 'Не поставщики'),
      'd': uo(lambda r: r[7] == 'DMP'), 'o': uo(lambda r: r[7] == 'Online+DMP'), 'm': risk['М+'][10]}
for D in (NB, NR):
    D['tT'] = D['tS'] + D['tN']; D['eT'] = D['eS'] + D['eN']; D['iT'] = D['iS'] + D['iN']; D['pk'] = 0.0
def month(m):
    """Base and non-RN for month m (0-based), independent of the build scripts."""
    P_ = [r for r in PLA if r[3] == MOS[m]]; U_ = [r for r in UOA if r[2] == MOS[m].lower()]
    a = lambda f: sum(r[2] for r in P_ if f(r)) / 1e6; u = lambda f: sum(r[5] for r in U_ if f(r)) / 1e6
    mpm = rev['М+ поставщики'][m] + rev['М+ поставщики на РН Еком'][m]; pk = 95.0 if m == 6 else 0.0
    b = {'tS': sum(sd[k][m] for k in S_) - mpm, 'tN': sum(sd[k][m] for k in N_), 'eS': a(lambda r: r[6] == 'Ecom' and r[5] == 'Поставщик'),
         'eN': a(lambda r: r[6] == 'Ecom' and r[5] == 'Не поставщик'), 'iS': a(lambda r: r[4] == 'Digital Instore' and r[5] == 'Поставщик'),
         'iN': a(lambda r: r[4] == 'Digital Instore' and r[5] == 'Не поставщик'), 'd': a(lambda r: r[4] == 'DMP'), 'o': a(lambda r: r[4] == 'Online+DMP'), 'm': mpm, 'pk': pk}
    q = {'tS': sum(sg[k][m] for k in S_) - risk['М+'][m], 'tN': sum(sg[k][m] for k in N_), 'eS': u(lambda r: r[7] == 'E-comm' and r[3] == 'Поставщики'),
         'eN': u(lambda r: r[7] == 'E-comm' and r[3] == 'Не поставщики'), 'iS': u(lambda r: r[7] == 'Digital Instore' and r[3] == 'Поставщики'),
         'iN': u(lambda r: r[7] == 'Digital Instore' and r[3] == 'Не поставщики'), 'd': u(lambda r: r[7] == 'DMP'), 'o': u(lambda r: r[7] == 'Online+DMP'), 'm': risk['М+'][m], 'pk': 0.0}
    for D in (b, q): D['tT'] = D['tS'] + D['tN'] + D['pk']; D['eT'] = D['eS'] + D['eN']; D['iT'] = D['iS'] + D['iN'] + D['pk']
    return b, q
MB = [month(m) for m in range(11)]
assert all(abs(MB[10][0][k] - NB[k]) < 1e-9 and abs(MB[10][1][k] - NR[k]) < 1e-9 for k in NB)
ok(abs(NB['tT'] - (rev['Gross'][10] - mp)) < 0.01, 'Nov total != Gross - M+')
ok(abs(sum(NR[k] for k in ('tS', 'tN')) + risk['М+'][10] - sum(v[10] for v in risk.values())) < 0.01, 'Nov risk != 10 PL risk')
KEY = {2: 'tT', 3: 'tS', 4: 'tN', 5: 'eT', 6: 'eS', 7: 'eN', 8: 'iT', 9: 'iS', 10: 'iN', 11: 'pk', 12: 'd', 13: 'o', 14: 'm'}
TGM = {'E-com': [170, 180, 325, 193, 280, 420, 455, 380, 445, 475, 648, 860], 'DI': [302, 303, 53, 84, 95.5, 111.5, 138.8, 115.4, 150, 280, 300.2, 575.6],
       'O': [90, 80, 75, 70, 70, 75, 75, 75, 80, 90, 105, 135], 'D': [7, 7, 8, 8, 7, 6, 6, 6, 8, 10, 11, 26],
       'EXT': [20, 30, 40, 68.9, 68.3, 63.3, 75.3, 85.1, 98.4, 101.1, 122, 153.7], 'MON': [3, 20, 25, 20, 29, 34, 33, 38, 40, 40, 43.5, 48.5]}
def tg(n):
    s = lambda k: sum(TGM[k][:n]); S = s('E-com') + s('DI') + s('O') + s('D'); N = s('EXT') + s('MON')
    return {2: S + N, 3: S, 4: N, 6: s('E-com'), 9: s('DI'), 12: s('D'), 13: s('O')}
TG11, TGY = tg(11), tg(12)
bs = lambda k, n: sum(bu[k][:n])
BU11 = {2: bs('Gross', 11) - bs('М+ поставщики', 11), 3: sum(sdF[k] for k in S_), 4: sum(sdF[k] for k in N_), 5: sum(sdF[k] for k in SEG[0:4]),
        6: sum(sdF[k] for k in SEG[0:2]), 7: sum(sdF[k] for k in SEG[2:4]), 8: bs('Instore digital', 11), 12: bs('DMP+ Analitycs', 11), 13: bs('DMP+Online', 11)}
COL = lambda x: 'F4A6A6' if pct(x) < -5 else 'A8DBB0' if pct(x) > 5 else 'FFD9D9' if pct(x) < 0 else 'DDF2DD' if pct(x) > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
def fill(i, r, c):
    pr = tab(P, i).cell(r, c)._tc.find('{http://schemas.openxmlformats.org/drawingml/2006/main}tcPr')
    f = pr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill')
    return None if f is None else f[0].get('val')
def chk_dev(i, r, c, val, base, tag):
    if base is None: ok(G[i][r][c] == '-', f'{tag}: expected "-"'); return
    x = val / base - 1
    ok(v(i, r, c) is not None and abs(v(i, r, c) - pct(x)) <= 1, f'{tag}: {G[i][r][c]} vs {pct(x)}%')
    ok(fill(i, r, c) == COL(x), f'{tag}: colour {fill(i, r, c)} vs {COL(x)}')
# ================= slides 6-7 (monthly)
for i, w in ((5, False), (6, True)):
    for r, k in KEY.items():
        lab = G[i][r][0]
        ok(G[i][r][12] == G0[i][r][12], f's{i+1} {lab} Dec changed')                                     # December forecast untouched
        mv = [MB[m][0][k] + (MB[m][1][k] if w else 0) for m in range(11)]                                 # Jan-Nov = master v5
        for m in range(11):
            if k == 'pk': ok(G[i][r][m + 1] == ('95' if m == 6 else '-'), f's{i+1} packages month {m + 1}'); continue
            ok(near(v(i, r, m + 1), mv[m]), f's{i+1} {lab} month {m + 1}: {G[i][r][m + 1]} vs {mv[m]:.1f}')
        ok(near(v(i, r, 14), sum(mv)), f's{i+1} {lab} 11М {G[i][r][14]} vs {sum(mv):.1f}')
        ok(near(v(i, r, 15), sum(mv) + (v0(i, r, 12) or 0)), f's{i+1} {lab} 11+1')
        ms = sum(v(i, r, c) or 0 for c in range(1, 12)) + (95 if r in (2, 8) else 0) * 0
        ok(abs(ms - v(i, r, 14)) <= 6, f's{i+1} {lab} 11М vs sum of months {ms}')
    for c in list(range(1, 13)) + [14, 15]:                                                          # T = S + N (+ packages)
        g = lambda r: v(i, r, c) or 0
        ok(abs(g(2) - g(3) - g(4) - g(11)) <= 1.5, f's{i+1} total T!=S+N col {c}')
        ok(abs(g(5) - g(6) - g(7)) <= 1.5, f's{i+1} ecom T!=S+N col {c}')
        ok(abs(g(8) - g(9) - g(10) - g(11)) <= 1.5, f's{i+1} instore T!=S+N+pk col {c}')
# ================= slides 1-2
for i, cs, nm in ((0, 14, '11М'), (1, 15, '11+1')):
    for r, k in KEY.items():
        lab = G[i][r][0]
        ok(G[i][r][1] == G[5][r][cs] and G[i][r][2] == G[6][r][cs], f's{i+1} {lab} != monthly {nm}')
        b, wv = v(i, r, 1), v(i, r, 2)
        if i == 0:
            bu_ = BU11.get(r) if G0[i][r][3] != '-' else None
            ok((G[i][r][3] == '-') if bu_ is None else near(v(i, r, 3), bu_), f's1 {lab} BU {G[i][r][3]} vs {bu_}')
            tg_ = TG11.get(r) if G0[i][r][4] != '-' else None
        else:
            bu_ = v0(i, r, 3); ok(G[i][r][3] == G0[i][r][3], f's2 {lab} BU year changed')
            tg_ = TGY.get(r) if G0[i][r][4] != '-' else None; ok(G[i][r][4] == G0[i][r][4], f's2 {lab} target year changed')
        if i == 0: ok((G[i][r][4] == '-') if tg_ is None else near(v(i, r, 4), tg_), f's1 {lab} target {G[i][r][4]} vs {tg_}')
        if k == 'm' or k == 'pk': continue
        chk_dev(i, r, 6, b, bu_, f's{i+1} {lab} vs BU'); chk_dev(i, r, 7, wv, bu_, f's{i+1} {lab} w vs BU')
        chk_dev(i, r, 8, b, tg_, f's{i+1} {lab} vs target'); chk_dev(i, r, 9, wv, tg_, f's{i+1} {lab} w vs target')
# ================= slide 3 (November)
R4 = {1: ('all', 'SN'), 2: ('all', 'S'), 3: ('all', 'N'), 4: ('E', 'SN'), 5: ('E', 'S'), 6: ('E', 'N'), 7: ('A', 'SN'), 8: ('A', 'S'), 9: ('A', 'N'), 10: ('M', 'S')}
mpe = rev['М+ поставщики на РН Еком'][10]
FN = {('all', 'S'): NB['tS'], ('all', 'N'): NB['tN'], ('E', 'S'): NB['eS'] - mpe, ('E', 'N'): NB['eN'], ('M', 'S'): mp, ('M', 'N'): 0}
FN[('A', 'S')], FN[('A', 'N')] = FN[('all', 'S')] - FN[('E', 'S')], FN[('all', 'N')] - FN[('E', 'N')]
grp = lambda rn: ('E' if str(rn).startswith('E-Commerce') else 'M' if 'М-плюс' in str(rn) else 'A' if str(rn).startswith('AdTech_') else 'X')
wo = openpyxl.load_workbook(OC, read_only=True, data_only=True)
PV = collections.Counter()
for r in wo['ПБО_Ноя'].iter_rows(min_row=3, values_only=True):
    if isinstance(r[4], (int, float)) and r[3]: PV[(grp(r[7]), 'N' if r[6] == 'Не поставщики' else 'S')] += r[4] / 1e6
gsum = lambda D, g, fs: sum(D[(x, f)] for x in (('E', 'A') if g == 'all' else (g,)) for f in fs)
for r, (g, fs) in R4.items():
    lab = G[2][r][0]; fa, pre, fc = sum(FN[(g, f)] for f in fs), gsum(PV, g, fs), v0(2, r, 1)
    ok(G[2][r][1] == G0[2][r][1], f's3 {lab} forecast changed')
    bo = MB[9][0]; mo_ = rev['М+ поставщики на РН Еком'][9]
    oc = {('all', 'S'): bo['tS'], ('all', 'N'): bo['tN'], ('E', 'S'): bo['eS'] - mo_, ('E', 'N'): bo['eN'], ('M', 'S'): bo['m'], ('M', 'N'): 0}
    oc[('A', 'S')], oc[('A', 'N')] = oc[('all', 'S')] - oc[('E', 'S')], oc[('all', 'N')] - oc[('E', 'N')]
    ok(near(v(2, r, 7), sum(oc[(g, f)] for f in fs)), f's3 {lab} October {G[2][r][7]} vs master')
    ok(near(v(2, r, 2), pre) and near(v(2, r, 2), v0(2, r, 4)), f's3 {lab} reconciliation 09.12')
    ok(near(v(2, r, 4), fa), f's3 {lab} fact {G[2][r][4]} vs {fa:.1f}')
    ok(near(v(2, r, 3), fa - pre), f's3 {lab} difference')
    ok(abs(v(2, r, 5) - pct(fa / fc)) <= 1 and near(v(2, r, 6), fa - fc), f's3 {lab} % / deviation')
for c in (1, 2, 4):
    ok(abs(v(2, 1, c) - v(2, 4, c) - v(2, 7, c)) <= 1.5, f's3 total != E-com + non-E-com, col {c}')
    for a, b_, d in ((1, 2, 3), (4, 5, 6), (7, 8, 9)): ok(abs(v(2, a, c) - v(2, b_, c) - v(2, d, c)) <= 1.5, f's3 row {a} T!=S+N col {c}')
ok(G[2][1][4] == G[5][2][11], 's3 November total != slide 6 November')
# ================= slide 4 (December as of 17.12)
ws = openpyxl.load_workbook(SVOD, read_only=True, data_only=True)
SU = [r for r in ws['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[0] in ('ШС', 'БОНУС') and isinstance(r[5], (int, float))]
ku = {str(r[4]) for r in SU}
DV = collections.Counter()
for r in SU: DV[(grp(r[2]), 'N' if r[6] == 'Не поставщик' else 'S', 'СУВД')] += r[5] / 1e6
for r in ws['PP'].iter_rows(min_row=4, values_only=True):
    if (r[0] or r[1]) and str(r[15]) not in ku:
        DV[(grp(r[16]), 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S', 'РР')] += (r[11] or 0) / 1e6
PLAN = {4: 1020, 5: 900, 6: 120}
for r, (g, fs) in R4.items():
    lab = G[3][r][0]; su, pp = gsum({(a, b_): DV[(a, b_, 'СУВД')] for a in 'EAMX' for b_ in 'SN'}, g, fs), gsum({(a, b_): DV[(a, b_, 'РР')] for a in 'EAMX' for b_ in 'SN'}, g, fs)
    fc = v0(3, r, 1); tot = su + pp
    ok(G[3][r][1] == G0[3][r][1], f's4 {lab} forecast changed')
    ok(near(v(3, r, 2), su) and near(v(3, r, 3), pp) and near(v(3, r, 4), tot), f's4 {lab} СУВД/РР/total')
    ok(abs(v(3, r, 5) - pct(tot / fc)) <= 1 and near(v(3, r, 6), tot - fc), f's4 {lab} % / deviation')
    if r in PLAN:
        ok(near(v(3, r, 7), PLAN[r]) and abs(v(3, r, 8) - pct(PLAN[r] / fc - 1)) <= 1 and near(v(3, r, 9), PLAN[r] - fc), f's4 {lab} plan')
    else: ok(G[3][r][7:10] == ['-', '-', '-'], f's4 {lab} plan cells')
    ok(G[3][r][10] == G[2][r][4], f's4 {lab} November ref != slide 3 fact')
# ================= slide 5 (E-com steps)
FT = e11['ФинТех']; NRE = e11['Доход e-com на не РН AdTech']; MK = e11['Маркировка на Еком по модели года']
T5 = G[4]
L = {T5[r][0]: r for r in range(len(T5)) if T5[r][0]}
m10 = sum(rev['М+ поставщики на РН Еком'][:10]); s10 = lambda k: sum(MB[m][0][k] for m in range(10))
for r, x in ((3, s10('eS') - m10), (4, s10('eN')), (6, m10), (8, s10('eS')), (9, s10('eN')), (11, sum(FT[:4])), (13, s10('eS')), (14, s10('eN') + sum(FT[:4]))):
    ok(near(v(4, r, 1), x), f's5 {T5[r][0]} 10М {T5[r][1]} vs master {x:.1f}')
for r in (2, 3, 4, 6, 7, 8, 9, 11, 12, 13, 14): ok(T5[r][8] == G0[4][r][8], f's5 {T5[r][0]} target changed')
r_nr, r_mk, r_tot = L['+ Доход e-com на не РН AdTech*'], L['+ Маркировка на Еком по модели года'], L['E-com с дополнительным доходом']
for c in (1, 2, 3, 4, 5, 6):
    g = lambda r: v(4, r, c) or 0
    for a, b_, d in ((2, 3, 4), (7, 8, 9), (12, 13, 14)): ok(abs(g(a) - g(b_) - g(d)) <= 1.5, f's5 T!=S+N row {a} col {c}')
    ok(abs(g(7) - g(2) - g(6)) <= 1.5 and abs(g(8) - g(3) - g(6)) <= 1.5, f's5 с М+ step col {c}')
    ok(abs(g(12) - g(7) - g(11)) <= 1.5 and abs(g(14) - g(9) - g(11)) <= 1.5, f's5 с финтехом step col {c}')
    ok(abs(g(r_tot) - g(12) - g(r_nr) - g(r_mk)) <= 1.5, f's5 доп. доход step col {c}')
for r in (2, 3, 4, 6, 7, 8, 9, 11, 12, 13, 14, r_nr, r_mk, r_tot):
    g = lambda c: v(4, r, c) or 0
    ok(abs(g(5) - g(1) - g(2) - g(3)) <= 1.5 and abs(g(6) - g(1) - g(2) - g(4)) <= 1.5, f's5 {T5[r][0]} 11+1 sums')
    if T5[r][8] not in ('-', ''):
        for c, cc in ((9, 5), (10, 6)): chk_dev(4, r, c, g(cc), g(8), f's5 {T5[r][0]} vs target')
ok(near(v(4, 2, 2), v(2, 4, 4)) and near(v(4, 3, 2), v(2, 5, 4)) and near(v(4, 4, 2), v(2, 6, 4)), 's5 Nov основной != slide 3 E-com fact')
ok(near(v(4, 7, 2), v(5, 5, 11)), 's5 Nov E-com с М+ != slide 6 РН E-com Nov')
ok(T5[2][3] == G[3][4][4] and T5[3][3] == G[3][5][4] and T5[4][3] == G[3][6][4], 's5 Dec 17.12 != slide 4 E-com total')
ok(T5[2][4] == G[3][4][7] and T5[3][4] == G[3][5][7] and T5[4][4] == G[3][6][7], 's5 Dec plan != slide 4 plan')
ok(near(v(4, 11, 1), sum(FT[:4])) and near(v(4, 11, 2), FT[4]) and near(v(4, 11, 3), FT[5]) and near(v(4, 11, 4), FT[5]) and near(v(4, 11, 5), FT[6], 1), 's5 fintech != 11a')
ok(near(v(4, r_nr, 1), sum(NRE[:4])) and near(v(4, r_nr, 2), NRE[4]) and near(v(4, r_nr, 3), NRE[5]) and near(v(4, r_nr, 5), NRE[6], 1), 's5 non-RN != 11a')
ok(near(v(4, r_mk, 3), MK[5]) and near(v(4, r_mk, 4), MK[5]) and near(v(4, r_mk, 5), MK[6]), 's5 marking != 11a')
ok(near(v(4, r_tot, 2), e11['Еком с дополнительным доходом'][4]), 's5 Nov total != 11a 688')
# ================= titles and texts
txt = lambda i: [sh.text_frame.text for sh in P.slides[i].shapes if sh.has_text_frame and sh.name == 'Текст 1'][0].replace('\xa0', ' ')
ok(txt(0) == 'Ключевые метрики КПЭ коммерции: 11М 2026' and txt(1) == 'Ключевые метрики КПЭ коммерции: 11+1 2026', 'titles 1-2')
ok(f'{G[2][1][4]} млн руб. = {G[2][1][5]} прогноза' in txt(2), f'title 3: {txt(2)}')
ok(f'{G[3][1][4]} млн руб. = {G[3][1][5]} прогноза' in txt(3), f'title 4: {txt(3)}')
ok(f'КПЭ {T5[2][5]} млн с декабрём на 17.12, {T5[2][6]} млн' in txt(4) and f'до {max(T5[r_tot][5], T5[r_tot][6], key=lambda s: num(s))} млн' in txt(4), f'title 5: {txt(4)}')
alltext = []
for i, sl in enumerate(P.slides):
    for sh in sl.shapes:
        t = sh.text_frame.text if sh.has_text_frame else (' | '.join(c.text for row in sh.table.rows for c in row.cells) if sh.has_table else '')
        alltext.append((i + 1, sh.name, t))
for i, name, t in alltext:
    ok('ранрейт' not in t.lower() and '10+2' not in t, f's{i} {name}: leftover «ранрейт» / «10+2»')
for i in (0, 1, 4, 6):                                                              # star -> footnote on the same slide
    stars = any('*' in t for j, n, t in alltext if j == i + 1 and n != 'Сноска не РН')
    notes = [t for j, n, t in alltext if j == i + 1 and n == 'Сноска не РН']
    ok(stars and notes and notes[0].startswith('* Суммы не на РН AdTech за ноябрь'), f's{i+1}: star / footnote')
bad = 0
for sl in P.slides:
    for sh in sl.shapes:
        tfs = [c.text_frame for row in sh.table.rows for c in row.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for ru in pa.runs:
                    if ru.text.strip(): bad += ru._r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr').get('lang') != ('ru-RU' if re.search('[А-Яа-яЁё]', ru.text) else 'en-US')
ok(bad == 0, f'{bad} runs with a wrong language')
ok(not P.core_properties.author and not P.core_properties.last_modified_by, 'file properties carry a name')
print(f'checks OK: {n_ok}, failed: {len(fails)}')
for f in fails: print('  FAIL', f)
