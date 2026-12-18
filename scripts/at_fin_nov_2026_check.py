"""Check of AT_FIN_NOV_2026: numbers against Master_AT_Nov_v6 by an independent path ('10 PL' rows, '12 Сегменты'), consistency between
slides, chart caches, leftovers of the October deck, language and file properties.
Usage: python3 -I at_fin_nov_2026_check.py DECK.pptx OCT_DECK.pptx MASTER_v6.xlsx
"""
import sys, re, openpyxl
from pptx import Presentation

DECK, OLD, MASTER = sys.argv[1:4]
fails, n_ok = [], 0
def ok(c, msg):
    global n_ok
    if c: n_ok += 1
    else: fails.append(msg)
def num(t):
    t = t.replace('\xa0', ' ').strip()
    if t in ('-', ''): return 0.0
    neg = t.startswith('(') or t.startswith('-')
    v = float(re.sub(r'[^0-9]', '', t) or 0)
    return -v if neg else v
near = lambda a, b, tol=1.01: abs(a - b) <= tol
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
PL = {}
for i, r in enumerate(wb['10 PL'].iter_rows(min_row=4, max_row=95, max_col=36, values_only=True), 4):
    PL[i] = ([(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[4:16]], [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[24:36]])
SGR = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=8, max_row=35, max_col=14, values_only=True) if r[1]}
SEGN = ['Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
        'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент']
SEG = {k: [x or 0 for x in r[2:14]] for k, r in ((r[1], r) for r in wb['12 Сегменты'].iter_rows(min_row=28, max_row=35, max_col=14, values_only=True))}
RSK = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=60, max_row=67, max_col=14, values_only=True)}
gross = PL[22][0]; ebitda = PL[66][0]; capex = PL[74][0]; fcf = PL[75][0]; risk = PL[89][0]
opex_dc = [PL[65][0][m] + PL[25][0][m] for m in range(12)]                # OPEX incl. Direct cost
ok(all(abs(gross[m] + opex_dc[m] - ebitda[m]) < 1e-6 for m in range(12)), 'master: Gross + OPEX != EBITDA')
ok(all(abs(sum(SEG[k][m] for k in SEGN) - gross[m]) < 1e-6 for m in range(12)), 'master: segments != Gross')
ok(all(abs(sum(RSK[k][m] for k in SEGN) - risk[m]) < 1e-6 for m in range(12)), 'master: risk segments != 10 PL risk')
P, P0 = Presentation(DECK), Presentation(OLD)
T = lambda i, k=0: [sh for sh in P.slides[i].shapes if sh.has_table][k].table
G = lambda t: [[c.text for c in row.cells] for row in t.rows]
txt = lambda i: ' '.join(sh.text_frame.text for sh in P.slides[i].shapes if sh.has_text_frame)
# ---- slides 1-2 untouched
for i in (0, 1):
    a = [(sh.name, sh.text_frame.text if sh.has_text_frame else '|'.join(c.text for r_ in sh.table.rows for c in r_.cells) if sh.has_table else '') for sh in P.slides[i].shapes]
    b = [(sh.name, sh.text_frame.text if sh.has_text_frame else '|'.join(c.text for r_ in sh.table.rows for c in r_.cells) if sh.has_table else '') for sh in P0.slides[i].shapes]
    ok(a == b, f'slide {i + 1} changed')
# ---- PL tables: slide 5 (Nov), 6 (11М), 11-12 (months)
ROWV = {'Incremental Revenue': lambda m: sum(SEG[k][m] for k in SEGN[1::2]), 'Non-vendor Revenue': lambda m: sum(SEG[k][m] for k in SEGN[2:4] + SEGN[6:8]),
        'E-com Revenue': lambda m: sum(SEG[k][m] for k in SEGN[0:4]), 'Non-E-com Revenue': lambda m: sum(SEG[k][m] for k in SEGN[4:8]),
        'Gross Revenue': lambda m: gross[m], 'OPEX': lambda m: opex_dc[m], 'PEX': lambda m: PL[34][0][m], 'Other PEX': lambda m: PL[44][0][m],
        'Marketing': lambda m: PL[53][0][m] + PL[25][0][m], 'Other OPEX': lambda m: PL[64][0][m], 'IT': lambda m: PL[55][0][m], 'EBITDA': lambda m: ebitda[m],
        'CAPEX': lambda m: capex[m], 'AT Platform': lambda m: PL[72][0][m] + PL[73][0][m], 'In-store digital': lambda m: sum(PL[i][0][m] for i in range(67, 72)),
        'FCF': lambda m: fcf[m], 'Increment EBITDA': lambda m: ebitda[m] - SEG[SEGN[0]][m] - SEG[SEGN[4]][m]}
ROWR = {'Incremental Revenue': SEGN[1::2], 'Non-vendor Revenue': SEGN[2:4] + SEGN[6:8], 'E-com Revenue': SEGN[0:4], 'Non-E-com Revenue': SEGN[4:8],
        'Gross Revenue': SEGN, 'EBITDA': SEGN, 'FCF': SEGN, 'Increment EBITDA': SEGN[1::2]}
BUP = {'Gross Revenue': [22], 'OPEX': [65, 25], 'PEX': [34], 'Other PEX': [44], 'Marketing': [53, 25], 'Other OPEX': [64], 'IT': [55], 'EBITDA': [66],
       'CAPEX': [74], 'AT Platform': [72, 73], 'In-store digital': list(range(67, 72)), 'FCF': [75]}
def rows_of(t):
    out, seg_i = [], 0
    for r in range(1, len(t.rows)):
        lab = t.cell(r, 0).text.strip()
        if lab in ('Поставщики/База', 'Поставщики/Инкремент', 'Не поставщики/База', 'Не поставщики/Инкремент'):
            out.append((r, ('SEG', SEGN[seg_i]))); seg_i += 1
        else: out.append((r, ('ROW', lab)))
    return out
def val(key, ms, w=False):
    kind, k = key
    if kind == 'SEG': return sum(SEG[k][m] + (RSK[k][m] if w else 0) for m in ms)
    return sum(ROWV[k](m) + (sum(RSK[s][m] for s in ROWR.get(k, [])) if w else 0) for m in ms)
for i, ms, tag in ((4, [10], 'Ноя'), (5, list(range(11)), '11М')):
    t = T(i)
    for r, key in rows_of(t):
        lab = key[1]
        if key[0] == 'ROW' and lab not in ROWV:
            base = {'Доход не РН AdTech': None, 'Gross Revenue вкл. не РН AdTech': 'Gross Revenue', 'EBITDA вкл. не РН AdTech': 'EBITDA',
                    'FCF вкл. не РН AdTech': 'FCF', 'Increment EBITDA вкл. не РН AdTech': 'Increment EBITDA'}[lab]
            a = sum(risk[m] for m in ms) if base is None else val(('ROW', base), ms, True)
            ok(near(num(t.cell(r, 2).text), a), f's{i + 1} {lab} {t.cell(r, 2).text} vs {a:.1f}')
            continue
        a = val(key, ms)
        ok(near(num(t.cell(r, 2).text), a), f's{i + 1} {lab} ACT {t.cell(r, 2).text} vs {a:.1f}')
        b = num(t.cell(r, 1).text)
        if lab in BUP: ok(near(b, sum(sum(PL[j][1][m] for j in BUP[lab]) for m in ms)), f's{i + 1} {lab} BU {t.cell(r, 1).text}')
        ok(near(num(t.cell(r, 4).text), num(t.cell(r, 2).text) - b, 1.01), f's{i + 1} {lab} delta')
for i, w in ((10, False), (11, True)):
    t = T(i)
    for r, key in rows_of(t):
        mv = [val(key, [m], w) for m in range(12)]
        for c, v in ((1, sum(mv[:10])), (2, mv[10]), (3, sum(mv[:11])), (4, mv[11]), (6, sum(mv))):
            ok(near(num(t.cell(r, c).text), v), f's{i + 1} {key[1]} col {c}: {t.cell(r, c).text} vs {v:.1f}')
        ok(near(num(t.cell(r, 8).text), num(t.cell(r, 6).text) - num(t.cell(r, 7).text), 1.01), f's{i + 1} {key[1]} FC vs BU')
# cross-slide: slide 5 = Nov column of slide 11, slide 6 = 11М column
for r in range(1, 26):
    ok(T(4).cell(r, 2).text.strip() == T(10).cell(r, 2).text.strip(), f'slide 5 vs 11 row {r}')
    ok(T(5).cell(r, 2).text.strip() == T(10).cell(r, 3).text.strip(), f'slide 6 vs 11 row {r}')
# ---- slide 3 KPI
tr = wb['14 Триггеры']; kt = T(2, 0); et = T(2, 1)
ok(kt.cell(0, 4).text == 'Факт 11м 2026', 'slide 3 header')
for (r, c), a in {(2, 8): 'I23', (5, 8): 'I26', (2, 15): 'I14', (5, 15): 'I17', (2, 4): 'F23', (2, 5): 'G23', (2, 6): 'H23', (5, 4): 'F26', (5, 5): 'G26', (5, 6): 'H26'}.items():
    ok(near(float(kt.cell(r, c).text.replace(',', '.')), tr[a].value, 0.006), f'slide 3 {a}')
ok(near(num(et.cell(8, 2).text), tr['I23'].value * 1000), 'slide 3 EBITDA YTD = KPI')
ok(near(num(et.cell(8, 2).text), num(T(5).cell(20, 2).text) - num(T(5).cell(6, 2).text)), 'slide 3 EBITDA = slide 6 EBITDA − e-com base')
# ---- slide 4 cards
t4 = txt(3).replace('\xa0', ' ')
for v in (ebitda[10], ebitda[10] + risk[10], sum(ebitda[:11]), sum(ebitda[:11]) + sum(risk[:11]), sum(ebitda), sum(ebitda) + sum(risk)):
    ok(f'{int(v + 0.5):,}'.replace(',', ' ') in t4, f'slide 4: {v:.1f} missing')
ok('Ноябрь 2026' in t4 and '11М 2026' in t4 and '(11+1)' in t4, 'slide 4 headers')
# ---- slides 7-10 directions
DIRR = {'APP': [5, 6], 'MIP': [7], 'Magnit Market': [8], 'DMP+Analytics': [9], 'DMP+Online': [10, 11], 'Instore digital': [12, 13], 'POSM': [14, 15],
        'Other': [16, 17], 'Кроссформатные пакеты': [18, 19], 'М+ поставщики': [20, 21], 'Gross Revenue': [22],
        'DMP (Online, Analytics)': [9, 10, 11], 'Пакеты и POSM': [14, 15, 18, 19], 'MIP и Magnit Market': [7, 8]}
DIRK = {'APP': [78], 'MIP': [79], 'Magnit Market': [80], 'DMP+Analytics': [81], 'DMP+Online': [82], 'Instore digital': [83], 'POSM': [84], 'Other': [85],
        'Кроссформатные пакеты': [86], 'М+ поставщики': [87], 'Gross Revenue': [89], 'DMP (Online, Analytics)': [81, 82], 'Пакеты и POSM': [84, 86], 'MIP и Magnit Market': [79, 80]}
dv = lambda k, m, w: sum(PL[j][0][m] for j in DIRR[k]) + (sum(PL[j][0][m] for j in DIRK[k]) if w else 0)
for i, w in ((6, False), (7, True), (8, False), (9, True)):
    for k_t, t in enumerate([sh.table for sh in P.slides[i].shapes if sh.has_table]):
        hdr = [c.text for c in t.rows[0].cells]
        for r in range(1, len(t.rows)):
            lab = t.cell(r, 0).text
            if lab not in DIRR: continue
            mv = [dv(lab, m, w) for m in range(12)]
            if i in (6, 7) and k_t == 0: cols = {1: mv[9], 2: mv[10], 4: sum(mv[:11])}
            elif i in (6, 7): cols = {1: sum(mv[:11]), 2: mv[11], 4: sum(mv)}
            elif k_t == 0: cols = {1: sum(mv[:10]), 2: mv[10], 3: sum(mv[:11]), 4: mv[11], 6: sum(mv)}
            else: continue
            for c, v in cols.items(): ok(near(num(t.cell(r, c).text), v), f's{i + 1} t{k_t} {lab} [{hdr[c]}] {t.cell(r, c).text} vs {v:.1f}')
    ok('Instore digital 2.0' not in txt(i) and all('Instore digital 2.0' != c.text for sh in P.slides[i].shapes if sh.has_table for row in sh.table.rows for c in row.cells), f's{i + 1}: Instore 2.0 left')
# slide 9/10 small tables and non-RN rows
for i, w in ((8, False), (9, True)):
    st = [sh.table for sh in P.slides[i].shapes if sh.has_table][1]
    for c, ms in ((1, [9]), (2, [10]), (3, [11]), (5, list(range(11))), (6, list(range(12)))):
        ok(near(num(st.cell(1, c).text), sum(PL[22][1][m] for m in ms)), f's{i + 1} small BU col {c}')
        ok(near(num(st.cell(2, c).text), sum(gross[m] + (risk[m] if w else 0) for m in ms)), f's{i + 1} small fact col {c}')
    bt = [sh.table for sh in P.slides[i].shapes if sh.has_table][0]
    ok(near(num(bt.cell(len(bt.rows) - 1, 6).text), sum(risk)), f's{i + 1} non-RN year')
# ---- charts
for i, w in ((6, False), (7, True)):
    ch = [sh for sh in P.slides[i].shapes if sh.has_chart][0].chart
    cats = list(ch.plots[0].categories)
    ok(cats == ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', ' ', 'Дек'], f's{i + 1} chart categories {cats}')
    sers = list(ch.plots[0].series)
    tot = [sum((s.values[j] or 0) for s in sers[:4]) for j in range(13)]
    for j, m in enumerate(list(range(11)) + [None, 11]):
        if m is None: continue
        ok(near(tot[j], gross[m] + (risk[m] if w else 0), 0.3), f's{i + 1} chart month {m + 1}')
    xml = ch._chartSpace.xml
    lbls = re.findall(r'<c:dLbl><c:idx val="(\d+)"/><c:tx><c:rich>.*?(?:<a:t>([^<]*)</a:t>)?.*?</c:rich>', xml, flags=re.S)
    for idx, t_ in lbls:
        j = int(idx)
        if j == 11: ok(not t_, f's{i + 1} gap label'); continue
        m = j if j < 11 else 11
        ok(t_.replace('\xa0', ' ') == f'{int(gross[m] + (risk[m] if w else 0) + 0.5):,}'.replace(',', ' '), f's{i + 1} total label {j}: {t_}')
for i, w in ((12, False), (13, True)):
    ch = [sh for sh in P.slides[i].shapes if sh.has_chart][0].chart
    s = list(ch.plots[0].series)
    g = [round(gross[m] + (risk[m] if w else 0)) for m in range(12)]
    ok(list(s[0].values)[:11] == g[:11] and s[0].values[11] is None, f's{i + 1} fact line')
    ok(list(s[1].values)[10:] == g[10:] and all(v is None for v in list(s[1].values)[:10]), f's{i + 1} forecast line')
    ok(list(s[2].values) == [round(PL[22][1][m]) for m in range(12)], f's{i + 1} budget line')
    t = txt(i).replace('\xa0', ' ')
    ok(f'{int(sum(gross) + (sum(risk) if w else 0) - sum(PL[22][1]) + 0.5):,}'.replace(',', ' ') in t and 'факт 11М' in t, f's{i + 1} comment total')
# ---- leftovers, language, properties
for i in range(2, 14):
    t = txt(i) + ' '.join(c.text for sh in P.slides[i].shapes if sh.has_table for row in sh.table.rows for c in row.cells)
    for bad in ('10+2', 'Ноя FC', '9М 2026', 'Октябрь', 'Ноя–Дек', 'за октябрь', '10М 2026 MAGNIT', 'факт 10М', 'Сен 2026'):
        ok(bad not in t, f's{i + 1}: leftover «{bad}»')
bad = 0
for sl in P.slides:
    for sh in sl.shapes:
        tfs = [c.text_frame for row in sh.table.rows for c in row.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for ru in pa.runs:
                    rp = ru._r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr')
                    if ru.text.strip(): bad += (rp is None or rp.get('lang') != ('ru-RU' if re.search('[А-Яа-яЁё]', ru.text) else 'en-US'))
ok(bad == 0, f'{bad} runs with a wrong language')
ok(not P.core_properties.author and not P.core_properties.last_modified_by, 'file properties carry a name')
print(f'checks OK: {n_ok}, failed: {len(fails)}')
for f in fails[:40]: print('  FAIL', f)
