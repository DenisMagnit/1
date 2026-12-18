"""Разводка PL по KPI 11+1 and Прогнозы выполнения корп КПЭ: November fact by Master_AT_Nov_v6 (Jan-Nov ACT, Dec FC).

1) Разводка (user's v1): every month of revenue segments (rows 5-12), costs (14-18) and Capex (21-22) = master
   '13 Для слайда' columns T:AE, млн rounded to 0.01 as in the file. Labels: Nov 'Факт', 11m 'Факт'. Formulas untouched.
2) KPI file (user's 11_1 Предфакт): sheet 'AdTech' - year forecast (I7, I14, I17), Jan-Nov fact (I23, I26) and FCF (I8 =
   'FCF без базовой выручки e-comm' of the Разводка, year); 'Централиз. команда ОМНИ' - AdTech EBITDA (I20, I35).
   Targets / scales are not touched. Written into the sheet XML (the file has shapes, comments and external links); cached
   values of the dependent formulas computed here with the same formulas. Values are checked against master '14 Триггеры'.
Metadata: author names removed (core.xml), local path removed (workbook.xml absPath).
Usage: python3 -I kpi_files_nov_fact_v6.py MASTER.xlsx PL_IN PL_OUT KPI_IN KPI_OUT
"""
import sys, re, zipfile, openpyxl

MASTER, PL_IN, PL_OUT, KPI_IN, KPI_OUT = sys.argv[1:6]
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
lab3 = list(wm['10 PL'].iter_rows(min_row=3, max_row=3, min_col=5, max_col=16, values_only=True))[0]
assert list(lab3) == ['ACT'] * 11 + ['FC'], lab3
SD = {str(r[0]).strip(): [x or 0 for x in r[19:31]] for r in wm['13 Для слайда'].iter_rows(min_row=8, max_row=32, max_col=31, values_only=True) if r[0]}
TR = {i: r for i, r in enumerate(wm['14 Триггеры'].iter_rows(min_row=1, max_row=48, max_col=16, values_only=True), 1)}
assert TR[38][2] == 'EBITDA для КПЭ' and TR[39][2].startswith('Некоммерческие') and TR[22][8] == 'Факт Янв-Ноя 2026'

# ================= 1) Разводка
wb = openpyxl.load_workbook(PL_IN); ws = wb['Сегментный PL']
assert [ws.cell(3, c).value.strip() for c in range(2, 14)] == ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август',
                                                              'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
ROWS = {r: ws.cell(r, 1).value.strip() for r in range(5, 13)}
ROWS.update({14: 'PEX', 15: 'Other PEX', 16: 'Marketing (вкл. Direct cost)', 17: 'Other OPEX', 18: 'IT', 21: 'AT Platform', 22: 'Instore digital'})
for r, k in ROWS.items():
    nm = ws.cell(r, 1).value.strip()
    assert nm == k or (r == 16 and nm == 'Marketing'), (r, nm, k)
log, V = [], {}
for r, k in ROWS.items():
    V[r] = []
    for m in range(12):
        new = round(SD[k][m], 2); c = ws.cell(r, 2 + m); old = c.value
        if abs((old or 0) - new) > 0.004: log.append((k, ws.cell(3, 2 + m).value, old, new))
        c.value = new; V[r].append(new)
assert ws['L2'].value in ('Факт', 'Предфакт') and ws['P3'].value == '11m' and ws['M2'].value == 'Прогноз'
ws['L2'] = 'Факт'; ws['P2'] = 'Факт'
wb.properties.creator = None; wb.properties.lastModifiedBy = None
wb.save(PL_OUT)
print('Разводка: cells changed', len(log))
for x in log: print('   ', x)
seg = lambda m: sum(V[r][m] for r in range(5, 13)); opex = lambda m: sum(V[r][m] for r in range(14, 19))
capex = lambda m: V[21][m] + V[22][m]; base = lambda m: V[5][m]
E_KPI = [seg(m) - base(m) + opex(m) for m in range(12)]                  # = row 32 'EBITDA без базы E-comm'
N_KPI = [V[8][m] + V[12][m] for m in range(12)]                           # = row 27 non-vendor
FCF = sum(seg(m) + opex(m) + capex(m) - base(m) for m in range(12))       # = N24 'FCF без базовой выручки e-comm'
for a, b in ((sum(E_KPI), TR[38][9]), (sum(E_KPI[:11]), TR[38][8]), (sum(N_KPI), TR[39][9]), (sum(N_KPI[:11]), TR[39][8])):
    assert abs(a - b) < 0.1, (a, b)                                       # rounding of 0.01 x 12 months x 14 rows
print(f'EBITDA KPI year {sum(E_KPI):.2f} (master {TR[38][9]:.2f}), 11M {sum(E_KPI[:11]):.2f} ({TR[38][8]:.2f}); '
      f'Non-vendor year {sum(N_KPI):.2f} ({TR[39][9]:.2f}), 11M {sum(N_KPI[:11]):.2f} ({TR[39][8]:.2f}); FCF w/o base {FCF:.2f}')

# ================= 2) KPI file (XML)
def score(p, F, G, H, sF, sG, sH):
    if p < F: return 0.0
    if p > H: return sH
    if p < G: return sF + (p - F) * (sG - sF) / (G - F)
    return sG + (p - G) * (sH - sG) / (H - G)
B = lambda v: v / 1000                                                      # млн -> млрд (as the master '14 Триггеры' I14 etc.)
E_YR, E_11, N_YR, N_11 = B(TR[38][9]), B(TR[38][8]), B(TR[39][9]), B(TR[39][8])
assert abs(E_YR - TR[14][8]) < 1e-9 and abs(E_11 - TR[23][8]) < 1e-9 and abs(N_YR - TR[17][8]) < 1e-9 and abs(N_11 - TR[26][8]) < 1e-9

z = zipfile.ZipFile(KPI_IN)
wbx = z.read('xl/workbook.xml').decode('utf-8'); rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
rmap = {}
for m in re.finditer(r'<Relationship [^>]*>', rels):
    t = m.group(0); rmap[re.search(r'Id="([^"]+)"', t).group(1)] = re.search(r'Target="([^"]+)"', t).group(1)
sheet_file = {n: 'xl/' + rmap[r].lstrip('/').replace('xl/', '') for n, r in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx)}
num = lambda v: repr(float(v))

def cell_val(x, ref):
    return float(re.search(r'<c r="%s"[^>]*>(?:<f[^>]*>[^<]*</f>|<f[^>]*/>)?<v>([^<]+)</v>' % ref, x).group(1))

def put_value(x, ref, v):                                                   # existing value cell (or empty styled cell)
    m = re.search(r'<c r="%s"((?: [a-z]+="[^"]*")*)(?:/>|><v>[^<]*</v></c>)' % ref, x); assert m, ref
    attrs = re.sub(r' t="[^"]*"', '', m.group(1))
    return x.replace(m.group(0), f'<c r="{ref}"{attrs}><v>{num(v)}</v></c>')

def put_cache(x, ref, v):                                                   # formula cell: keep the formula, new cached value
    m = re.search(r'<c r="%s"((?: [a-z]+="[^"]*")*)>(<f[^>]*>[^<]*</f>|<f[^>]*/>)<v>[^<]*</v></c>' % ref, x); assert m, ref
    attrs = re.sub(r' t="[^"]*"', '', m.group(1))
    return x.replace(m.group(0), f'<c r="{ref}"{attrs}>{m.group(2)}<v>{num(v)}</v></c>')

new_xml, report = {}, []
# --- AdTech
p = sheet_file['AdTech']; x = z.read(p).decode('utf-8')
g = {k: cell_val(x, k) for k in ('M7', 'G14', 'F15', 'G15', 'H15', 'F16', 'G16', 'H16', 'D14', 'G17', 'F18', 'G18', 'H18', 'F19', 'G19', 'H19', 'D17',
                                  'G23', 'F24', 'G24', 'H24', 'F25', 'G25', 'H25', 'D23', 'G26', 'F27', 'G27', 'H27', 'F28', 'G28', 'H28', 'D26')}
assert abs(g['G23'] - B(TR[40][8])) < 1e-9 and abs(g['G26'] - B(TR[41][8])) < 1e-9, 'targets of the file differ from the master'
old = {k: cell_val(x, k) for k in ('I7', 'I8', 'I14', 'I17', 'I23', 'I26')}
inp = {'I7': E_YR, 'I14': E_YR, 'I17': N_YR, 'I23': E_11, 'I26': N_11, 'I8': B(FCF)}
cache = {'J7': inp['I7'] / g['M7']}
for iv, gr, pr, sr, wr in (('I14', 'G14', 'I15', 'I16', 'D14'), ('I17', 'G17', 'I18', 'I19', 'D17'),
                           ('I23', 'G23', 'I24', 'I25', 'D23'), ('I26', 'G26', 'I27', 'I28', 'D26')):
    v = inp[iv]; pct = 0 if v < 0 else v / g[gr]; r1, r2 = int(pr[1:]), int(sr[1:])
    sc = score(pct, g[f'F{r1}'], g[f'G{r1}'], g[f'H{r1}'], g[f'F{r2}'], g[f'G{r2}'], g[f'H{r2}'])
    cache[pr] = pct; cache[sr] = sc; cache[f'J{r2}'] = sc * g[wr]
for k, v in inp.items(): x = put_value(x, k, v)
for k, v in cache.items(): x = put_cache(x, k, v)
new_xml[p] = x.encode('utf-8')
report += [('AdTech', k, old[k], inp[k]) for k in inp]
# --- Централиз. команда ОМНИ: AdTech EBITDA rows
p = sheet_file['Централиз. команда ОМНИ']; x = z.read(p).decode('utf-8')
assert '<c r="F20"' in x and re.search(r'<c r="I20"[^>]*><v>', x) and re.search(r'<c r="I35"[^>]*><v>', x)
c = {k: cell_val(x, k) for k in ('G20', 'F21', 'G21', 'H21', 'F22', 'G22', 'H22', 'D20', 'G35', 'F36', 'G36', 'H36', 'F37', 'G37', 'H37', 'D35')}
assert abs(c['G35'] - g['G23']) < 1e-9
old = {k: cell_val(x, k) for k in ('I20', 'I35')}
inp2 = {'I20': E_YR, 'I35': E_11}
cache2 = {}
for iv, gr, pr, sr, wr in (('I20', 'G20', 'I21', 'I22', 'D20'), ('I35', 'G35', 'I36', 'I37', 'D35')):
    v = inp2[iv]; pct = 0 if v < 0 else v / c[gr]; r1, r2 = int(pr[1:]), int(sr[1:])
    sc = score(pct, c[f'F{r1}'], c[f'G{r1}'], c[f'H{r1}'], c[f'F{r2}'], c[f'G{r2}'], c[f'H{r2}'])
    cache2[pr] = pct; cache2[sr] = sc; cache2[f'J{r2}'] = sc * c[wr]
for k, v in inp2.items(): x = put_value(x, k, v)
for k, v in cache2.items(): x = put_cache(x, k, v)
new_xml[p] = x.encode('utf-8')
report += [('Централиз.', k, old[k], inp2[k]) for k in inp2]
# --- metadata: no names, no local path
core = z.read('docProps/core.xml').decode('utf-8')
core = re.sub(r'<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>', core)
core = re.sub(r'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>', core)
new_xml['docProps/core.xml'] = core.encode('utf-8')
new_xml['xl/workbook.xml'] = re.sub(r'<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath [^>]*/></mc:Choice></mc:AlternateContent>',
                                    '', wbx).encode('utf-8')
with zipfile.ZipFile(KPI_OUT, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in z.infolist():
        zo.writestr(it, new_xml.get(it.filename, z.read(it.filename)))
for s, k, o, n in report: print(f'{s:11} {k}: {o:.5f} -> {n:.5f}')
print('AdTech caches', {k: round(v, 5) for k, v in cache.items()})
print('Централиз. caches', {k: round(v, 5) for k, v in cache2.items()})
print('saved', PL_OUT, KPI_OUT)
