"""Fill two files by the November pre-fact used for the KPI slides (KPI_Comm 10.12).

Numbers - master Master_AT_Oct_vF_Stress (Jan-Oct fact, December forecast, costs and Capex of November - forecast),
November revenue = pre-fact of the slides: preliminary bonus report on 09.12 ('ПБО_Ноя', 1 442,8 with M+) + income outside
БиП (1С, master forecast for November, 50,7). KPI as in the master '14 Триггеры' (scenario 3, full revenue):
EBITDA for KPI = Gross Revenue − E-com / Поставщики / База + OPEX (incl. Direct cost); Non-vendor = non-suppliers (increment).
November segments: E-com by РН of the report (suppliers / non-suppliers); base E-com = master (fixed by days); non-E-com
suppliers base = master forecast, the rest - increment; non-suppliers non-E-com = report + 1С.

1) Разводка PL по KPI 11+1: B:M rows of segments, costs, Capex - values (млн, 2 decimals as in the file); November column
   'Предфакт'; '10m' -> '11m' (Jan-Nov), YTG = December. openpyxl (the file has no shapes / links).
2) Прогнозы выполнения корп КПЭ: sheet 'AdTech' (year forecast and 11 months fact with targets) and the AdTech EBITDA rows on
   'Централиз. команда ОМНИ'. Written into the sheet XML (the file has shapes and 38 external links); cached values of the
   dependent formulas computed here with the same formulas.
Usage: python3 -I kpi_files_nov_prefact.py oc_0912.xlsx STRESS.xlsx PL_IN.xlsx PL_OUT.xlsx KPI_IN.xlsx KPI_OUT.xlsx
"""
import sys, re, zipfile, collections, openpyxl
from openpyxl.comments import Comment

OC, MASTER, PL_IN, PL_OUT, KPI_IN, KPI_OUT = sys.argv[1:7]
NOV, DEC = 10, 11
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
# ---------------- November pre-fact
wb = openpyxl.load_workbook(OC, read_only=True, data_only=True)
PBO = [r for r in wb['ПБО_Ноя'].iter_rows(min_row=3, values_only=True) if isinstance(r[4], (int, float)) and r[3]]
assert abs(sum(r[4] for r in PBO) / 1e6 - 1442.82) < 0.01
NV = collections.Counter()
for r in PBO: NV[(grp(r[7]), 'N' if r[6] == 'Не поставщики' else 'S')] += r[4] / 1e6
assert not NV[('не AdTech', 'S')] and not NV[('не AdTech', 'N')]
# ---------------- master (Stress)
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
import os
SRCNAME = os.path.splitext(os.path.basename(MASTER))[0]
NOV_LABEL = list(wm['10 PL'].iter_rows(min_row=3, max_row=3, min_col=5, max_col=16, values_only=True))[0][NOV]
COST_NOV = 'предфакт мастера (корп. PL, метка «ПРЕД»)' if NOV_LABEL == 'ПРЕД' else 'прогноз мастера (предфакта расходов нет)'
print('master', SRCNAME, 'Nov label', NOV_LABEL)
SD = {r[0]: [x or 0 for x in r[19:31]] for r in wm['13 Для слайда'].iter_rows(min_row=8, max_row=32, max_col=31, values_only=True) if r[0]}
adj = {r[1]: r[4:16] for r in wm['35 ADJ по сегментам'].iter_rows(min_row=1, max_row=20, max_col=16, values_only=True) if r[1]}
ONE_C = adj[[k for k in adj if str(k).startswith('Прогноз 1С')][0]][NOV]
tr = {i: r for i, r in enumerate(wm['14 Триггеры'].iter_rows(min_row=1, max_row=48, max_col=16, values_only=True), 1)}
assert tr[45][2].startswith('Таргет EBITDA') and tr[46][2].startswith('Таргет Non-vendor') and str(tr[9][8]).startswith('3.')
TG_E, TG_N = [x for x in tr[45][3:15]], [x for x in tr[46][3:15]]
assert abs(sum(TG_E) - 3383) < 0.01 and abs(tr[38][9] - (sum(SD['Gross Revenue']) - sum(SD['Еком/Поставщики/База']) + sum(SD['OPEX']))) < 0.01
SEG = ['Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
       'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент']
COST = ['PEX', 'Other PEX', 'Marketing (вкл. Direct cost)', 'Other OPEX', 'IT']
CAPEX = ['AT Platform', 'Instore digital']
M = {k: SD[k][:] for k in SEG + COST + CAPEX + ['OPEX', 'Gross Revenue']}
stress_nov = {k: M[k][NOV] for k in SEG}
M['Еком/Поставщики/Инкремент'][NOV] = NV[('E-com', 'S')] - M['Еком/Поставщики/База'][NOV]
M['Еком/Не поставщики/Инкремент'][NOV] = NV[('E-com', 'N')]
M['Не еком/Поставщики/Инкремент'][NOV] = NV[('AdTech', 'S')] + NV[('М+', 'S')] - M['Не еком/Поставщики/База'][NOV]
M['Не еком/Не поставщики/Инкремент'][NOV] = NV[('AdTech', 'N')] + NV[('М+', 'N')] + ONE_C
gross = [sum(M[k][m] for k in SEG) for m in range(12)]
assert abs(gross[NOV] - (sum(NV.values()) + ONE_C)) < 1e-6
assert all(abs(gross[m] - SD['Gross Revenue'][m]) < 0.01 for m in range(12) if m != NOV)
base = M['Еком/Поставщики/База']; opex = M['OPEX']
assert all(abs(opex[m] - sum(M[k][m] for k in COST)) < 0.02 for m in range(12))
kpi_e = [gross[m] - base[m] + opex[m] for m in range(12)]
kpi_n = [M['Еком/Не поставщики/Инкремент'][m] + M['Не еком/Не поставщики/Инкремент'][m] for m in range(12)]
E_YR, E_11, N_YR, N_11 = sum(kpi_e), sum(kpi_e[:11]), sum(kpi_n), sum(kpi_n[:11])
T_E11, T_N11 = sum(TG_E[:11]), sum(TG_N[:11])
print(f'Gross Nov {gross[NOV]:.2f} (stress {SD["Gross Revenue"][NOV]:.2f}); EBITDA KPI: Nov {kpi_e[NOV]:.2f}, 11M {E_11:.2f}, year {E_YR:.2f} (stress {tr[38][9]:.2f})')
print(f'Non-vendor: Nov {kpi_n[NOV]:.2f}, 11M {N_11:.2f}, year {N_YR:.2f} (stress {tr[39][9]:.2f}); targets 11M EBITDA {T_E11:.2f}, Non-vendor {T_N11:.2f}')

# ================= 1) Разводка PL по KPI 11+1
wp = openpyxl.load_workbook(PL_IN); ws = wp.active
LAB = {5: SEG[0], 6: SEG[1], 7: SEG[2], 8: SEG[3], 9: SEG[4], 10: SEG[5], 11: SEG[6], 12: SEG[7],
       14: 'PEX', 15: 'Other PEX', 16: 'Marketing (вкл. Direct cost)', 17: 'Other OPEX', 18: 'IT', 21: 'AT Platform', 22: 'Instore digital'}
assert [ws.cell(3, c).value.strip() for c in range(2, 14)] == ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
old = {}
for r, k in LAB.items():
    nm = (ws.cell(r, 1).value or '').strip(); exp = k.split(' (')[0] if r == 16 else k
    assert nm.replace(' ', '') == exp.replace(' ', '') or (r == 16 and nm == 'Marketing'), (r, nm, k)
    old[r] = [ws.cell(r, c).value for c in range(2, 14)]
    for m in range(12): ws.cell(r, 2 + m).value = round(M[k][m], 2)
assert ws['L2'].value == 'Прогноз' and ws['P3'].value == '10m'
ws['L2'] = 'Предфакт'; ws['P3'] = '11m'; ws['P2'] = 'Факт + предфакт'
for r in range(4, 40):
    f = ws.cell(r, 16).value
    if isinstance(f, str) and f.startswith('=SUM(') and f.endswith(f'K{r})'): ws.cell(r, 16).value = f.replace(f'K{r})', f'L{r})')
SRC = (f'Источник: {SRCNAME}, лист «13 Для слайда», столбцы T:AE (янв–окт факт, дек прогноз). Ноябрь выручки — '
       'предфакт слайдов КПЭ: предварительный бонусный отчёт на 09.12 (лист «ПБО_Ноя» сводной 12.09) + доходы вне БиП (прогноз 1С мастера, 50,7). '
       'Доход на не наших РН в выручку не включён.')
for a, txt in (('I5', SRC), ('J5', 'Ноябрь — предфакт: E-com по РН из бонусного отчёта (поставщики / не поставщики), база E-com — фикс мастера; '
                'не E-com поставщики: база — прогноз мастера, остальное — инкремент; не поставщики не E-com — отчёт + 1С (все не поставщики).'),
               ('I14', f'Источник: {SRCNAME}, «13 Для слайда»: PEX = строка 22, Other PEX = 23, Marketing (вкл. Direct cost) = 24, '
                f'Other OPEX = 25, IT = 26. Ноябрь расходов — {COST_NOV}.'),
               ('I21', f'Источник: {SRCNAME}, «13 Для слайда»: AT Platform = строка 29, Instore digital = 30. Ноябрь — прогноз.')):
    c = ws[a]; au = c.comment.author if c.comment else None
    c.comment = Comment(txt, au or 'AdTech'); c.comment.width, c.comment.height = 420, 160
wp.save(PL_OUT)

# ================= 2) Прогнозы выполнения корп КПЭ (XML)
def score(p, F, G, H, sF, sG, sH, G15):
    if p < F: return 0.0
    if p > H: return sH
    if p < G: return sF + (p - F) * (sG - sF) / (G - F)
    return G15 + (p - G) * (sH - sG) / (H - G)
B = lambda v: v / 1000                                              # млн -> млрд
vals = {}                                                           # sheet file -> {cell: (kind, value or formula)}
# AdTech sheet
A = {'I7': B(E_YR), 'I14': B(E_YR), 'I17': B(N_YR), 'G23': B(T_E11), 'F23': 0.92 * B(T_E11), 'H23': 1.25 * B(T_E11), 'I23': B(E_11),
     'G26': B(T_N11), 'F26': 0.8 * B(T_N11), 'H26': 1.2 * B(T_N11), 'I26': B(N_11)}
c_ = {}
c_['J7'] = A['I7'] / 3.383
for (iv, g, f, h, sf, sg, sh, w, rows) in ((A['I14'], 3.383, 3.11236, 4.22875, 0.5, 1, 1.5, 0.49, (15, 16, 16, 14)),
                                           (A['I17'], 1, 0.8, 1.2, 0.5, 1, 1.5, 0.21, (18, 19, 19, 17)),
                                           (A['I23'], A['G23'], 0.92, 1.25, 0.5, 1, 1.5, 0.49, (24, 25, 25, 23)),
                                           (A['I26'], A['G26'], 0.8, 1.2, 0.5, 1, 1.5, 0.21, (27, 28, 28, 26))):
    r_pct, r_sc, r_j, r_v = rows
    pct = 0 if iv < 0 else iv / g
    if r_v in (14, 17): F, G, H = (0.92, 1, 1.25) if r_v == 14 else (0.8, 1, 1.2)
    else: F, G, H = f, 1, h
    c_[f'I{r_pct}'] = pct; c_[f'I{r_sc}'] = score(pct, F, G, H, sf, sg, sh, 1); c_[f'J{r_sc}'] = c_[f'I{r_sc}'] * w
vals['AdTech'] = (A, c_)
# Централиз. команда ОМНИ: AdTech EBITDA rows (weight 0.175, min score 1)
CZ = {'I20': B(E_YR), 'F35': 0.92 * B(T_E11), 'G35': B(T_E11), 'H35': 1.25 * B(T_E11), 'I35': B(E_11)}
cz = {}
for iv, g, rp, rs in ((CZ['I20'], 3.383, 21, 22), (CZ['I35'], CZ['G35'], 36, 37)):
    pct = 0 if iv < 0 else iv / g
    cz[f'I{rp}'] = pct; cz[f'I{rs}'] = score(pct, 0.92, 1, 1.25, 1, 1, 1.5, 1); cz[f'J{rs}'] = cz[f'I{rs}'] * 0.175
vals['Централиз. команда ОМНИ'] = (CZ, cz)

z = zipfile.ZipFile(KPI_IN)
wbx = z.read('xl/workbook.xml').decode('utf-8'); rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
rmap = {a: b for a, b in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
rmap.update({b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
sheet_file = {n: 'xl/' + rmap[r].lstrip('/').replace('xl/', '') for n, r in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx)}
num = lambda v: repr(float(v))
new_xml = {}
for sheet, (inputs, cached) in vals.items():
    path = sheet_file[sheet]; x = z.read(path).decode('utf-8')
    for ref, v in inputs.items():                                    # empty styled cells -> value
        m = re.search(r'<c r="%s"((?: [a-z]+="[^"]*")*)/>' % ref, x); assert m, (sheet, ref)
        x = x.replace(m.group(0), f'<c r="{ref}"{m.group(1)}><v>{num(v)}</v></c>')
    for ref, v in cached.items():
        m = re.search(r'<c r="%s"((?: [a-z]+="[^"]*")*)>(<f[^>]*>.*?</f>|<f[^>]*/>)<v>[^<]*</v></c>' % ref, x); assert m, (sheet, ref)
        attrs = re.sub(r' t="e"', '', m.group(1))
        x = x.replace(m.group(0), f'<c r="{ref}"{attrs}>{m.group(2)}<v>{num(v)}</v></c>')
    new_xml[path] = x.encode('utf-8')
with zipfile.ZipFile(KPI_OUT, 'w') as zo:
    for it in z.infolist():
        data = new_xml.get(it.filename, z.read(it.filename))
        zo.writestr(it, data)
for sheet, (i, c) in vals.items():
    print(sheet, {k: round(v, 4) for k, v in i.items()}, {k: round(v, 4) for k, v in c.items()})
print('saved', PL_OUT, KPI_OUT)
