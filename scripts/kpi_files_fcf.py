"""FCF AdTech (строка 8 листа AdTech) в логике EBITDA для триггеров: без базы E-com.
Прогноз I8 = «FCF без базовой выручки e-comm» из Разводки PL (итого года), млрд.
Бюджет M8 = бюджет EBITDA триггера (M7) + Capex BU 2026 из мастера ('10 PL'), млрд.
J8 = I8/M8. Условие (D8), цель (N8) и цвет K8 не заданы - не заполняются.
Usage: python3 -I kpi_files_fcf.py PL.xlsx MASTER.xlsx KPI_IN KPI_OUT"""
import re, sys, zipfile, openpyxl
pl, master, kin, kout = sys.argv[1:5]
p = openpyxl.load_workbook(pl, data_only=True)['Сегментный PL']
assert p['A24'].value.startswith('FCF без базовой'), p['A24'].value
fcf = p['N24'].value / 1000
capex_bu = None
for r in openpyxl.load_workbook(master, read_only=True, data_only=True)['10 PL'].iter_rows(min_row=1, max_row=200, values_only=True):
    if r[1] == 'Capex':
        capex_bu = r[19] / 1e9; break
z = zipfile.ZipFile(kin)
x = z.read('xl/worksheets/sheet3.xml').decode()
m7 = float(re.search(r'<c r="M7"[^>]*><v>([^<]+)</v>', x).group(1))
bud = m7 + capex_bu
row = re.search(r'<row r="8"[^>]*>.*?</row>', x, re.S).group(0)
assert '<c r="I8" s="267"/>' in row and '<c r="J8" s="7"/>' in row and 'r="M8"' not in row
new = (row.replace('<c r="I8" s="267"/>', f'<c r="I8" s="267"><v>{fcf!r}</v></c>')
          .replace('<c r="J8" s="7"/>', f'<c r="J8" s="169"><f>I8/M8</f><v>{fcf/bud!r}</v></c>')
          .replace('</row>', f'<c r="M8" s="171"><v>{bud!r}</v></c></row>'))
x = x.replace(row, new)
with zipfile.ZipFile(kout, 'w', zipfile.ZIP_DEFLATED) as o:
    for i in z.infolist():
        o.writestr(i, x.encode() if i.filename == 'xl/worksheets/sheet3.xml' else z.read(i.filename))
print(f'I8={fcf:.5f} M8={bud:.5f} (M7 {m7} + Capex BU {capex_bu:.5f}) J8={fcf/bud:.4f}')
