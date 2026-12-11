"""БДР AdTech 2027: block 'Сервисные услуги' cleared (user, 11.12: services are allocated centrally, colleagues load them).

Every input cell (level 'list', Jan-Dec) between 'Сервисные услуги' (AC.PL.01508) and 'EBITDA после Сервисных услуг'
(AC.PL.01534) is emptied, as in the original template. Formulas are kept; their cached values are replaced by recalculated
ones where they change (services block, 'EBITDA после Сервисных услуг' and the rows below it), so totals read right without
Excel. Everything else in the file stays byte-identical. Revenue is not re-fitted: EBITDA после Сервисных = EBITDA.
Usage: python3 -I bdr_2027_no_services.py IN.xlsx RECALCULATED_COPY.xlsx OUT.xlsx
  RECALCULATED_COPY: made by this script on the first run (mode 'prep'), recalculated with LibreOffice, then passed back:
  python3 -I bdr_2027_no_services.py prep IN.xlsx COPY.xlsx  ->  recalc.py COPY.xlsx  ->  python3 -I bdr_2027_no_services.py IN.xlsx COPY.xlsx OUT.xlsx
"""
import sys, re, zipfile, openpyxl

SHEET = 'xl/worksheets/sheet1.xml'
def service_inputs(ws):
    row = {(ws.cell(r, 3).value or '').strip(): r for r in range(4, ws.max_row + 1)}
    r0, r1 = row['AC.PL.01508'], row['AC.PL.01534']
    assert ws.cell(r0, 2).value.strip() == 'Сервисные услуги' and ws.cell(r1, 2).value.strip() == 'EBITDA после Сервисных услуг'
    refs = []
    for r in range(r0 + 1, r1):
        if (ws.cell(r, 4).value or '').strip() != 'list': continue
        for c in range(10, 22):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.startswith('='): raise SystemExit(f'formula in an input row: {ws.cell(r, c).coordinate}')
            if v is not None: refs.append(ws.cell(r, c).coordinate)
    return refs
if sys.argv[1] == 'prep':
    IN, COPY = sys.argv[2:4]
    wb = openpyxl.load_workbook(IN); ws = wb['Итого']
    refs = service_inputs(ws)
    for ref in refs: ws[ref].value = None
    wb.save(COPY); print('inputs cleared in the copy:', len(refs)); sys.exit()
IN, COPY, OUT = sys.argv[1:4]
wf = openpyxl.load_workbook(IN)['Итого']
old = openpyxl.load_workbook(IN, data_only=True)['Итого']
new = openpyxl.load_workbook(COPY, data_only=True)['Итого']
refs = set(service_inputs(wf))
num = lambda v: repr(float(v)) if not float(v).is_integer() else str(int(v))
cached = {}
for row in wf.iter_rows():
    for c in row:
        if isinstance(c.value, str) and c.value.startswith('=') or (c.data_type == 'f'):
            a, b = old[c.coordinate].value, new[c.coordinate].value
            if isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) > 1e-6: cached[c.coordinate] = num(b)
x = zipfile.ZipFile(IN).read(SHEET).decode('utf-8')
n_clear = 0
def clear(m):
    global n_clear
    if m.group(1) not in refs: return m.group(0)
    n_clear += 1
    return f'<c r="{m.group(1)}"{m.group(2)}/>'
x = re.sub(r'<c r="([A-Z]+[0-9]+)"((?: [a-z]+="[^"]*")*)><v>[^<]*</v></c>', clear, x)
assert n_clear == len(refs), (n_clear, len(refs))
n_v = 0
def put_cached(m):
    global n_v
    ref = m.group(1)
    if ref not in cached: return m.group(0)
    n_v += 1
    return m.group(0)[:m.start(3) - m.start(0)] + cached[ref] + m.group(0)[m.end(3) - m.start(0):]
x = re.sub(r'<c r="([A-Z]+[0-9]+)"[^>]*>(<f[^>]*/>|<f[^>]*>[^<]*</f>)<v>([^<]*)</v></c>', put_cached, x)
assert n_v == len(cached), (n_v, len(cached))
with zipfile.ZipFile(IN) as zin, zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        zout.writestr(item, x.encode('utf-8') if item.filename == SHEET else zin.read(item.filename))
print('inputs cleared', n_clear, '| cached values updated', n_v)
rows = sorted({int(re.sub(r'[A-Z]+', '', r)) for r in cached})
print('rows with changed totals:', rows)
