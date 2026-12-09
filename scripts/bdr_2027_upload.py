"""Upload version of the БДР template: the original template file with our numbers only, no extra sheet, no links.

Takes the original template and writes into its sheet XML directly (everything else stays byte-identical):
  - input rows (level 'list'), Jan-Dec: values from the filled workbook (bdr_2027_fill.py output, recalculated);
  - formula cells: formulas kept, cached values replaced by the recalculated ones, so totals read right without Excel.
Usage: python3 -I bdr_2027_upload.py TEMPLATE.xlsx FILLED_RECALCULATED.xlsx OUT.xlsx
"""
import sys, re, zipfile, openpyxl

TPL, FILLED, OUT = sys.argv[1:4]
SHEET = 'xl/worksheets/sheet1.xml'
wf = openpyxl.load_workbook(FILLED)['Итого']                       # formulas
wv = openpyxl.load_workbook(FILLED, data_only=True)['Итого']        # values (recalculated)
wt = openpyxl.load_workbook(TPL)
assert wt.sheetnames == ['Итого']
num = lambda v: repr(float(v)) if not float(v).is_integer() else str(int(v))
inputs, cached = {}, {}
for row in wf.iter_rows():
    for c in row:
        if isinstance(c.value, str) and c.value.startswith('='):
            v = wv[c.coordinate].value
            if isinstance(v, (int, float)): cached[c.coordinate] = num(v)
        elif isinstance(c.value, (int, float)) and 4 <= c.row and 10 <= c.column <= 21:
            assert (wf.cell(c.row, 4).value or '').strip() == 'list', c.coordinate
            assert wt['Итого'][c.coordinate].value is None, c.coordinate
            inputs[c.coordinate] = num(c.value)
x = zipfile.ZipFile(TPL).read(SHEET).decode('utf-8')
n_in = n_v = 0
def put_input(m):
    global n_in
    ref = m.group(1)
    if ref not in inputs: return m.group(0)
    n_in += 1
    return f'<c r="{ref}"{m.group(2)}><v>{inputs[ref]}</v></c>'
x = re.sub(r'<c r="([A-Z]+[0-9]+)"((?: [a-z]+="[^"]*")*)/>', put_input, x)
def put_cached(m):
    global n_v
    ref = m.group(1)
    if ref not in cached: return m.group(0)
    n_v += 1
    return m.group(0)[:m.start(3) - m.start(0)] + cached[ref] + m.group(0)[m.end(3) - m.start(0):]
x = re.sub(r'<c r="([A-Z]+[0-9]+)"[^>]*>(<f[^>]*/>|<f[^>]*>[^<]*</f>)<v>([^<]*)</v></c>', put_cached, x)
assert n_in == len(inputs), (n_in, len(inputs))
print('inputs written', n_in, '| cached values updated', n_v, 'of', len(cached))
with zipfile.ZipFile(TPL) as zin, zipfile.ZipFile(OUT, 'w') as zout:
    for item in zin.infolist():
        data = x.encode('utf-8') if item.filename == SHEET else zin.read(item.filename)
        zout.writestr(item, data)
print('saved', OUT)
