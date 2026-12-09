"""KPI_Comm: new colours of deviation cells (user, 10.12).

  below −5%      - red, darker (not too dark)      F4A6A6
  −5% .. 0       - light red                        FFD9D9
  0 .. +5%       - light green                      DDF2DD
  above +5%      - green, darker (not too dark)     A8DBB0
Boundaries by the percentage shown (−5% / +5% stay light). '0%' takes the sign of the deviation computed from the numbers
in the row (value vs plan), exactly zero - green. Cells recoloured: those with the old fills (slides 1-2: vs BU / vs target,
E-com slide: 10+2 vs target).
Usage: python3 -I kpi_comm_recolor.py IN.pptx OUT.pptx
"""
import sys
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

IN, OUT = sys.argv[1:3]
OLD = {'CCFFCC', 'FFEB9C', 'FFC7CE'}
RED, LRED, LGREEN, GREEN = 'F4A6A6', 'FFD9D9', 'DDF2DD', 'A8DBB0'
num = lambda s: int(s.replace(' ', '').replace(' ', '').replace('+', '').replace('%', ''))
def colour(n, sign):
    if n < -5: return RED
    if n > 5: return GREEN
    if n < 0: return LRED
    if n > 0: return LGREEN
    return LRED if sign < 0 else LGREEN
# deviation column -> (value column, plan column) by table
PAIRS = {'Commerce KPI 10M': {6: (1, 3), 7: (2, 3), 8: (1, 4), 9: (2, 4)}, 'E-com KPI and add-ons 02.12': {7: (4, 6)}}
p = Presentation(IN)
stat = {}
for si, s in enumerate(p.slides, 1):
    for sh in s.shapes:
        if not sh.has_table: continue
        t = sh.table
        for r in range(len(t.rows)):
            for c in range(len(t.columns)):
                pr = t.cell(r, c)._tc.find(qn('a:tcPr'))
                f = pr.find(qn('a:solidFill')) if pr is not None else None
                old = f[0].get('val') if f is not None and len(f) else None
                if old not in OLD: continue
                assert sh.name in PAIRS and c in PAIRS[sh.name], (si, sh.name, r, c)
                n = num(t.cell(r, c).text)
                vc, pc = PAIRS[sh.name][c]
                sign = num(t.cell(r, vc).text) - num(t.cell(r, pc).text)
                if n: assert (n > 0) == (sign > 0) or sign == 0, (si, r, c, n, sign)
                new = colour(n, sign)
                f[0].set('val', new)
                stat[(si, new)] = stat.get((si, new), 0) + 1
p.save(OUT)
print({k: v for k, v in sorted(stat.items())})
print('saved', OUT)
