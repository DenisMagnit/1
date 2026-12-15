"""E-Com file for FT ('E-Com_FC_..'): November / December from the master, 1С fintech added (user, 15.12).

Master export ('32 E-comm' B61:O66): suppliers / non-suppliers by month, row 'Признание выручки с не наших РН на РН E-com'
(manual, +100 Nov / +100 Dec, E-Com file only), total. Sent months are NOT taken from the master: they stay as in the previous file
(the master's archive rows 70-71 differ from what was sent for Jan-Aug - reported, not used).
1С income (user, 15.12: fintech only, to non-suppliers, separate rows): fact by month from 'Сплит доходов (вход)', source '1С',
inventory 'ФинТех'; months without the fact (November is not filled in the split yet, December) = average of the last 3 months with
the fact (Aug-Oct) - an estimate. In the master's P&L 1С income goes to 'Other', not to E-com.
Usage: python3 -I ecom_fc_update.py MASTER.xlsx PREV.xlsx OUT.xlsx
"""
import sys, copy, openpyxl
MASTER, PREV, OUT = sys.argv[1:4]
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
e = {i: r for i, r in enumerate(wm['32 E-comm'].iter_rows(min_row=1, max_row=72, max_col=15, values_only=True), 1)}
assert str(e[59][1]).startswith('Выгрузка E-Com') and e[63][1] == 'Поставщики' and e[64][1] == 'Не поставщики'
assert e[65][1] == 'Признание выручки с не наших РН на РН E-com' and e[66][1] == 'Итог' and e[62][2:14] == tuple(e[3][2:14])
MON = list(e[62][2:14])
sp = list(wm['Сплит доходов (вход)'].iter_rows(min_row=1, max_row=40, max_col=14, values_only=True))
hdr = [r for r in sp if r[0] == 'Источник'][0]
assert list(hdr[2:13]) == ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь'], hdr
ft = [r for r in sp if r[0] == '1С' and r[1] == 'ФинТех']; assert len(ft) == 1
FT = [(v / 1e6 if isinstance(v, (int, float)) else None) for v in ft[0][2:13]] + [None]   # Jan..Dec, млн
last = max(i for i, v in enumerate(FT) if v is not None)
est = sum(FT[last - 2:last + 1]) / 3
FT_EST = [i for i in range(12) if i > last]
FT = [v if v is not None else (est if i > last else 0.0) for i, v in enumerate(FT)]
print('fintech fact months', MON[:last + 1][-4:], '| estimate', round(est, 2), 'for', [MON[i] for i in FT_EST])

wb = openpyxl.load_workbook(PREV); ws = wb['E-COM']
assert ws['B3'].value == 'Тип' and ws['B4'].value == 'Поставщики' and ws['B5'].value == 'Не поставщики' and ws['B6'].value == 'Итог'
assert [ws.cell(3, c).value for c in range(3, 15)] == MON
sent = [c for c in range(3, 15) if ws.cell(2, c).value == 'Факт']
arch = {4: e[70], 5: e[71]}                                          # master archive (info: compare with what was sent)
for r in (4, 5):
    d = [(MON[c - 3], round(ws.cell(r, c).value - arch[r][c - 1], 2)) for c in sent if isinstance(arch[r][c - 1], (int, float))
         and abs(ws.cell(r, c).value - arch[r][c - 1]) > 0.005]
    print(ws.cell(r, 2).value, 'sent file - master archive:', d)
# rows 4-5: months after the sent ones from the master; row 6 (new) - recognition; row 7 - total
new_months = [c for c in range(3, 15) if c not in sent]
for r, mr in ((4, 63), (5, 64)):
    for c in new_months: ws.cell(r, c).value = e[mr][c - 1]
ws.insert_rows(6)
def copy_row_style(src, dst):
    for c in range(2, 16):
        s, d = ws.cell(src, c), ws.cell(dst, c)
        d._style = copy.copy(s._style)
    ws.row_dimensions[dst].height = ws.row_dimensions[src].height
copy_row_style(5, 6)
ws['B6'] = e[65][1]
for c in range(3, 15): ws.cell(6, c).value = e[65][c - 1] or 0
for r in (4, 5, 6): ws.cell(r, 15).value = f'=SUM(C{r}:N{r})'
for c in range(3, 16):
    L = openpyxl.utils.get_column_letter(c); ws.cell(7, c).value = f'=SUM({L}4:{L}6)'
ws['B2'] = e[61][1]
for c in range(3, 15): ws.cell(2, c).value = e[61][c - 1]
# 1С block
r0 = 9
for i, src in enumerate((2, 5, 5, 7)): copy_row_style(src, r0 + i)
ws.cell(r0, 2).value = 'Доходы 1С (вне БиП)'
for c in range(3, 15): ws.cell(r0, c).value = 'Прикидка' if (c - 3) in FT_EST else 'Факт'
ws.cell(r0 + 1, 2).value = 'ФинТех (1С), к не поставщикам'
for c in range(3, 15): ws.cell(r0 + 1, c).value = round(FT[c - 3], 6)
ws.cell(r0 + 2, 2).value = 'Не поставщики с ФинТех'
ws.cell(r0 + 3, 2).value = 'E-com с доходами 1С'
for c in range(3, 16):
    L = openpyxl.utils.get_column_letter(c)
    if c == 15: ws.cell(r0 + 1, c).value = f'=SUM(C{r0 + 1}:N{r0 + 1})'
    ws.cell(r0 + 2, c).value = f'={L}5+{L}{r0 + 1}'
    ws.cell(r0 + 3, c).value = f'={L}7+{L}{r0 + 1}'
note = ws.cell(r0 + 5, 2)
est_txt = f'{est:.1f}'.replace('.', ',')
note.value = (f'ФинТех: факт по сплиту доходов (1С); {", ".join(MON[i].lower() for i in FT_EST)} — прикидка по среднему '
              f'за {MON[last - 2].lower()}–{MON[last].lower()} ({est_txt} млн руб. в месяц). В PL AdTech доходы 1С идут в Other, в E-com не входят.')
note.font = openpyxl.styles.Font(name=ws['B4'].font.name, sz=9, i=True)
ws.column_dimensions['B'].width = max(ws.column_dimensions['B'].width or 0, 44)            # long label of the recognition row
wb.properties.creator = None; wb.properties.lastModifiedBy = None
wb.save(OUT)
print('saved', OUT)
