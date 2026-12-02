"""Patch KPI_Comm_102_1202_backup.docx: describe the column 'Прогноз 10+2 для ФТ с учётом М+ и Финтех' (slides 4-5).
Usage: python3 -I kpi_comm_backup_patch_ft.py IN.docx E-Com_FC.xlsx OUT.docx
"""
import sys, copy, docx, openpyxl

IN, FC, OUT = sys.argv[1:4]
ws = openpyxl.load_workbook(FC, data_only=True)['E-COM']
R = {ws.cell(r, 2).value: [ws.cell(r, c).value for c in range(3, 15)] for r in range(4, 7)}
f1 = lambda v: f'{v:,.1f}'.replace(',', ' ').replace('.', ',')
s = lambda k, a, b: sum(R[k][a:b])
d = docx.Document(IN)
paras = d.paragraphs
def add_after(p, lead, rest):
    new = copy.deepcopy(p._p); p._p.addnext(new)
    q = [x for x in d.paragraphs if x._p is new][0]
    runs = q.runs; runs[0].text = lead; runs[1].text = rest
    for r in runs[2:]: r._r.getparent().remove(r._r)
    return q
assert not any('для ФТ' in p.text for p in paras), 'already patched'
p6 = [p for p in paras if p.text.startswith('Таргеты: 6 100')][0]
add_after(p6, 'Столбец «Прогноз 10+2 для ФТ с учётом М+ и Финтех»',
          f' — файл E-Com_FC_102_1113 (лист E-COM, итог 2026): поставщики {f1(s("Поставщики", 0, 12))}, не поставщики {f1(s("Не поставщики", 0, 12))}, итог {f1(s("Итог", 0, 12))}. '
          f'Стоит в строках основного КПЭ, хотя по названию включает М+ и финтех. В нём 10М — {f1(s("Итог", 0, 10))}, это ≈ «E-com с М+» ({f1(3882.4)}): финтеха в факте ФТ нет; '
          f'в октябре ФТ относит к не поставщикам {f1(R["Не поставщики"][9])} против 50,3 у нас. Ноябрь–декабрь — {f1(s("Итог", 10, 12))} '
          f'(поставщики {f1(s("Поставщики", 10, 12))}, не поставщики {f1(s("Не поставщики", 10, 12))}) против 2 054,4 в КПЭ и 2 148,4 «с М+ и финтехом» у нас.')
p7 = [p for p in paras if p.text.startswith('Меняется только ноябрь')][0]
add_after(p7, 'Столбец ФТ', ' — тот же, что на слайде 4 (прогноз ФТ на ноябрь — без данных на 02.12).')
d.save(OUT); print('saved', OUT)
