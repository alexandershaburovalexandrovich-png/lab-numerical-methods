# -*- coding: utf-8 -*-
import openpyxl
wb = openpyxl.load_workbook(r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Результаты.xlsx')
ws = wb['Результаты']
print('sheets:', wb.sheetnames)
print('dims:', ws.dimensions, 'freeze:', ws.freeze_panes)
print('A1:', repr(ws['A1'].value)[:90])
print('A1 fill:', ws['A1'].fill.fgColor.rgb, '| hdr fill:', ws.cell(row=3, column=1).fill.fgColor.rgb)
for r in [3, 4, 5, 33]:
    vals = [ws.cell(row=r, column=j).value for j in range(1, 13)]
    print(r, vals)
n_att = sum(1 for r in range(4, 34) if ws.cell(row=r, column=6).value not in (None, ''))
n_form = sum(1 for r in range(4, 34) if isinstance(ws.cell(row=r, column=12).value, str) and ws.cell(row=r, column=12).value.startswith('='))
print('filled Попытка№1:', n_att, '| Итого-формул:', n_form)
print('осипов row4 F:', ws.cell(row=4, column=6).value, 'comment:', (ws.cell(row=4, column=6).comment.text if ws.cell(row=4, column=6).comment else None))
print('алымова row5 F:', ws.cell(row=5, column=6).value)
print('width B:', ws.column_dimensions['B'].width)
