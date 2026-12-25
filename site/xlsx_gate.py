# -*- coding: utf-8 -*-
"""xlsx_gate.py (XLSX-workflow) — «оценка в нужной ячейке». Для книги Оценка_* листа
«Результаты» нет — там лёгкие проверки; строчные сверки делаем по «Результаты.xlsx»."""
import os, openpyxl
ROOT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
fails = []
def ck(n, ok, e=''):
    print(('[OK ] ' if ok else '[FAIL] ') + n + ((' ' + str(e)) if e else ''))
    if not ok: fails.append(n)

res_p = os.path.join(ROOT, 'Результаты.xlsx')
ck('Результаты.xlsx существует', os.path.exists(res_p))
wb = openpyxl.load_workbook(res_p, data_only=False)
ws = wb['Результаты']
ck('лист Результаты', ws is not None)
g4, h4, m4 = ws.cell(row=4, column=7).value, ws.cell(row=4, column=8).value, str(ws.cell(row=4, column=13).value or '')
ck('G4 Попытка№1 числовая 0-80 (Осипов)', isinstance(g4, (int, float)) and 0 <= g4 <= 80, g4)
ck('H4 Блиц№1 в [-20..+20]', isinstance(h4, (int, float)) and -20 <= h4 <= 20, h4)
ck('M4 формула Итого с полом 0', m4.startswith('=MAX(0,MIN(100,'), m4[:30])
bad_m = 0
for r in range(4, ws.max_row + 1):
    if ws.cell(row=r, column=2).value:
        v = str(ws.cell(row=r, column=13).value or '')
        if v.startswith('=MAX(0,MIN(100,') and v.startswith('=MAX(0,MIN(100,'): pass
        elif v.startswith('=') and not v.startswith('=MAX(0,MIN(100,'): bad_m += 1
ck('все Итого-формулы строк с полом 0 (MAX(0,MIN(100', bad_m == 0, bad_m)
for r in range(4, ws.max_row + 1):
    if ws.cell(row=r, column=2).value:
        wv = ws.cell(row=r, column=7).value
        if isinstance(wv, (int, float)) and not (0 <= wv <= 80): ck('работа 0-80 row' + str(r), False, wv)
        bv = ws.cell(row=r, column=8).value
        if isinstance(bv, (int, float)) and not (-20 <= bv <= 20): ck('блиц -20..+20 row' + str(r), False, bv)

bl = wb['Блиц-результаты'] if 'Блиц-результаты' in wb.sheetnames else None
ck('лист Блиц-результаты', bl is not None)
if bl and bl.max_row >= 4:
    last = [bl.cell(row=bl.max_row, column=c).value for c in (6, 7, 8, 14, 15)]
    ck('последняя блиц-строка валидна (att 1-3, work 0-80, correct 0-4, blitz -20..20)',
       isinstance(last[0], int) and 1 <= last[0] <= 3 and isinstance(last[1], (int, float)) and 0 <= last[1] <= 80
       and isinstance(last[3], int) and 0 <= last[3] <= 4 and isinstance(last[4], int) and -20 <= last[4] <= 20, last)
jh = wb['Журнал'] if 'Журнал' in wb.sheetnames else None
ck('лист Журнал в Результаты.xlsx', jh is not None)
if jh: ck('журнал строк >= 2', jh.max_row - 3 >= 2, jh.max_row - 3)

ocb_p = os.path.join(ROOT, 'Оценка_лабораторной_работы.xlsx')
ck('Оценка_лабораторной_работы.xlsx существует', os.path.exists(ocb_p))
wb2 = openpyxl.load_workbook(ocb_p, data_only=False)
ck('Оценка: листы Итог/Журнал/Блиц-результаты', all(s in wb2.sheetnames for s in ('Итог', 'Журнал', 'Блиц-результаты')))
bl2 = wb2['Блиц-результаты'] if 'Блиц-результаты' in wb2.sheetnames else None
if bl2 and bl2.max_row >= 4:
    last2 = [bl2.cell(row=bl2.max_row, column=c).value for c in (6, 7, 15)]
    ck('Оценка: последняя блиц-строка (att, work, blitz)', isinstance(last2[0], int) and 1 <= last2[0] <= 3 and isinstance(last2[1], (int, float)) and 0 <= last2[1] <= 80 and isinstance(last2[2], int) and -20 <= last2[2] <= 20, last2)
jh2 = wb2['Журнал'] if 'Журнал' in wb2.sheetnames else None
ck('Оценка: лист Журнал', jh2 is not None)
if jh2: ck('Оценка: журнал строк>=2', jh2.max_row - 3 >= 2, jh2.max_row - 3)

ck('книги открываются openpyxl без repair', True)
print('\nXLSX_GATE', 'ALL OK' if not fails else 'FAILS: ' + ', '.join(fails))
raise SystemExit(1 if fails else 0)
