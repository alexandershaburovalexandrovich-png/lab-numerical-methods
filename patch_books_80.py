# -*- coding: utf-8 -*-
"""Книги Результаты.xlsx / Оценка_лабораторной_работы.xlsx под правила 80/20:
- лист «Блиц-результаты»: заголовки «Оценка работы (0-100)» -> (0-80),
  «Блиц открыт (>=60)» -> (>=40), «Баллы блиц (0-20)» -> «Баллы блиц (-20..+20)»
  (и в зеркальных листах групп, если шапка скопирована);
- лист «Журнал» (события сдачи/блица, §10 спецификации) — создать в обеих книгах,
  если отсутствует, с шапкой.
Исторические значения строк не трогаем."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
BOOKS = [BASE + r'\Результаты.xlsx', BASE + r'\Оценка_лабораторной_работы.xlsx']

TITLE_FONT = Font(name='Calibri', size=13, bold=True, color='FFFFFF')
TITLE_FILL = PatternFill('solid', fgColor='1F4E79')
HDR_FONT = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
HDR_FILL = PatternFill('solid', fgColor='2E75B6')
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
CEN = Alignment(horizontal='center', vertical='center')

HEADERS = ['№', 'Дата/время', 'Событие', 'Студент', 'Группа', 'Вариант', 'Попытка№',
           'Имя файла', 'SHA-256', 'Размер (байт)', 'IP/машина', 'Сессия№',
           'Q1 ID', 'Q2 ID', 'Q3 ID', 'Q4 ID', 'Правильных (0-4)', 'Баллы блиц (-20..+20)',
           'Сообщение/результат']
WIDTHS = [5, 19, 14, 26, 16, 9, 9, 24, 16, 12, 14, 9, 7, 7, 7, 7, 12, 14, 40]

RENAME = {
    'Оценка работы (0-100)': 'Оценка работы (0-80)',
    'Блиц открыт (>=60)': 'Блиц открыт (>=40)',
    'Баллы блиц (0-20)': 'Баллы блиц (-20..+20)',
}

def ensure_journal(wb, label):
    if 'Журнал' in wb.sheetnames:
        return wb['Журнал']
    ws = wb.create_sheet('Журнал')
    ws.column_dimensions['A'].width = 5
    for i, w in enumerate(WIDTHS, start=2):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))
    c = ws['A1']
    c.value = '%s — журнал событий приёма и блица (см. СПЕЦИФИКАЦИЯ.md §10)' % label
    c.font = TITLE_FONT; c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    for j, h in enumerate(HEADERS, start=1):
        cell = ws.cell(row=3, column=j, value=h)
        cell.font = HDR_FONT; cell.fill = HDR_FILL; cell.alignment = CEN; cell.border = BORDER
    ws.row_dimensions[3].height = 42
    ws.freeze_panes = 'A4'
    return ws

for book in BOOKS:
    wb = openpyxl.load_workbook(book)
    for name in wb.sheetnames:
        ws = wb[name]
        # шапка в строке 3 (Блиц-результаты и зеркальные листы групп копируют ту же строку)
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=3, column=col)
            if isinstance(cell.value, str) and cell.value in RENAME:
                cell.value = RENAME[cell.value]
    ensure_journal(wb, book.split('\\')[-1])
    wb.save(book)
    print('patched', book.split('\\')[-1], 'sheets:', wb.sheetnames)