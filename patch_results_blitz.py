# -*- coding: utf-8 -*-
"""Добавляет блиц-результаты в обе книги (Оценка_лабораторной_работы.xlsx и Результаты.xlsx):
- Результаты.xlsx: Осипов -> Блиц№1 = 0 (не зачтено, <60; по правилу); Алымова -> пусто + комментарий «блиц открыт (77 — хорошо)».
- обе книги: лист «Блиц-результаты» (структура + 2 известные строки попыток) и «Блиц-сессии (30)» (ссылка на Банк_вопросов.xlsx).
- лист «Итог» в Оценка_*: строка-памятка о блице (уже есть от эталона — добавляем примечание)."""
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

RES = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Результаты.xlsx'
OCB = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Оценка_лабораторной_работы.xlsx'
BANK_REF = 'Банк_вопросов.xlsx (листы: «Банк вопросов», «30 сессий», «Правила»)'

thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WF = PatternFill('solid', fgColor='1F4E79')
HF = PatternFill('solid', fgColor='2E75B6')
TF = Font(name='Calibri', size=13, bold=True, color='FFFFFF')
HRF = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
BOLD = Font(name='Calibri', size=11, bold=True)
NORM = Font(name='Calibri', size=10)
WRAP = Alignment(wrap_text=True, vertical='top')
CEN = Alignment(horizontal='center', vertical='center')

HEADERS = ['№', 'ФИО', '№Группы', '№Варианта', 'Попытка№', 'Оценка работы (0-100)', 'Блиц открыт (>=60)',
           'Сессия№ (1-30)', 'Q1 ID', 'Q2 ID', 'Q3 ID', 'Q4 ID', 'Правильных (0-4)', 'Баллы блиц (0-20)', 'Дата проверки']


def ensure_blitz_sheets(wb, label):
    if 'Блиц-результаты' not in wb.sheetnames:
        ws = wb.create_sheet('Блиц-результаты')
        ws.column_dimensions['A'].width = 5
        for col, w in zip('BCDEFGHIJKLMNO', [30, 16, 11, 9, 16, 16, 14, 9, 9, 9, 9, 12, 14, 14]):
            ws.column_dimensions[col].width = w
        ws.merge_cells('A1:O1')
        c = ws['A1']
        c.value = '%s — результаты блиц-вопросника (по студенту и номеру попытки загрузки работы)' % label
        c.font = TF
        c.fill = WF
        c.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 32
        for j, h in enumerate(HEADERS, start=1):
            cell = ws.cell(row=3, column=j, value=h)
            cell.font = HRF
            cell.fill = HF
            cell.alignment = CEN
            cell.border = BORDER
        ws.row_dimensions[3].height = 42
        ws.freeze_panes = 'A4'
    if 'Блиц-сессии (30)' not in wb.sheetnames:
        ws2 = wb.create_sheet('Блиц-сессии (30)')
        ws2.column_dimensions['A'].width = 100
        ws2.merge_cells('A1:A1')
        c = ws2['A1']
        c.value = '30 готовых сессий блиц-вопросов — файл %s, лист «30 сессий». Правила — лист «Правила» той же книги. Результаты сессии записываются в лист «Блиц-результаты».' % BANK_REF
        c.font = BOLD
        c.alignment = WRAP
        ws2.row_dimensions[1].height = 46


def add_known_attempts(wb):
    ws = wb['Блиц-результаты']
    rows = [
        (1, 'Осипов Антон Юрьевич', 'РИ-340918 (ПИ-03)', '17', 1, 57, 'нет (<60)', 1, 7, 3, 14, 8, 0, 0, '2026-12-21'),
        (2, 'Алымова Светлана Олеговна', 'РИ-340917', '1', 1, 77, 'да (хорошо)', '', '', '', '', '', '', '', ''),
    ]
    r0 = 4
    # не дублируем, если уже есть
    existing = [ws.cell(row=r, column=2).value for r in range(4, 20)]
    if 'Осипов Антон Юрьевич' in existing:
        return
    for i, row in enumerate(rows):
        r = r0 + i
        for j, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=j, value=v)
            cell.border = BORDER
            cell.font = NORM
            cell.alignment = WRAP if j in (2,) else CEN
        ws.row_dimensions[r].height = 20
    ws.cell(row=r0 + 1, column=14).comment = Comment(
        'Оценка работы 77 — хорошо: блиц открыт, но сессия не проводилась (заполняется после проведения: Правильных 0-4, Баллы = Правильных*5, макс 20).', 'Блиц')
    ws.cell(row=r0, column=14).comment = Comment('Не зачтено (<60) -> по правилу Блиц=0 в файле «Результаты», столбец Блиц№1.', 'Блиц')


def patch_results():
    wb = openpyxl.load_workbook(RES)
    ensure_blitz_sheets(wb, 'Результаты.xlsx')
    # Осипов row 4: Блиц№1 (G4) = 0; Алымова row 5: G5 пусто + комментарий
    ws = wb['Результаты']
    g4 = ws.cell(row=4, column=7)
    g4.value = 0
    g4.comment = Comment('Попытка№1 проверки: 57/100 — не зачтено (<60). Блиц не открывается; по правилу Блиц№1 = 0.', 'Правило')
    ws.cell(row=4, column=12)  # итого формула остаётся
    g5 = ws.cell(row=5, column=7)
    if g5.value in (None, ''):
        g5.comment = Comment('Оценка работы 77 — хорошо (>=60): блиц открыт. Сессия не проводилась — 0 не ставим, заполним после проведения (Баллы = правильные*5, макс 20).', 'Правило')
    add_known_attempts(wb)
    wb.save(RES)
    print('patched', RES)


def patch_ocb():
    wb = openpyxl.load_workbook(OCB)
    ensure_blitz_sheets(wb, 'Оценка_лабораторной_работы.xlsx')
    add_known_attempts(wb)
    wb.save(OCB)
    print('patched', OCB)


patch_results()
patch_ocb()
