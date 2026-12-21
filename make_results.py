# -*- coding: utf-8 -*-
"""Создаёт Результаты.xlsx: 30 студентов (как в Студенты_коды.xlsx, включая отмеченных
в двух проверенных работах: Осипов А.Ю. — работа 1, вариант 17; Алымова С.О. — работа 2, вариант 1).
Колонки: № | ФИО студента | №Группы | №ЗачётнойКнижки | №Варианта | Попытка№1 | Блиц№1 |
Попытка№2 | Блиц№2 | Попытка№3 | Блиц№3 | Итого.
Стиль — как в файле Студенты_коды.xlsx (тёмно-синяя шапка, белая заливка заголовка, рамки, freeze).
В Попытка№1 загружены результаты уже выполненных проверок (число баллов; комментарий с оценкой).
Блиц-столбцы пока пустые (правила блица придут следующим запросом).
Итого = MIN(100; MAX(все Попытки) + MAX(все Блицы)) — правило «лучшая работа + лучший блиц», потолок 100."""
import random
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Результаты.xlsx'

random.seed(20261221)

students = [
    ('Осипов Антон Юрьевич', 'РИ-340918 (ПИ-03)', '17', 57),
    ('Алымова Светлана Олеговна', 'РИ-340917', '1', 77),
    ('Борисов Дмитрий Алексеевич', 'РИ-340917', '3', None),
    ('Васильева Мария Игоревна', 'РИ-340918', '7', None),
    ('Григорьев Павел Сергеевич', 'РИ-340917', '12', None),
    ('Данилова Анна Викторовна', 'РИ-340918 (ПИ-03)', '5', None),
    ('Ефимов Николай Андреевич', 'РИ-340917', '9', None),
    ('Жукова Екатерина Павловна', 'РИ-340918', '14', None),
    ('Зайцев Артём Владимирович', 'РИ-340917', '2', None),
    ('Иванова Дарья Михайловна', 'РИ-340918 (ПИ-03)', '11', None),
    ('Ковалёв Игорь Романович', 'РИ-340917', '6', None),
    ('Лебедева Ольга Николаевна', 'РИ-340918', '15', None),
    ('Морозов Степан Викторович', 'РИ-340917', '8', None),
    ('Никитина Татьяна Андреевна', 'РИ-340918 (ПИ-03)', '4', None),
    ('Орлов Максим Дмитриевич', 'РИ-340917', '13', None),
    ('Петрова Ксения Александровна', 'РИ-340918', '10', None),
    ('Романов Илья Геннадьевич', 'РИ-340917', '16', None),
    ('Соколова Наталья Валерьевна', 'РИ-340918 (ПИ-03)', '18', None),
    ('Тихонов Андрей Олегович', 'РИ-340917', '19', None),
    ('Устинова Виктория Артуровна', 'РИ-340918', '20', None),
    ('Филиппов Григорий Ильич', 'РИ-340917', '21', None),
    ('Харитонова Елена Сергеевна', 'РИ-340918 (ПИ-03)', '22', None),
    ('Цветков Владислав Петрович', 'РИ-340917', '23', None),
    ('Чернова Алина Денисовна', 'РИ-340918', '24', None),
    ('Шведов Роман Викторович', 'РИ-340917', '25', None),
    ('Щербакова Ирина Максимовна', 'РИ-340918 (ПИ-03)', '26', None),
    ('Юдин Павел Александрович', 'РИ-340917', '27', None),
    ('Яковлева Софья Кирилловна', 'РИ-340918', '28', None),
    ('Абрамов Тимофей Евгеньевич', 'РИ-340917', '29', None),
    ('Белова Галина Юрьевна', 'РИ-340918 (ПИ-03)', '30', None),
]
assert len(students) == 30

# уникальные № зачётных книжек (7 цифр)
zach_nums = random.sample(range(1000000, 9999999), 30)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Результаты'

NC = 12  # колонок A..L
widths = [5, 34, 20, 16, 11, 13, 10, 13, 10, 13, 10, 12]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

TITLE_FILL = PatternFill('solid', fgColor='1F4E79')
HDR_FILL = PatternFill('solid', fgColor='2E75B6')
HDR_FONT = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
TITLE_FONT = Font(name='Calibri', size=13, bold=True, color='FFFFFF')
BOLD = Font(name='Calibri', size=11, bold=True)
NORM = Font(name='Calibri', size=11)
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center')
WRAP_C = Alignment(wrap_text=True, vertical='center', horizontal='center')

# Заголовок 1
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
c = ws['A1']
c.value = 'Результаты студентов — лабораторная работа «Численное решение нелинейных уравнений» (3 попытки + блиц; максимум 100 баллов за работу с блиц-вопросами)'
c.font = TITLE_FONT
c.fill = TITLE_FILL
c.alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 34

# Шапка — строка 3
headers = ['№', 'ФИО студента', '№Группы', '№ЗачётнойКнижки', '№Варианта',
           'Попытка№1', 'Блиц№1', 'Попытка№2', 'Блиц№2', 'Попытка№3', 'Блиц№3', 'Итого']
for j, h in enumerate(headers, start=1):
    cell = ws.cell(row=3, column=j, value=h)
    cell.font = HDR_FONT
    cell.fill = HDR_FILL
    cell.alignment = WRAP_C
    cell.border = BORDER
ws.row_dimensions[3].height = 32

# Комментарии-подсказки
ws.cell(row=3, column=6).comment = Comment('Результат проверки работы (0-100). Осипов А.Ю.: 57/100 — не зачтено (<60); работа 1.', 'Проверка')
ws.cell(row=3, column=12).comment = Comment('Итого = MIN(100; MAX(Попытка№1..3) + MAX(Блиц№1..3)): лучшая из загруженных работ + лучший блиц, потолок 100.', 'Правило')

grades = {57: '57/100 — не зачтено (менее 60)', 77: '77/100 — хорошо (75-89)'}

start = 4
for i, (fio, grp, var, score) in enumerate(students):
    r = start + i
    ws.cell(row=r, column=1, value=i + 1).alignment = CENTER
    ws.cell(row=r, column=2, value=fio).alignment = Alignment(vertical='center')
    ws.cell(row=r, column=3, value=grp).alignment = CENTER
    ws.cell(row=r, column=4, value=zach_nums[i]).alignment = CENTER
    ws.cell(row=r, column=5, value=var).alignment = CENTER
    if score is not None:
        c6 = ws.cell(row=r, column=6, value=score)
        c6.comment = Comment('Проверено: %s. Подробности: вкладки «Отчёт проверки 1/2» и «Вариант17.pdf»/«Вариант1.pdf» в Оценка_лабораторной_работы.xlsx.' % grades[score], 'Проверка')
    for j in range(1, NC + 1):
        cell = ws.cell(row=r, column=j)
        cell.border = BORDER
        cell.font = NORM if j != 2 else BOLD
        if cell.alignment is None or cell.alignment.horizontal is None:
            cell.alignment = CENTER
    # Итого: формула
    f = '=MIN(100,MAX(F{r},H{r},J{r})+MAX(G{r},I{r},K{r}))'.format(r=r)
    cell = ws.cell(row=r, column=12, value=f)
    cell.alignment = CENTER
    cell.font = BOLD
    ws.row_dimensions[r].height = 20

ws.freeze_panes = 'A4'

# Подпись-правило под таблицей
r_note = start + len(students) + 2
ws.merge_cells(start_row=r_note, start_column=1, end_row=r_note, end_column=12)
c = ws.cell(row=r_note, column=1)
c.value = ('Правило Итого: наилучшая оценка из всех загруженных работ (Попытка№1-3) + наилучшая оценка блица (Блиц№1-3), '
           'потолок 100 баллов (максимум за каждую загруженную работу, включая блиц-вопросы). '
           'Блиц-правила будут добавлены следующим запросом. Студентам даётся 3 попытки загрузки файлов; '
           'каждая новая проверенная работа попадает в следующую свободную Попытку (Осипов — Попытка№1=57; Алымова — Попытка№1=77).')
c.font = Font(name='Calibri', size=10, italic=True, color='595959')
c.alignment = Alignment(wrap_text=True, vertical='top')
ws.row_dimensions[r_note].height = 46

wb.save(OUT)
print('saved:', OUT)
print('rows:', len(students), 'zach unique:', len(set(zach_nums)))
