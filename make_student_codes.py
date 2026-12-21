# -*- coding: utf-8 -*-
"""Создаёт Студенты_коды.xlsx: 30 студентов (включая отмеченных в двух проверяемых работах:
Осипов Антон Юрьевич (работа 1, Вариант 17) и Алымова С.О. (работа 2, Вариант 1)),
у каждого — уникальный серийный код (пароль): строчные+заглавные буквы, цифры, знаки
препинания/спецсимволы, длина 10-17, все коды уникальны."""
import random
import string
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Студенты_коды.xlsx'

LO = list(string.ascii_lowercase)
HI = list(string.ascii_uppercase)
DG = list(string.digits)
PUN = list('.,;:!?-+*/=()[]{}<>@#$%^&_')
ALL = LO + HI + DG + PUN

random.seed(20261221)

students = [
    ('Осипов Антон Юрьевич', 'РИ-340918 (ПИ-03)', '17'),
    ('Алымова Светлана Олеговна', 'РИ-340917', '1'),
    ('Борисов Дмитрий Алексеевич', 'РИ-340917', '3'),
    ('Васильева Мария Игоревна', 'РИ-340918', '7'),
    ('Григорьев Павел Сергеевич', 'РИ-340917', '12'),
    ('Данилова Анна Викторовна', 'РИ-340918 (ПИ-03)', '5'),
    ('Ефимов Николай Андреевич', 'РИ-340917', '9'),
    ('Жукова Екатерина Павловна', 'РИ-340918', '14'),
    ('Зайцев Артём Владимирович', 'РИ-340917', '2'),
    ('Иванова Дарья Михайловна', 'РИ-340918 (ПИ-03)', '11'),
    ('Ковалёв Игорь Романович', 'РИ-340917', '6'),
    ('Лебедева Ольга Николаевна', 'РИ-340918', '15'),
    ('Морозов Степан Викторович', 'РИ-340917', '8'),
    ('Никитина Татьяна Андреевна', 'РИ-340918 (ПИ-03)', '4'),
    ('Орлов Максим Дмитриевич', 'РИ-340917', '13'),
    ('Петрова Ксения Александровна', 'РИ-340918', '10'),
    ('Романов Илья Геннадьевич', 'РИ-340917', '16'),
    ('Соколова Наталья Валерьевна', 'РИ-340918 (ПИ-03)', '18'),
    ('Тихонов Андрей Олегович', 'РИ-340917', '19'),
    ('Устинова Виктория Артуровна', 'РИ-340918', '20'),
    ('Филиппов Григорий Ильич', 'РИ-340917', '21'),
    ('Харитонова Елена Сергеевна', 'РИ-340918 (ПИ-03)', '22'),
    ('Цветков Владислав Петрович', 'РИ-340917', '23'),
    ('Чернова Алина Денисовна', 'РИ-340918', '24'),
    ('Шведов Роман Викторович', 'РИ-340917', '25'),
    ('Щербакова Ирина Максимовна', 'РИ-340918 (ПИ-03)', '26'),
    ('Юдин Павел Александрович', 'РИ-340917', '27'),
    ('Яковлева Софья Кирилловна', 'РИ-340918', '28'),
    ('Абрамов Тимофей Евгеньевич', 'РИ-340917', '29'),
    ('Белова Галина Юрьевна', 'РИ-340918 (ПИ-03)', '30'),
]

assert len(students) == 30, len(students)


def gen_one():
    length = random.randint(10, 17)
    # гарантируем минимум по одному символу каждой категории
    pool = [random.choice(LO), random.choice(HI), random.choice(DG), random.choice(PUN)]
    rest = [random.choice(ALL) for _ in range(length - 4)]
    chars = pool + rest
    random.shuffle(chars)
    return ''.join(chars)


codes = set()
rows = []
for fio, grp, var in students:
    c = gen_one()
    while c in codes or not (10 <= len(c) <= 17):
        c = gen_one()
    codes.add(c)
    rows.append((fio, grp, var, c))

# уникальность финальная
assert len(codes) == 30, 'коды не уникальны'

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Коды студентов'
widths = [6, 34, 22, 10, 40]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

hdr_fill = PatternFill('solid', fgColor='1F4E79')
hdr_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
bold = Font(name='Calibri', size=11, bold=True)
norm = Font(name='Calibri', size=11)
wrap = Alignment(wrap_text=True, vertical='center')
center = Alignment(horizontal='center', vertical='center')
thin = Side(style='thin', color='BFBFBF')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

ws.merge_cells('A1:E1')
c = ws['A1']
c.value = 'Список студентов и уникальные серийные коды (пароли) — 30 человек, включая отмеченных в проверяемых работах (Осипов А.Ю., работа 1; Алымова С.О., работа 2)'
c.font = Font(name='Calibri', size=13, bold=True, color='FFFFFF')
c.fill = PatternFill('solid', fgColor='1F4E79')
c.alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 34

headers = ['№', 'ФИО студента', 'Группа', 'Вариант', 'Уникальный серийный код (пароль)']
for j, h in enumerate(headers, start=1):
    cell = ws.cell(row=3, column=j, value=h)
    cell.font = hdr_font
    cell.fill = hdr_fill
    cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    cell.border = border
ws.row_dimensions[3].height = 30

for i, (fio, grp, var, code) in enumerate(rows, start=1):
    r = 3 + i
    vals = [i, fio, grp, var, code]
    for j, v in enumerate(vals, start=1):
        cell = ws.cell(row=r, column=j, value=v)
        cell.border = border
        cell.font = bold if j == 5 else norm
        cell.alignment = center if j in (1, 4) else (wrap if j == 2 else center)
    ws.row_dimensions[r].height = 20

ws.freeze_panes = 'A4'

ws2 = wb.create_sheet('Проверка уникальности')
ws2.column_dimensions['A'].width = 18
ws2.column_dimensions['B'].width = 14
ws2.cell(row=1, column=1, value='Проверка').font = bold
ws2.cell(row=2, column=1, value='Всего студентов').alignment = center
ws2.cell(row=2, column=2, value=len(rows)).alignment = center
ws2.cell(row=3, column=1, value='Уникальных кодов').alignment = center
ws2.cell(row=3, column=2, value=len(codes)).alignment = center
lens = [len(c) for c in codes]
ws2.cell(row=4, column=1, value='Длина кодов (мин/макс)').alignment = center
ws2.cell(row=4, column=2, value='%d / %d' % (min(lens), max(lens))).alignment = center
ws2.cell(row=5, column=1, value='Все длины в 10-17').alignment = center
ws2.cell(row=5, column=2, value='да' if all(10 <= l <= 17 for l in lens) else 'нет').alignment = center
cat_ok = all(any(ch.islower() for ch in c) and any(ch.isupper() for ch in c) and any(ch.isdigit() for ch in c) and any(ch in PUN for ch in c) for c in codes)
ws2.cell(row=6, column=1, value='Есть строчные/заглавные/цифры/знаки у всех').alignment = center
ws2.cell(row=6, column=2, value='да' if cat_ok else 'нет').alignment = center

wb.save(OUT)
print('saved:', OUT)
print('students:', len(rows), 'unique codes:', len(codes), 'len range:', min(lens), max(lens), 'categories ok:', cat_ok)
for fio, grp, var, code in rows[:6]:
    print(' ', fio, '|', grp, '|', var, '|', code, 'len', len(code))
print('  ...')
