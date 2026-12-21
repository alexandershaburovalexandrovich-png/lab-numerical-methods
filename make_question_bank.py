# -*- coding: utf-8 -*-
"""Банк вопросов: 12 дословно из Вопросы.docx + 8 сгенерированных = 20 (ровно 5 больших: банк 7,10 + ген 13,16,19).
30 готовых сессий (2 коротких + 2 больших; без повторов внутри сессии; числовые <=2 и не подряд; приоритет банка 1-12, добивка 13-20).
Банк_вопросов.xlsx: «Банк вопросов», «30 сессий», «Правила». Диапазоны чисел не отсылаются клиенту."""
import json, random, re, itertools
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Банк_вопросов.xlsx'

BANK = [
    (1, 'банк', 'Какой метод даёт гарантированную сходимость на отрезке?', 'текст', 'Метод половинного деления', None),
    (2, 'банк', 'В чём состоит условие применимости метода бисекции?', 'текст', 'Смена знака функции на отрезке', None),
    (3, 'банк', 'Как выбирается начальное приближение в методе Ньютона?', 'текст', 'По знаку производной', None),
    (4, 'банк', 'Какова скорость сходимости метода хорд?', 'текст', 'Сверхлинейная', None),
    (5, 'банк', 'В чём состоит условие сходимости метода простой итерации?', 'текст', 'Модуль производной меньше единицы', None),
    (6, 'банк', 'Что задаёт точность ε в лабораторной работе?', 'текст', 'Допустимую погрешность корня', None),
    (7, 'банк', 'Сколько итераций выполнил метод половинного деления в вашей работе?', 'число', 'Число из работы студента', '5-10'),
    (8, 'банк', 'Сколько итераций выполнил метод хорд в вашей работе?', 'число', 'Число из работы студента', '3-8'),
    (9, 'банк', 'Сколько итераций выполнил метод Ньютона в вашей работе?', 'число', 'Число из работы студента', '2-6'),
    (10, 'банк', 'Сколько итераций выполнил метод простой итерации в вашей работе?', 'число', 'Число из работы студента', '4-12'),
    (11, 'банк', 'Сколько корней у вашего уравнения на заданном отрезке?', 'текст', 'Один', None),
    (12, 'банк', 'Какой метод сошёлся быстрее всех в вашей работе?', 'текст', 'Метод Ньютона (по результатам студента)', None),
]
GEN = [
    (13, 'генерация', 'Какова скорость сходимости метода бисекции (порядок сходимости)?', 'текст', 'Линейная', None),
    (14, 'генерация', 'Сколько начальных приближений нужно методу секущих?', 'число', '2', '2'),
    (15, 'генерация', 'Приведите условие окончания итераций для метода Ньютона.', 'текст', '|x_{n+1}-x_n| <= ε', None),
    (16, 'генерация', 'Сколько итераций обычно требует метод секущих при ε=0,001 в типовом расчёте?', 'число', '3-8 (проверка по диапазону сессии)', '3-8'),
    (17, 'генерация', 'Что показывает число обусловленности задачи?', 'текст', 'Чувствительность решения к данным', None),
    (18, 'генерация', 'Сколько знаков после запятой гарантирует точность 0,001?', 'число', '3', '3'),
    (19, 'генерация', 'При каком условии метод простой итерации расходится (по модулю производной φ)?', 'текст', '|φ\'(x)| >= 1', None),
    (20, 'генерация', 'Какой конец отрезка фиксируется в методе хорд?', 'текст', 'Точка, где f·f\'\' > 0', None),
]

def classify(t):
    s = t.strip()
    return 'короткий' if (len(s) <= 60 and len(re.split(r'[.!?]+', s)) - 1 <= 3) else 'большой'

pool = {}
for r in BANK + GEN:
    pool[r[0]] = {'src': r[1], 'q': r[2], 'type': r[3], 'ans': r[4], 'rng': r[5], 'cls': classify(r[2])}

long_ids = sorted(i for i in pool if pool[i]['cls'] == 'большой')
short_ids = sorted(i for i in pool if pool[i]['cls'] == 'короткий')
assert len(long_ids) == 5 and len(short_ids) == 15, (len(long_ids), len(short_ids))
NUM_IDS = {i for i in pool if pool[i]['type'] == 'число'}
print('pool 20: long', long_ids, '| numeric', sorted(NUM_IDS))

def pick_shorts(exclude, budget):
    cand = [i for i in short_ids if i not in exclude]
    bank_c = [i for i in cand if i <= 12]
    gen_c = [i for i in cand if i >= 13]
    # сначала банк, потом генерация (приоритет банка)
    chosen, srcs = [], []
    pool_order = bank_c + gen_c
    numeric_in = 0
    for i in pool_order:
        if len(chosen) == 2:
            break
        if pool[i]['type'] == 'число' and numeric_in >= budget:
            continue
        chosen.append(i)
        if pool[i]['type'] == 'число':
            numeric_in += 1
    return chosen

def build_order(ids):
    nums = [i for i in ids if pool[i]['type'] == 'число']
    texts = [i for i in ids if pool[i]['type'] == 'текст']
    assert len(nums) <= 2
    slots = [None] * 4
    # числовые не подряд: позиции 1 и 3 (или только 1)
    num_pos = [0, 2][:len(nums)]
    for p, qid in zip(num_pos, nums):
        slots[p] = qid
    j = 0
    for qi in texts:
        while slots[j] is not None:
            j += 1
        slots[j] = qi
        j += 1
    return slots

random.seed(20261221)
sessions = []
for s in range(1, 31):
    longs = random.sample(long_ids, 2)
    budget = 2 - sum(1 for i in longs if pool[i]['type'] == 'число')
    shorts = pick_shorts(set(longs), budget)
    assert len(shorts) == 2, (s, longs, shorts)
    ids = longs + shorts
    order = build_order(ids)
    slots = []
    for pos, qid in enumerate(order, start=1):
        q = pool[qid]
        sec = random.choice([7, 8, 9]) if q['cls'] == 'короткий' else random.choice([22, 25, 28])
        slots.append({'pos': pos, 'id': qid, 'type': q['type'], 'cls': q['cls'],
                      'q': q['q'], 'ans': q['ans'], 'rng': q['rng'], 'sec': sec})
    sessions.append({'s': s, 'slots': slots})

# проверка всех сессий
for rec in sessions:
    ids = [sl['id'] for sl in rec['slots']]
    assert len(set(ids)) == 4
    cls = [sl['cls'] for sl in rec['slots']]
    assert cls.count('короткий') == 2 and cls.count('большой') == 2
    types = [sl['type'] for sl in rec['slots']]
    assert types.count('число') <= 2
    pos = [i for i, t in enumerate(types) if t == 'число']
    for a, b in zip(pos, pos[1:]):
        assert b - a > 1
print('sessions ok:', len(sessions))
print('банк в слотах:', sum(1 for rec in sessions for sl in rec['slots'] if sl['id'] <= 12), '/120')

# ============ книга ============
wb = openpyxl.Workbook()
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WF = PatternFill('solid', fgColor='1F4E79')
HF = PatternFill('solid', fgColor='2E75B6')
WRAP = Alignment(wrap_text=True, vertical='top')
CEN = Alignment(horizontal='center', vertical='center')
TF = Font(name='Calibri', size=13, bold=True, color='FFFFFF')
HRF = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
BOLD = Font(name='Calibri', size=11, bold=True)
NORM = Font(name='Calibri', size=10)

def head(ws, title, sub, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(widths))
    c = ws['A1']
    c.value = title
    c.font = TF
    c.fill = WF
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 34
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(widths))
    c = ws['A2']
    c.value = sub
    c.font = Font(name='Calibri', size=10, italic=True, color='595959')
    c.alignment = WRAP
    ws.row_dimensions[2].height = 30

def hdr_row(ws, r, headers):
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=r, column=j, value=h)
        cell.font = HRF
        cell.fill = HF
        cell.alignment = CEN
        cell.border = BORDER
    ws.row_dimensions[r].height = 30
    return r + 1

def dstyle(ws, r, ncol, h=30):
    for j in range(1, ncol + 1):
        cell = ws.cell(row=r, column=j)
        cell.border = BORDER
        cell.font = NORM
        cell.alignment = WRAP
    ws.row_dimensions[r].height = h

# Лист 1: Банк вопросов
ws = wb.active
ws.title = 'Банк вопросов'
head(ws, 'Банк вопросов для блиц-проверки («Численное решение нелинейных уравнений»)',
     '12 вопросов — дословно из Вопросы.docx; 8 — сгенерированы (открытые источники, численные методы). Классификация по правилу: <=60 символов И <=3 предложений вводной части -> короткий (5-10 с), иначе большой (20-30 с). Больших в пуле ровно 5. Диапазон числового ответа НЕ отсылается клиенту.',
     [5, 11, 64, 9, 42, 16, 13, 9])
r = 4
r = hdr_row(ws, r, ['№', 'Источник', 'Вводная часть вопроса (отсылается клиенту)', 'Тип', 'Правильный ответ (эталон)', 'Числовой диапазон (НЕ клиенту)', 'Классификация', 'Время, с'])
for qid in sorted(pool):
    q = pool[qid]
    tsec = '8' if q['cls'] == 'короткий' else '25'
    vals = [qid, q['src'], q['q'], q['type'], q['ans'], q['rng'] or '—', q['cls'] + ' (5-10 с)' if q['cls'] == 'короткий' else 'большой (20-30 с)', tsec]
    for j, v in enumerate(vals, start=1):
        ws.cell(row=r, column=j, value=v)
    dstyle(ws, r, 8, h=32 if q['cls'] == 'большой' else 18)
    r += 1
ws.freeze_panes = 'A5'

# Лист 2: 30 сессий
ws2 = wb.create_sheet('30 сессий')
head(ws2, '30 готовых сессий блиц-вопросов (по 4: 2 коротких + 2 больших)',
     'Без повторов внутри сессии; между сессиями повторы допустимы. Числовые не подряд (текст/число/текст/число или число/текст/число/текст), числовых <=2. Приоритет — банк (1-12), добивка — генерация (13-20). Время по вводной части. Лимит ответа: 60 символов / 3 предложения (гейт до отправки). Диапазон клиенту не отправляется. +5 за правильный ответ (макс 20).',
     [8, 6, 8, 60, 9, 50, 14, 18])
r = 4
r = hdr_row(ws2, r, ['Сессия', 'Слот', 'ID', 'Вводная часть (клиенту)', 'Тип', 'Ответ-эталон (не клиенту; диапазон — колонка ниже)', 'Класс: время, с', 'Диапазон (НЕ клиенту)'])
for rec in sessions:
    nnum = sum(1 for sl in rec['slots'] if sl['type'] == 'число')
    npos = [str(sl['pos']) for sl in rec['slots'] if sl['type'] == 'число']
    for sl in rec['slots']:
        vals = [rec['s'], sl['pos'], sl['id'], sl['q'], sl['type'], sl['ans'],
                '%s: %d с' % (sl['cls'], sl['sec']), sl['rng'] or '— (текст: проверка по эталону, регистр/Левенштейн<=1 на слово)']
        for j, v in enumerate(vals, start=1):
            ws2.cell(row=r, column=j, value=v)
        dstyle(ws2, r, 8, h=32 if sl['cls'] == 'большой' else 18)
        r += 1
    ws2.cell(row=r, column=1, value=rec['s']).font = BOLD
    ws2.cell(row=r, column=2, value='Итого: числовых %d [%s], не подряд: да, банк %d/генерация %d' % (
        nnum, ','.join(npos) or 'нет',
        sum(1 for sl in rec['slots'] if sl['id'] <= 12),
        sum(1 for sl in rec['slots'] if sl['id'] >= 13))).font = BOLD
    ws2.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
    ws2.row_dimensions[r].height = 18
    r += 1
ws2.freeze_panes = 'A5'

# Лист 3: Правила
ws3 = wb.create_sheet('Правила')
ws3.column_dimensions['A'].width = 120
ws3.merge_cells('A1:A1')
c = ws3['A1']
c.value = 'Правила проведения блиц-вопроса (из сессии пользователя)'
c.font = TF
c.fill = WF
c.alignment = Alignment(horizontal='center', vertical='center')
ws3.row_dimensions[1].height = 30
rules = [
 '1. На лабораторную работу формируется 4 вопроса: 2 коротких (5-10 с) + 2 больших вводных (20-30 с).',
 '2. Без повторов вопросов внутри сессии; между сессиями повторы допустимы (больших вводных всего 5).',
 '3. Порядок: числовые вопросы не подряд — текст/число/текст/число или число/текст/число/текст.',
 '4. Числовых в сессии не больше 2 (иначе их нельзя не поставить подряд в 4 слотах).',
 '5. Приоритет вопросов из банка (12), добивка сгенерированными (8).',
 '6. Время по длине ВВОДНОЙ части вопроса: <=60 символов И <=3 предложений -> короткий, иначе большой.',
 '7. Лимит ответа: 60 символов / 3 предложения (гейт до отправки).',
 '8. Текстовый ответ: регистр не важен, до 2-3 грамматических ошибок в словах (Левенштейн <= 1 на слово).',
 '9. Числовой ответ: точное значение ИЛИ попадание в numeric_range сессии (диапазон НЕ отсылается клиенту); без диапазона -> correct None («проверить вручную»); таймаут/пусто -> неправильный (-5).',
 '10. Таймер стартует после кнопки «Готов»; истечение -> неправильный ответ (-5).',
 '11. Каждый правильный ответ = +5 баллов (максимум 20 за сессию из 4 вопросов).',
 '12. Блиц открывается только при оценке работы «удовлетворительно», «хорошо», «отлично» (>=60 баллов). Если попытка проверки неудачная или оценка «неудовлетворительно» (<60) -> в файле «Результаты» в столбце Блиц (Блиц№1/№2/№3 по номеру попытки) ставится 0.',
 '13. Результаты блиц-вопросника сохраняются в файлах «Оценка_лабораторной_работы.xlsx» и «Результаты.xlsx» под соответствующим студентом и номером попытки загрузки работы.',
 '14. Диапазон хранится в банке/сессии, клиенту не отправляется (только для проверяющего).',
 '15. Состав банка: 12 вопросов дословно из «Вопросы.docx» (теория 1-6; по своему варианту 7-12) + 8 сгенерированных (ID 13-20). Больших в пуле ровно 5: банк 7,10 + генерация 13,16,19.',
]
rr = 3
for line in rules:
    cell = ws3.cell(row=rr, column=1, value=line)
    cell.alignment = WRAP
    cell.font = NORM
    ws3.row_dimensions[rr].height = 30 if len(line) > 120 else 18
    rr += 1

wb.save(OUT)
print('saved bank:', OUT)
