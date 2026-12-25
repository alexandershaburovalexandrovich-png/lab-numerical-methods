# -*- coding: utf-8 -*-
"""Пересчёт шкалы критериев 100 -> 80 в Критерии_оценивания_лабораторной_работы.docx
(по спецификации СПЕЦИФИКАЦИЯ.md §5.1). Значения таблиц и текстовых строк."""
import docx

PATH = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Критерии_оценивания_лабораторной_работы.docx'

# точные замены (порядок: от длинных к коротким, чтобы не частить)
REPL = [
    ('максимум баллов за работу - 100', 'максимум баллов за работу - 80'),
    ('100 баллов', '80 баллов'),
    ('100-балльная шкала', '80-балльная шкала'),
    ('- 40 баллов (по 10 за каждый из 4 методов)', '- 32 балла (по 8 за каждый из 4 методов)'),
    ('40 баллов (по 10 за каждый)', '32 балла (по 8 за каждый)'),
    ('25 баллов', '20 баллов'),
    ('15 баллов', '12 баллов'),
    ('10 баллов', '8 баллов'),
    ('5 вопросов из банка (по 2 балла за правильный ответ)', '4 вопроса из сессии (по 2 балла за правильный ответ)'),
    ('до +5 баллов', 'до +4 баллов'),
    ('+5 баллов (график сходимости)', '+4 балла (график сходимости)'),
    ('90-100', '72-80'),
    ('75-89', '60-71'),
    ('60-74', '48-59'),
    ('менее 60', 'менее 48'),
]

# точечные замены значений в таблицах (по 100-шкальным ячейкам)
TABLE_REPL = [
    ('10', '8'), ('8', '6'), ('4', '3'), ('3', '3'),   # табл.0: 10/8/4/3 -> 8/6/3/3 (пары ниже точнее)
]

def norm_cell(s):
    return s.strip()

def apply_text(text):
    for a, b in REPL:
        text = text.replace(a, b)
    return text

def set_cell(cell, new):
    try:
        cell.text = new
    except Exception as e:
        print('cell err', e)

def set_para(p, new):
    # сохранить первый run, очистить остальные
    if len(p.runs) == 0:
        p.add_run(new)
        return
    first = p.runs[0]
    for r in p.runs[1:]:
        r.text = ''
    first.text = new

count = 0
doc = docx.Document(PATH)

# параграфы
for p in doc.paragraphs:
    nt = apply_text(p.text)
    if nt != p.text:
        set_para(p, nt)
        count += 1

# таблицы: сначала точные текстовые замены значений, потом REPL внутри ячеек
# табл.0: 10 8 4 3 -> 8 6 3 3  (по позициям: [0] критерий-макс 10 -> 8, [1] 8 -> 6, [2] 4 -> 3, [3] 3 -> 3)
def patch_table_values(doc):
    maps = {
        0: ['8', '6', '3', '3'],   # таблица 0: работоспособность
        1: ['4', '3', '3', '2'],   # таблица 1: оформление
        2: ['2', '3', '2', '1'],   # таблица 2: по методу (8 всего)
        3: ['4', '4'],             # таблица 3: сводная
    }
    for ti, vals in maps.items():
        if ti >= len(doc.tables):
            continue
        tbl = doc.tables[ti]
        # последняя колонка = максимум; строки данных (пропустить шапку row0)
        r = 1
        for v in vals:
            if r >= len(tbl.rows):
                break
            cells = tbl.rows[r].cells
            if len(cells) >= 2:
                set_cell(cells[-1], v)
            r += 1

patch_table_values(doc)

for ti, tbl in enumerate(doc.tables):
    for row in tbl.rows:
        for cell in row.cells:
            nt = apply_text(cell.text)
            if nt != cell.text:
                # заменить только текст последней колонки не трогаем — apply_text к числам не применится
                set_cell(cell, nt)
                count += 1

doc.save(PATH)
print('docx patched, changed', count)