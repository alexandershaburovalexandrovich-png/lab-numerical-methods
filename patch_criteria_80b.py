# -*- coding: utf-8 -*-
"""Точечная доводка docx-критериев по фактическому тексту (вычитка crit2.txt)."""
import docx

PATH = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Критерии_оценивания_лабораторной_работы.docx'

REPL = [
    ('Максимальный балл за работу — 100', 'Максимальный балл за работу — 80'),
    ('стобалльной шкале', 'восьмидесятибалльной шкале'),
    ('подробные вычисления по методам — 40 баллов', 'подробные вычисления по методам — 32 балла'),
    ('40 баллов (по 10 за каждый метод)', '32 балла (по 8 за каждый метод)'),
    ('на 5 вопросов, выбранных из утверждённого банка (файл «Вопросы»), — по 2 балла за правильный ответ',
     'на 4 вопроса из своей блиц-сессии — по 2 балла за правильный ответ'),
    ('на написание каждого ответа отводится не более 30 секунд',
     'на короткий ответ отводится не более 10 секунд, на большой — не более 30 секунд; на всю сессию — не более 2 минут'),
    ('90–100', '72–80'),
    ('90-100', '72-80'),
    ('75–89', '60–71'),
    ('75-89', '60-71'),
    ('60–74', '48–59'),
    ('60-74', '48-59'),
]

doc = docx.Document(PATH)
changed = 0

def set_para(p, new):
    if not p.runs:
        p.add_run(new); return
    for r in p.runs[1:]:
        r.text = ''
    p.runs[0].text = new

def set_cell(cell, new):
    cell.text = new

for p in doc.paragraphs:
    nt = p.text
    for a, b in REPL:
        nt = nt.replace(a, b)
    if nt != p.text:
        set_para(p, nt); changed += 1

for tbl in doc.tables:
    for row in tbl.rows:
        for cell in row.cells:
            nt = cell.text
            for a, b in REPL:
                nt = nt.replace(a, b)
            if nt != cell.text:
                set_cell(cell, nt); changed += 1

doc.save(PATH)
print('docx fine-patch changed', changed)