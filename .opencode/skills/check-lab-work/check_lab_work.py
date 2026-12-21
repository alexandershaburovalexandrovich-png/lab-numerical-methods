# -*- coding: utf-8 -*-
"""
Шаблон генератора Excel-оценки лабораторной работы по критериям.
Как использовать (см. скилл check-lab-work):
  1. Извлеки текст работы (pymupdf) и критериев (python-docx) в файлы.
  2. Прочитай оба файла, оцени каждый пункт критериев по фактам из работы.
  3. Заполни блок "EVAL" ниже: пути, метаданные, баллы и комментарии.
  4. Запусти: $env:PYTHONIOENCODING='utf-8'; python check_lab_work.py
Скрипт сам создаёт книгу из двух листов: «Оценка по критериям» и «Итог».
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ============================ НАСТРОЙКА (EVAL) ============================
PDF_FILE = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\ОбразецЭталонногоРешенияЛабораторнойРаботы.pdf'
DOCX_FILE = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Критерии_оценивания_лабораторной_работы.docx'
OUT_FILE = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr\Оценка_лабораторной_работы.xlsx'

WORK_META = {
    'студент': 'Осипов Антон Юрьевич',
    'группа': 'РИ-340918 (подгруппа ПИ-03)',
    'вариант': '№17',
    'преподаватель': 'Шабуров Александр Александрович',
    'дисциплина': 'Численные методы',
    'работа': 'Практическая работа №5 «Численное решение нелинейных уравнений»',
    'дата': '07.10.2026',
    'страниц_pdf': 6,
    'изображений_pdf': 0,  # из doc.page_count / sum(len(p.get_images()) for p in doc)
}

# Разделы: (заголовок, макс_по_разделу_для_итога, набрано_для_итога)
SECTIONS = [
    ('Работоспособность кода (раздел 2)', 25, 0),
    ('Оформление и грамотность (раздел 3)', 15, 9),
    ('Вычисления по методам (раздел 4)', 40, 40),
    ('Сводная таблица (раздел 5)', 10, 8),
    ('Ответы на вопросы на сайте (раздел 6)', 10, 0),
    ('Штрафы (раздел 7)', 0, 0),
    ('Бонус (раздел 8, не более +5)', 5, 0),
]

# Построчные пункты листа «Оценка по критериям».
# Вид строки: ('SEC', 'Заголовок раздела') либо
# ('ITEM', номер, 'формулировка', макс, набрано, 'комментарий-доказательство').
ROWS = [
    ('SEC', '1. Общие сведения о работе (не оценивается)'),
    ('ITEM', '', 'Студент / группа / вариант / преподаватель', '', '',
     'Заполни фактами из шапки работы: ФИО, группа, вариант, преподаватель, дисциплина, тема, дата.'),
    ('SEC', '2. Работоспособность кода на языке Python — 25 баллов'),
    ('ITEM', '', 'Программа запускается без ошибок и реализует все четыре метода', 10, 0,
     'Если кода в PDF нет — 0. Если есть — проверь запуск, перечисли методы, отметь замечания.'),
    ('ITEM', '', 'Результаты корректны: корни совпадают с ручными вычислениями и ε', 8, 0, ''),
    ('ITEM', '', 'Код структурирован: функции отдельно, комментарии, параметры в начале', 4, 0, ''),
    ('ITEM', '', 'Проверка условия сходимости и вывод сообщения при нарушении', 3, 0, ''),
    ('SEC', '3. Целостность оформления и грамотность — 15 баллов'),
    ('ITEM', '3.1', 'Титульный лист с вариантом, цель работы, ход работы, выводы', 5, 4,
     'Что есть в шапке и разделах; отметь, если нет раздела «Цель работы».'),
    ('ITEM', '3.2', 'График по каждому методу отдельно (4 графика, подписаны и пронумерованы)', 4, 0,
     'Ставь баллы только по факту: число изображений в PDF = ' + str(WORK_META['изображений_pdf']) + '. 0 изображений = 0 баллов.'),
    ('ITEM', '3.3', 'Формулы набраны корректно, таблицы подписаны и пронумерованы', 3, 2, ''),
    ('ITEM', '3.4', 'Грамотность: орфография, пунктуация, научный стиль', 3, 3, ''),
    ('SEC', '4. Подробные вычисления по методам — 40 баллов (по 10 за каждый из 4 методов)'),
    ('ITEM', '4.1', 'Метод половинного деления (дихотомии)', 10, 10,
     '3 формулы по варианту + 4 итерации с числами + 2 проверка сходимости (смена знака f(a)·f(b)<0) + 1 отклонение от ε на итерациях.'),
    ('ITEM', '4.2', 'Метод простых итераций', 10, 10,
     'Формула φ(x) с числами; итерации; |φ\'|≤q<1; критерий останова Δ_n≤ε.'),
    ('ITEM', '4.3', 'Метод Ньютона (касательных)', 10, 10,
     'Формула с числами; итерации (x0 по условию Фурье); f(x0)·f\'\'(x0)>0; |x_{n+1}-x_n| и/или |f|/m1≤ε.'),
    ('ITEM', '4.4', 'Метод хорд', 10, 10,
     'Формула с фиксированной точкой; итерации; выбор точки по f·f\'\'>0; |x_{n+1}-x_n|≤ε.'),
    ('ITEM', '', 'Дополнительно (сверх требований): прочие методы', '-', '-', 'Отметь наличие, в баллы не входит.'),
    ('SEC', '5. Сводная таблица по методам — 10 баллов'),
    ('ITEM', '5.1', 'Сравнение 4 методов: число итераций, корень, фактическая погрешность', 5, 3,
     'Нет столбца «фактическая погрешность» (только требуемая ε) — минус 2.'),
    ('ITEM', '5.2', 'Анализ: какой метод быстрее и почему, связь с начальным приближением', 5, 5, ''),
    ('SEC', '6. Ответы на вопросы на сайте — 10 баллов'),
    ('ITEM', '6.1', '5 вопросов из банка (по 2 балла за правильный ответ)', 10, 0,
     'Ответы приведены в работе? Если нет — 0.'),
    ('SEC', '7. Штрафы'),
    ('ITEM', '7.1', 'Выполнен не свой вариант', 0, 0, ''),
    ('ITEM', '7.2', 'Полное совпадение работ у двух и более студентов', 0, 0, ''),
    ('ITEM', '7.3', 'Ошибка в титульном листе (первая / повторная)', 0, 0, ''),
    ('SEC', '8. Бонусная часть — до +5 баллов'),
    ('ITEM', '8.1', 'График с демонстрацией сходимости метода к решению', 5, 0,
     'Изображений в PDF: ' + str(WORK_META['изображений_pdf']) + '. Нет графиков — бонус 0.'),
]

# ============================ ГЕНЕРАТОР (не менять) ============================
TITLE_FONT = Font(name='Calibri', size=14, bold=True, color='FFFFFF')
TITLE_FILL = PatternFill('solid', fgColor='1F4E79')
SEC_FONT = Font(name='Calibri', size=12, bold=True, color='1F4E79')
SEC_FILL = PatternFill('solid', fgColor='D6E4F0')
HDR_FONT = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
HDR_FILL = PatternFill('solid', fgColor='2E75B6')
BOLD = Font(name='Calibri', size=11, bold=True)
NORM = Font(name='Calibri', size=11)
TOTAL_FONT = Font(name='Calibri', size=12, bold=True, color='C00000')
TOTAL_FILL = PatternFill('solid', fgColor='FCE4D6')
GRADE_FONT = Font(name='Calibri', size=14, bold=True, color='C00000')
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP_TOP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center')


def style_row(ws, r, font=None, fill=None, wrap_cols=(), center_cols=(), height=None):
    for j in range(1, 6):
        cell = ws.cell(row=r, column=j)
        cell.border = BORDER
        if font is not None:
            cell.font = font
        if fill is not None:
            cell.fill = fill
    for j in wrap_cols:
        ws.cell(row=r, column=j).alignment = WRAP_TOP
    for j in center_cols:
        ws.cell(row=r, column=j).alignment = CENTER
    if height:
        ws.row_dimensions[r].height = height


def build(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Оценка по критериям'
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 62
    ws.column_dimensions['C'].width = 11
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 90

    ws.merge_cells('A1:E1')
    c = ws['A1']
    c.value = 'Оценка лабораторной работы по критериям'
    c.font = TITLE_FONT
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    meta = ('Работа: {работа}. {студент}, группа {группа}, вариант {вариант}. '
            'Преподаватель: {преподаватель}. Документ: {страниц_pdf} стр., изображений: {изображений_pdf}.').format(**WORK_META)
    ws.merge_cells('A2:E2')
    c = ws['A2']
    c.value = meta
    c.font = Font(name='Calibri', size=10, italic=True, color='595959')
    c.alignment = WRAP_TOP
    ws.row_dimensions[2].height = 28

    headers = ['№', 'Критерий', 'Макс.', 'Набрано', 'Комментарий (что фактически есть в работе / чего не хватает)']
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=j, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        cell.border = BORDER
    ws.row_dimensions[4].height = 30

    r = 5
    for row in ROWS:
        if row[0] == 'SEC':
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
            ws.cell(row=r, column=2, value=row[1]).font = SEC_FONT
            style_row(ws, r, font=SEC_FONT, fill=SEC_FILL, height=22)
        else:
            _, num, crit, mx, got, comment = row
            ws.cell(row=r, column=1, value=num).alignment = CENTER
            ws.cell(row=r, column=2, value=crit).alignment = WRAP_TOP
            ws.cell(row=r, column=3, value=mx).alignment = CENTER
            ws.cell(row=r, column=4, value=got).alignment = CENTER
            ws.cell(row=r, column=5, value=comment).alignment = WRAP_TOP
            style_row(ws, r, font=NORM, height=60 if comment else 18)
        r += 1

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.cell(row=r, column=1, value='ИТОГОВАЯ ВЕДОМОСТЬ').font = SEC_FONT
    style_row(ws, r, font=SEC_FONT, fill=SEC_FILL)
    r += 1
    for label, mx, got in SECTIONS:
        ws.cell(row=r, column=2, value=label).font = BOLD
        ws.cell(row=r, column=3, value=mx).alignment = CENTER
        ws.cell(row=r, column=4, value=got).alignment = CENTER
        style_row(ws, r)
        r += 1
    total_got = sum(got for _, _, got in SECTIONS)
    ws.cell(row=r, column=2, value='ИТОГО (не более 100)').font = TOTAL_FONT
    ws.cell(row=r, column=3, value=100).font = TOTAL_FONT
    ws.cell(row=r, column=3).alignment = CENTER
    ws.cell(row=r, column=4, value=min(total_got, 100)).font = TOTAL_FONT
    ws.cell(row=r, column=4).alignment = CENTER
    style_row(ws, r, font=TOTAL_FONT, fill=TOTAL_FILL)
    r += 2

    ws.cell(row=r, column=2, value='Перевод в пятибалльную шкалу (по критериям):').font = BOLD
    r += 1
    for band, mark in [('90-100', 'отлично'), ('75-89', 'хорошо'), ('60-74', 'удовлетворительно'), ('менее 60', 'не зачтено')]:
        ws.cell(row=r, column=2, value=band).alignment = CENTER
        ws.cell(row=r, column=3, value=mark).alignment = CENTER
        style_row(ws, r)
        r += 1
    r += 1
    grade = 'отлично' if total_got >= 90 else 'хорошо' if total_got >= 75 else 'удовлетворительно' if total_got >= 60 else 'не зачтено'
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    ws.cell(row=r, column=2, value='Итоговая оценка работы: %d баллов -> «%s».' % (total_got, grade)).font = GRADE_FONT
    r += 2

    ws.cell(row=r, column=2, value='Главные разрывы (что нужно добавить до 100):').font = BOLD
    r += 1
    gaps = [
        '1. Приложить работающий код Python по 4 методам — до +25 (раздел 2).',
        '2. Построить 4 отдельных подписанных графика сходимости — до +4 (раздел 3) и до +5 бонуса (раздел 8).',
        '3. Добавить раздел «Цель работы» — +1.',
        '4. Столбец «фактическая погрешность» в сводной таблице + подписать/пронумеровать таблицы — до +2.',
        '5. Пройти 5 вопросов на сайте после загрузки работы — до +10 (раздел 6).',
    ]
    for g in gaps:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        cell = ws.cell(row=r, column=2, value=g)
        cell.alignment = WRAP_TOP
        cell.font = NORM
        ws.row_dimensions[r].height = 28
        r += 1

    ws.freeze_panes = 'A5'

    ws2 = wb.create_sheet('Итог')
    ws2.column_dimensions['A'].width = 38
    ws2.column_dimensions['B'].width = 20
    ws2.column_dimensions['C'].width = 70
    ws2.merge_cells('A1:C1')
    c = ws2['A1']
    c.value = 'Итоги оценки (сводка)'
    c.font = TITLE_FONT
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws2.row_dimensions[1].height = 30

    rows2 = [
        ('Проверяемый файл', PDF_FILE, '%d страниц, изображений: %d' % (WORK_META['страниц_pdf'], WORK_META['изображений_pdf'])),
        ('Файл критериев', DOCX_FILE, '100-балльная шкала: код 25, оформление 15, вычисления 40, сводная таблица 10, сайт 10, бонус до +5'),
        ('Вариант', WORK_META['вариант'], WORK_META['дисциплина'] + ', ' + WORK_META['работа']),
        ('Студент / группа', WORK_META['студент'] + ' / ' + WORK_META['группа'], 'Преподаватель: ' + WORK_META['преподаватель']),
        ('', '', ''),
        ('Раздел', 'Баллы', 'Комментарий'),
    ] + [(label, '%d / %d' % (got, mx), '') for label, mx, got in SECTIONS] + [
        ('ИТОГО', '%d / 100' % total_got, 'Потолок 100 не превышен' if total_got <= 100 else 'Срезано до 100'),
        ('Оценка по пятибалльной шкале', grade, 'Порог «удовлетворительно» — 60 баллов'),
    ]
    rr = 3
    for a, b, cmt in rows2:
        ca, cb, cc = ws2.cell(row=rr, column=1, value=a), ws2.cell(row=rr, column=2, value=b), ws2.cell(row=rr, column=3, value=cmt)
        if a == 'Раздел':
            for cl in (ca, cb, cc):
                cl.font = HDR_FONT
                cl.fill = HDR_FILL
                cl.alignment = CENTER
        elif a in ('ИТОГО', 'Оценка по пятибалльной шкале'):
            for cl in (ca, cb, cc):
                cl.font = TOTAL_FONT
                cl.fill = TOTAL_FILL
        else:
            ca.font = BOLD
            cc.alignment = WRAP_TOP
        for j in range(1, 4):
            ws2.cell(row=rr, column=j).border = BORDER
        rr += 1

    wb.save(path)
    print('saved:', path)
    print('total:', total_got, 'grade:', grade)


if __name__ == '__main__':
    build(OUT_FILE)
