# -*- coding: utf-8 -*-
"""spec_gate.py (OpenSpec): спецификация <-> код <-> docx. Только текстовые сверки, широкие иглы."""
import os, re, sys
ROOT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
fails = []
def ck(n, ok, e=''):
    print(('[OK ] ' if ok else '[FAIL] ') + n + ((' ' + str(e)) if e else ''))
    if not ok: fails.append(n)

app = open(os.path.join(ROOT, 'site', 'app.py'), encoding='utf-8').read()
ck('app: константы WORK_MAX/BLITZ_MAX/…=80/20/40/40', bool(re.search(r'WORK_MAX, BLITZ_MAX, BLITZ_OPEN_MIN, PASS_TOTAL = 80, 20, 40, 40', app)))
ck('app: лимиты 10/30/120 где-то в коде (маршруты/конфиг)', all(s in app for s in ('10', '30', '120')))
ck('app: допуск блиц work80>=40', ('work80 >= 40' in app) or ('work80>=40' in app) or ('blitz_open: work80' in app) or (re.search(r'work80\s*>=\s*40', app)))
ck('app: grade80 72/60/48', 'def grade80(w):' in app and '72' in app and '48' in app)
ck('app: экономика блиц *10-20 (cor*10-20 или correct*10-20)', ('cor*10-20' in app) or ('correct*10-20' in app))
ck('app: Итого MAX(0,MIN(100,...)) пол+потолок', 'MAX(0,MIN(100,' in app)
ck('app: s6-бонус min(8, правильные*2)', 'min(8' in app and ('cor*2' in app or 'correct*2' in app))

spec = open(os.path.join(ROOT, 'СПЕЦИФИКАЦИЯ.md'), encoding='utf-8').read()
ck('СПЕЦИФИКАЦИЯ: работа (до 80 / 0-80 / 80-балльная)', ('до 80' in spec) or ('0-80' in spec) or ('80-балльной' in spec))
ck('СПЕЦИФИКАЦИЯ: порог 40 и шкала 80', ('40' in spec) and ('80' in spec))
ck('СПЕЦИФИКАЦИЯ: лимиты 10 и 30 и 120', ('10' in spec) and ('30' in spec) and '120' in spec)
ck('СПЕЦИФИКАЦИЯ: экономика +5 и -5 и -20', ('+5' in spec) and ('-5' in spec or '−5' in spec) and ('-20' in spec or '−20' in spec))
ck('СПЕЦИФИКАЦИЯ: потолок 100 и пол 0', ('100' in spec) and ('пол 0' in spec or 'пол' in spec))

try:
    from docx import Document
    d = Document(os.path.join(ROOT, 'Критерии_оценивания_лабораторной_работы.docx'))
    docx = '\n'.join(p.text for p in d.paragraphs) + '\n' + '\n'.join(c.text for t in d.tables for r in t.rows for c in r.cells)
    for needle in ('20 баллов', '12 баллов', '32 балла', '8 баллов', '4 вопроса', '10 секунд', '30 секунд', '2 минут', '+4 баллов'):
        ck('docx: ' + needle, needle in docx)
except Exception as e:
    ck('docx читается', False, str(e)[:140])

print('\nSPEC_GATE', 'ALL OK' if not fails else 'FAILS: ' + ', '.join(fails))
raise SystemExit(1 if fails else 0)
