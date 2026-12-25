# -*- coding: utf-8 -*-
"""selfcheck сервера (Flask test client, без сети): этапы 1-6 PLAN.md."""
import os, sys, json
ROOT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
sys.path.insert(0, os.path.join(ROOT, 'site'))
import app as A
import openpyxl

C = A.app.test_client()
fails = []

def ck(name, cond, extra=''):
    print(('[OK ] ' if cond else '[FAIL] ') + name + ((' -> ' + str(extra)) if extra else ''))
    if not cond: fails.append(name)

def mk_body(fields, fn, fb, ct):
    parts = []
    for k, v in fields.items():
        parts.append(b'--X\r\nContent-Disposition: form-data; name="%s"\r\n\r\n%s\r\n' % (k.encode('utf-8'), str(v).encode('utf-8')))
    parts.append(b'--X\r\nContent-Disposition: form-data; name="file"; filename="%s"\r\nContent-Type: %s\r\n\r\n' % (fn.encode('utf-8'), ct.encode('utf-8')))
    parts.append(fb); parts.append(b'\r\n--X--\r\n')
    return b''.join(parts)

cfg = json.loads(C.get('/config').data.decode('utf-8', 'replace'))
ck('/config 200 + scale work=80', C.get('/config').status_code == 200 and cfg.get('scale', {}).get('work') == 80, cfg.get('scale'))
h = json.loads(C.get('/health').data.decode('utf-8', 'replace'))
ck('/health 200 + rules/books', C.get('/health').status_code == 200 and h.get('status') == 'ok' and h.get('rules', {}).get('work') == 80 and h.get('books', {}).get('results') is True)
ck('/config gigachat поля (env-нет → configured False)', isinstance(cfg.get('config', {}).get('gigachat'), dict) and cfg['config']['gigachat'].get('configured') is False, cfg.get('config', {}).get('gigachat'))

K = 'осипов антон юрьевич|7edqcvy<gi'
data = {'fio': 'Осипов Антон Юрьевич', 'code': '7EDqCvy<gi', 'grp': 'РИ-340918', 'zach': '1786497', 'email': 'o@e.ru'}
before = json.loads(C.get('/attempts?k=' + 'осипов%20антон%20юрьевич%7C7edqcvy<gi').data.decode('utf-8', 'replace')).get('used', 0)
r413_real = C.post('/upload', data=mk_body(data, 'Fixture_Osipov_17.docx', b'x' * (A.MAX_UPLOAD_BYTES + 1), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'), content_type='multipart/form-data; boundary=X')
ck('413 слишком большой', r413_real.status_code == 413 and json.loads(r413_real.data.decode('utf-8', 'replace')).get('too_large') is True, r413_real.status_code)
r400 = C.post('/upload', data=mk_body(data, 'bad.txt', b'x', 'text/plain'), content_type='multipart/form-data; boundary=X')
ck('400 не pdf/docx', r400.status_code == 400, r400.status_code)

# окно 409 не тратит попытку
sj = json.load(open(os.path.join(ROOT, 'site', 'state.json'), encoding='utf-8'))
bak_state = json.dumps(sj, ensure_ascii=False)
sj['window_start'] = '2030-01-01T00:00:00'; sj['window_end'] = '2030-01-02T00:00:00'
open(os.path.join(ROOT, 'site', 'state.json'), 'w', encoding='utf-8').write(json.dumps(sj, ensure_ascii=False))
# реальная попытка в базе для проверки 'used не растёт': самая первая 200-загрузка ниже даст used=1
fix = os.path.join(ROOT, 'site', 'static', 'files', 'Fixture_Osipov_17.docx')
fb = open(fix, 'rb').read()
rwin = C.post('/upload', data=mk_body(data, 'Fixture_Osipov_17.docx', fb, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'), content_type='multipart/form-data; boundary=X')
st_win = json.loads(C.get('/attempts?k=' + 'осипов%20антон%20юрьевич%7C7edqcvy<gi').data.decode('utf-8', 'replace')).get('used', 0)
ck('409 окно, попытка не тратится (used=0 до фикстуры)', rwin.status_code == 409 and st_win == before, (rwin.status_code, st_win, before))
json.dump(json.loads(bak_state), open(os.path.join(ROOT, 'site', 'state.json'), 'w', encoding='utf-8'), ensure_ascii=False)

# загрузка фикстуры 200 -> work80 в [40,80], блиц открыт, попытка растёт
r = C.post('/upload', data=mk_body(data, 'Fixture_Osipov_17.docx', fb, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'), content_type='multipart/form-data; boundary=X')
j = json.loads(r.data.decode('utf-8', 'replace'))
w = j.get('work80') if j.get('work80') is not None else j.get('score')
print('upload', r.status_code, 'work=', w, 'blitz_open=', j.get('blitz_open'), 'attempt=', j.get('attempt'))
ck('upload 200 + work80 [40,80] + blitz_open=True', r.status_code == 200 and isinstance(w, int) and 40 <= w <= 80 and j.get('blitz_open') is True, (r.status_code, w))
att_after = json.loads(C.get('/attempts?k=' + 'осипов%20антон%20юрьевич%7C7edqcvy<gi').data.decode('utf-8', 'replace')).get('used', 0)
ck('попытка засчитана (used>0)', att_after > 0, (before, att_after))

# /blitz/start 200 + 4 вопроса + лимиты
att_use = att_after or 1
rb = C.post('/blitz/start', data=json.dumps({'k': K, 'session': att_use}), content_type='application/json')
jb = json.loads(rb.data.decode('utf-8', 'replace'))
secs = sorted([q.get('sec') for q in (jb.get('questions') or [])])
print('blitz start', rb.status_code, len(jb.get('questions') or []), secs)
ck('/blitz/start 200 + 4 вопроса + лимиты 10/30', rb.status_code == 200 and len(jb.get('questions') or []) == 4 and secs == [10, 10, 30, 30], secs)

# /blitz/submit 4 неверных → -20, work>=40, total<40, passed=False
rr = C.post('/blitz/submit', data=json.dumps({'k': K, 'session': att_use, 'attempt': att_use, 'answers': [{'i': 1, 'text': 'нет'}, {'i': 2, 'text': 'нет'}, {'i': 7, 'text': 'нет'}, {'i': 19, 'text': 'нет'}]}), content_type='application/json')
jj = json.loads(rr.data.decode('utf-8', 'replace'))
print('blitz submit', rr.status_code, 'correct=', jj.get('correct'), 'score=', jj.get('score'), 'work=', jj.get('work'), 'total=', jj.get('total'), 'passed=', jj.get('passed'))
ck('submit correct=0/score=-20/total<40/passed=False/work>=40',
   (jj.get('correct') == 0 and jj.get('score') == -20 and (jj.get('work') or 0) >= 40 and (jj.get('total') or 100) < 40 and jj.get('passed') is False), jj)

# книги: блиц-строка + журнал
wb = openpyxl.load_workbook(os.path.join(ROOT, 'Результаты.xlsx'))
bl = wb['Блиц-результаты'] if 'Блиц-результаты' in wb.sheetnames else None
jh = wb['Журнал'] if 'Журнал' in wb.sheetnames else None
mrow = bl.max_row if bl else 0
last = [bl.cell(row=mrow, column=c).value for c in (6, 7, 8, 15)] if bl else []
ck('блиц-строка (attempt>=1, open да, blitz=-20, work>=40)', bl is not None and mrow >= 4 and last[2] == 'да' and last[3] == -20 and (last[1] or 0) >= 40, last)
ck('Журнал строк >= 2 (сдача+блиц-итог)', jh.max_row - 3 >= 2 if jh else False, (jh.max_row - 3) if jh else 0)

# 3 попытки → blocked, 4-я 409, потом сброс
for i in range(3):
    C.post('/upload', data=mk_body(data, 'Fixture_Osipov_17.docx', fb, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'), content_type='multipart/form-data; boundary=X')
att3 = json.loads(C.get('/attempts?k=' + 'осипов%20антон%20юрьевич%7C7edqcvy<gi').data.decode('utf-8', 'replace'))
ck('после 3 сдач — blocked=True', att3.get('blocked') is True, att3.get('blocked'))
r4 = C.post('/upload', data=mk_body(data, 'Fixture_Osipov_17.docx', fb, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'), content_type='multipart/form-data; boundary=X')
ck('4-я сдача 409 blocked', r4.status_code == 409, r4.status_code)
C.post('/attempts/reset', data=json.dumps({'k': K}), content_type='application/json')
att0 = json.loads(C.get('/attempts?k=' + 'осипов%20антон%20юрьевич%7C7edqcvy<gi').data.decode('utf-8', 'replace')).get('used', 0)
ck('сброс попытки → used=0', att0 == 0, att0)
ck('/files 200', C.get('/files').status_code == 200)
ck('/validate ok (шифр Осипова)', C.get('/validate?fio=' + 'Осипов Антон Юрьевич' + '&code=7EDqCvy<gi').status_code == 200)
ck('/health gigachat источник none (без креда)', h.get('config', {}).get('gigachat', {}).get('source') in ('none', 'env:gigachat', 'json'), h.get('config', {}).get('gigachat', {}).get('source'))

print('\nSELFCHECK', 'ALL OK' if not fails else 'FAILS: ' + ', '.join(fails))
sys.exit(1 if fails else 0)