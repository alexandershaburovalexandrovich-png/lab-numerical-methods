# -*- coding: utf-8 -*-
"""e2e_live.py (Webapp Testing) — живой сервер по HTTP; SKIP если молчит. Фикс wb.get->wb[]."""
import json, os, sys, urllib.request, urllib.error, urllib.parse
BASE = os.environ.get('E2E_BASE', 'http://127.0.0.1:8080')
ROOT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
fails = []
def ck(n, ok, e=''):
    print(('[OK ] ' if ok else '[FAIL] ') + n + ((' ' + str(e)) if e else ''))
    if not ok: fails.append(n)
def post_json(p, o):
    d = json.dumps(o).encode('utf-8')
    r = urllib.request.Request(BASE + p, data=d, headers={'Content-Type': 'application/json'}, method='POST')
    try:
        with urllib.request.urlopen(r, timeout=60) as x: return x.status, x.read().decode('utf-8', 'replace')
    except urllib.error.HTTPError as e: return e.code, e.read().decode('utf-8', 'replace')
def mk_body(f, fn, fb, ct):
    parts = [b'--X\r\nContent-Disposition: form-data; name="%s"\r\n\r\n%s\r\n' % (k.encode('utf-8'), str(v).encode('utf-8')) for k, v in f.items()]
    parts.append(b'--X\r\nContent-Disposition: form-data; name="file"; filename="%s"\r\nContent-Type: %s\r\n\r\n' % (fn.encode('utf-8'), ct.encode('utf-8')))
    parts.append(fb); parts.append(b'\r\n--X--\r\n'); return b''.join(parts)
try:
    cfg = json.loads(urllib.request.urlopen(BASE + '/config', timeout=15).read().decode('utf-8', 'replace'))
except Exception as e:
    print('E2E_LIVE SKIP: сервер не отвечает (' + str(e)[:120] + ')'); raise SystemExit(0)
ck('live /config 200 + gigachat dict', isinstance(cfg.get('config', {}).get('gigachat'), dict), cfg.get('config', {}).get('gigachat'))
rk = post_json('/attempts/reset', {'k': 'осипов антон юрьевич|7edqcvy<gi'}); ck('live сброс попыток 200', rk[0] == 200, rk[0])
fix = os.path.join(ROOT, 'site', 'static', 'files', 'Fixture_Osipov_17.docx'); fb = open(fix, 'rb').read()
data = {'fio': 'Осипов Антон Юрьевич', 'code': '7EDqCvy<gi', 'grp': 'РИ-340918', 'zach': '1786497', 'email': 'o@e.ru'}
r = urllib.request.Request(BASE + '/upload', data=mk_body(data, 'Fixture_Osipov_17.docx', fb, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'), headers={'Content-Type': 'multipart/form-data; boundary=X'})
try:
    with urllib.request.urlopen(r, timeout=120) as x: st, t = x.status, x.read().decode('utf-8', 'replace')
except urllib.error.HTTPError as e: st, t = e.code, e.read().decode('utf-8', 'replace')
j = json.loads(t); w = j.get('work80') if j.get('work80') is not None else j.get('score')
ck('live /upload 200 + work80 [40,80] + blitz_open', st == 200 and isinstance(w, int) and 40 <= w <= 80 and j.get('blitz_open') is True, (st, w))
att = json.loads(urllib.request.urlopen(BASE + '/attempts?k=' + urllib.parse.quote('осипов антон юрьевич|7edqcvy<gi'), timeout=15).read().decode('utf-8', 'replace')).get('used', 0)
ck('live used>0 после upload', att > 0, att)
rb = post_json('/blitz/start', {'k': 'осипов антон юрьевич|7edqcvy<gi', 'session': att or 1}); jb = json.loads(rb[1])
secs = sorted([q.get('sec') for q in (jb.get('questions') or [])])
ck('live /blitz/start 200 + 4q + 10/30', rb[0] == 200 and len(jb.get('questions') or []) == 4 and secs == [10, 10, 30, 30], secs)
rr = post_json('/blitz/submit', {'k': 'осипов антон юрьевич|7edqcvy<gi', 'session': att or 1, 'attempt': att or 1,
   'answers': [{'i': 1, 'text': 'Метод половинного деления'}, {'i': 2, 'text': 'Смена знака функции на отрезке'}, {'i': 7, 'text': '7'}, {'i': 19, 'text': "|φ'(x)| >= 1"}]})
jj = json.loads(rr[1])
ck('live submit correct=4 score=+20 total>=40 passed=True work>=40', jj.get('correct') == 4 and jj.get('score') == 20 and (jj.get('work') or 0) >= 40 and (jj.get('total') or 0) >= 40 and jj.get('passed') is True, jj)
import openpyxl
wb = openpyxl.load_workbook(os.path.join(ROOT, 'Результаты.xlsx')); ws = wb['Результаты']
g4, h4 = ws.cell(row=4, column=7).value, ws.cell(row=4, column=8).value
ck('live книга G4 0-80, H4 [-20..+20]', isinstance(g4, (int, float)) and 0 <= g4 <= 80 and isinstance(h4, (int, float)) and -20 <= h4 <= 20, (g4, h4))
bl = wb['Блиц-результаты']; last = [bl.cell(row=bl.max_row, column=c).value for c in (6, 15)] if bl else [None, None]
ck('live блиц-строка last blitz=20, att>=1', isinstance(last[0], int) and last[0] >= 1 and last[1] == 20, last)
jh = wb['Журнал'] if 'Журнал' in wb.sheetnames else None
evs = [jh.cell(row=r, column=3).value for r in range(4, jh.max_row + 1)] if jh else []
ck('live журнал: сдача + блиц-итог', isinstance(evs, list) and 'сдача' in evs and 'блиц-итог' in evs, evs[-3:])
print('E2E_LIVE', 'ALL OK' if not fails else 'FAILS: ' + ', '.join(fails))
raise SystemExit(1 if fails else 0)
