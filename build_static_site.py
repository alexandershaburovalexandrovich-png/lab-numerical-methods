# -*- coding: utf-8 -*-
"""Собирает статическую копию публичного сайта из site/index.html и кладёт в клон
sites/lab-numerical-methods/site/ (+ files/*.docx, .sourcecraft/sites.yaml).
Статический режим: авто-детект по hostname (не localhost -> статика), fetch переопределён
на локальные реализации (валидация формата кода, попытки в localStorage, демо-блиц на клиенте)."""
import os, shutil

BASE = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
SERVED = os.path.join(BASE, 'site', 'index.html')
CLONE = os.path.join(BASE, 'sites', 'lab-numerical-methods')
SITE_DIR = os.path.join(CLONE, 'site')
FILES_DIR = os.path.join(SITE_DIR, 'files')

OVERRIDE_JS = r"""
(function () {
  var STATIC = !/^(127\.0\.0\.1|localhost)(:\d+)?$/.test(location.hostname);
  if (!STATIC) return;
  var FILES = ['files/Критерии_оценивания.docx', 'files/Лабораторная_Численное_решение.docx'];
  var DEMOS = [
    {s: 1, slots: [
      {id: 2, type: 'текст', cls: 'короткий', q: 'В чём состоит условие применимости метода бисекции?', ans: 'Смена знака функции на отрезке', rng: '', sec: 8},
      {id: 7, type: 'число', cls: 'большой', q: 'Сколько итераций выполнил метод половинного деления в вашей работе?', ans: 'Число из работы студента', rng: '5-10', sec: 25},
      {id: 18, type: 'число', cls: 'короткий', q: 'Сколько знаков после запятой гарантирует точность 0,001?', ans: '3', rng: '3', sec: 8},
      {id: 10, type: 'число', cls: 'большой', q: 'Сколько итераций выполнил метод простой итерации в вашей работе?', ans: 'Число из работы студента', rng: '4-12', sec: 25}
    ]},
    {s: 2, slots: [
      {id: 4, type: 'текст', cls: 'короткий', q: 'Какова скорость сходимости метода хорд?', ans: 'Сверхлинейная', rng: '', sec: 8},
      {id: 19, type: 'текст', cls: 'большой', q: 'При каком условии метод простой итерации расходится (по модулю производной φ)?', ans: '|φ\'(x)| >= 1', rng: '', sec: 25},
      {id: 14, type: 'число', cls: 'короткий', q: 'Сколько начальных приближений нужно методу секущих?', ans: '2', rng: '2', sec: 8},
      {id: 13, type: 'текст', cls: 'большой', q: 'Какова скорость сходимости метода бисекции (порядок сходимости)?', ans: 'Линейная', rng: '', sec: 25}
    ]}
  ];
  var ATT = function () { try { return parseInt(localStorage.getItem('att_' + KEY()) || '0', 10); } catch (e) { return 0; } };
  function leven(a, b) { if (a === b) return 0; if (a.length > b.length) { var t = a; a = b; b = t; } var p = []; for (var i = 0; i <= a.length; i++) p[i] = i; for (var j = 0; j < b.length; j++) { var cur = [j + 1]; for (var i2 = 0; i2 < a.length; i2++) { cur.push(Math.min(p[i2 + 1] + 1, cur[i2] + 1, p[i2] + (a[i2] === b[j] ? 0 : 1))); } p = cur; } return p[p.length - 1]; }
  function textOk(given, etal) { var g = (given || '').toLowerCase().replace(/ё/g, 'е').split(/\s+/).filter(Boolean); var e = (etal || '').toLowerCase().replace(/ё/g, 'е').split(/\s+/).filter(Boolean); if (!g.length) return false; var ok = 0; g.forEach(function (w) { for (var i = 0; i < e.length; i++) if (leven(w, e[i]) <= 1) ok++; }); return ok >= Math.max(1, g.length - 1) && ok >= e.length - 1; }
  function numOk(given, rng) { try { var v = parseFloat(String(given).replace(',', '.')); if (isNaN(v)) return false; if (rng) { var p = String(rng).split('-'); return v >= parseFloat(p[0]) && v <= parseFloat(p[1]); } return true; } catch (e) { return false; } }
  function setFiles () { var b = el('files'); if (!b) return; b.innerHTML = ''; FILES.forEach(function (f) { var a = document.createElement('a'); a.href = f; a.target = '_blank'; a.textContent = '📄 ' + f.split('/').pop(); b.appendChild(a); }); }
  function showAttempts () { var t = el('attempts'); if (!t) return; var n = ATT(); var blk = n >= 3; t.innerHTML = 'Попыток использовано: <b>' + n + '</b> из 3' + (blk ? ' — <b style="color:var(--danger)">доступ заблокирован (3 попытки исчерпаны)</b>' : ''); el('file').disabled = blk; el('checkBtn').disabled = blk || !state.file; }
  function codeMsg (c) { c = (c || '').replace(/\s+/g, ''); if (c.length < 10 || c.length > 17) return 'Код должен содержать 10–17 символов (сейчас ' + c.length + ').'; var okL = /[a-z]/.test(c), okU = /[A-Z]/.test(c), okD = /\d/.test(c), okS = /[.,;:!?+\-*\/=()\[\]{}<>@#$%^&_]/.test(c); if (!(okL && okU && okD && okS)) return 'Код должен содержать строчные и заглавные буквы, цифру и знак препинания/спецсимвол.'; return 'Формат кода корректен (полная проверка банка шифров — на локальном стенде).'; }
  function clientValidate (code) { var cs = el('codeStatus'); var m = codeMsg(code); cs.textContent = m; cs.style.color = (m.indexOf('корректен') !== -1) ? 'var(--ok)' : 'var(--danger)'; }
  var realFetch = window.fetch;
  window.fetch = function (input, init) {
    var url = (typeof input === 'string') ? input : (input && input.url) || '';
    var body = (init && init.body) || '';
    var isJson = typeof body === 'string' && body.indexOf('{') !== -1;
    var mk = function (obj) { return Promise.resolve(new Response(JSON.stringify(obj), { status: 200, headers: { 'Content-Type': 'application/json' } })); };
    var code = (url.indexOf('code=') !== -1) ? decodeURIComponent(url.split('code=')[1].split('&')[0]) : (el('code') ? el('code').value.trim() : '');
    if (url.indexOf('/validate') !== -1) { var fioV = (el('fio') ? el('fio').value.trim() : ''); clientValidate(code); return mk({ ok: /корректен/.test(codeMsg(code)), message: codeMsg(code), student: null, grp: null, variant: null }); }
    if (url.indexOf('/attempts') !== -1) { return mk({ used: ATT(), blocked: ATT() >= 3, history: [] }); }
    if (url.indexOf('/upload') !== -1) { var n = ATT() + 1; try { localStorage.setItem('att_' + KEY(), String(n)); } catch (e) {} showAttempts(); return mk({ ok: false, error: 'Публичная статичная страница: приём файла выполнен локально. Проверка работы по критериям, оценка, блиц и запись в «Результаты.xlsx»/«Оценка_лабораторной_работы.xlsx» выполняются на локальном стенде http://127.0.0.1:8080 (там запущен Flask). Здесь: интерфейс, локальная проверка формата шифра и демонстрационный блиц.', bad_code: false, blocked: n >= 3, attempt: n, score: 0, grade: '—', blitz_open: false, report_pdf: '' }); }
    if (url.indexOf('/blitz/start') !== -1) { var s = DEMOS[0]; return mk({ session: 1, questions: s.slots }); }
    if (url.indexOf('/blitz/submit') !== -1) { var qs = collect(); var correct = 0; qs.forEach(function (qa) { var qq = null; DEMOS[0].slots.forEach(function (s) { if (s.id === qa.i) qq = s; }); if (qq && (qq.type === 'число' ? numOk(qa.text, qq.rng) : textOk(qa.text, qq.ans))) correct++; }); var score = correct * 5; try { localStorage.setItem('blitz_' + KEY(), JSON.stringify({ correct: correct, score: score })); } catch (e) {} return mk({ correct: correct, score: score, attempt: ATT(), detail: [] }); }
    if (url.indexOf('/files') !== -1) { return mk(FILES); }
    if (url.indexOf('/variants/') !== -1) { return mk({}); }
    return realFetch(input, init);
  };
  setFiles();
  showAttempts();
})();
"""

html = open(SERVED, encoding='utf-8').read()
if 'var STATIC' not in html:
    html = html.replace('</body>', '<script>\n' + OVERRIDE_JS + '\n</script>\n</body>', 1)

os.makedirs(FILES_DIR, exist_ok=True)
open(os.path.join(SITE_DIR, 'index.html'), 'w', encoding='utf-8').write(html)

for docx in [r'site\static\files\Критерии_оценивания.docx', r'site\static\files\Лабораторная_Численное_решение.docx']:
    shutil.copy(docx, os.path.join(FILES_DIR, os.path.basename(docx)))

os.makedirs(os.path.join(CLONE, '.sourcecraft'), exist_ok=True)
open(os.path.join(CLONE, '.sourcecraft', 'sites.yaml'), 'w', encoding='utf-8').write('site:\n  root: site\n  ref: main\n')
print('built static site:')
for root, dirs, files in os.walk(SITE_DIR):
    for f in files:
        print(' ', os.path.relpath(os.path.join(root, f), CLONE))
