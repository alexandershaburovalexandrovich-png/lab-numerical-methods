# -*- coding: utf-8 -*-
"""gates.py — сводный гейт «OpenCode-стека»: spec_gate (OpenSpec), xlsx_gate (XLSX),
selfcheck (Superpowers: план-проверка), e2e_live (Webapp Testing, живой сервер, SKIP без сервера).
Запуск: python site/gates.py   — один итоговый статус и максимум кодов возврата."""
import subprocess, sys, os

ROOT = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
SITE = os.path.join(ROOT, 'site')
runs = [
    ('spec_gate (OpenSpec: спецификация↔код↔docx)', [sys.executable, os.path.join(SITE, 'spec_gate.py')]),
    ('xlsx_gate (XLSX: «оценка в нужной ячейке»)    ', [sys.executable, os.path.join(SITE, 'xlsx_gate.py')]),
    ('selfcheck (Superpowers: API-пайплайн 0-6)      ', [sys.executable, os.path.join(SITE, 'selfcheck.py')]),
    ('e2e_live (Webapp Testing: живой http, SKIP офлайн)', [sys.executable, os.path.join(SITE, 'e2e_live.py')]),
]
print('=== site/gates.py ===')
worst = 0
for label, cmd in runs:
    print('RUN ' + label.strip())
    try:
        p = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=300)
    except Exception as e:
        print('   EXC', e); p = None
    if p is None:
        worst = max(worst, 1); print('   status=1 (запуск не удался)'); continue
    lines = [l for l in (p.stdout + p.stderr).splitlines() if l.strip()]
    tail = lines[-3:] if lines else ['(нет вывода)']
    print('   exit=%s | %s' % (p.returncode, ' | '.join(str(t) for t in tail)))
    if p.returncode != 0: worst = max(worst, 1)
print('\nGATES:', 'ALL GREEN' if worst == 0 else 'HAVE FAILURES (код ' + str(worst) + ')')
raise SystemExit(worst)
