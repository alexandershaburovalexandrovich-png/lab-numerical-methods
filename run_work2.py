# -*- coding: utf-8 -*-
import subprocess, os

p = r'C:\Users\Александр Шабуров\AppData\Local\Temp\opencode\work2_code.py'
c = open(p, encoding='utf-8').read()
if not c.startswith('"""'):
    open(p, 'w', encoding='utf-8').write('"""\n' + c)

r = subprocess.run(['python', p], capture_output=True, text=True,
                   cwd=r'C:\Users\Александр Шабуров\AppData\Local\Temp\opencode')
out_path = r'C:\Users\Александр Шабуров\AppData\Local\Temp\opencode\work2_run.txt'
open(out_path, 'w', encoding='utf-8').write('returncode=' + str(r.returncode) + '\n' + r.stdout + r.stderr)
print('returncode:', r.returncode)
print('graph.png exists:', os.path.exists(os.path.join(r'C:\Users\Александр Шабуров\AppData\Local\Temp\opencode', 'graph.png')))
print('stdout lines:', len(r.stdout.splitlines()))
