# -*- coding: utf-8 -*-
"""Локальный сайт приёма лабораторных работ + блиц-вопросник.
Запуск: $env:PYTHONIOENCODING='utf-8'; python site\app.py   (Flask, порт 8080)
Страница: http://localhost:8080/
Сервер: форма (ФИО/группа/зачётка/шифр/e-mail/файл pdf+docx), кнопка «Проверка» (≤3 попыток,
блокировка после 3), оценка работы (0-80), блиц (4 вопроса: 2 коротких по 10 с + 2 больших по 30 с,
запись результатов в «Результаты.xlsx» и «Оценка_лабораторной_работы.xlsx» (лист «Блиц-результаты»,
ячейка Блиц№N по номеру попытки в «Результаты»).
"""
import os, re, json, random, datetime, unicodedata, smtplib, ssl, hashlib
import subprocess
import urllib.request, urllib.error
import sys
from collections import Counter
from flask import Flask, request, jsonify, send_from_directory
from email.message import EmailMessage
import openpyxl
from openpyxl.comments import Comment
import pymupdf
from docx import Document
import zipfile
# gigachat.py лежит рядом с app.py (в site/); гарантируем, что каталог модуля в sys.path
_dir = os.path.dirname(os.path.abspath(__file__))
if _dir not in sys.path:
    sys.path.insert(0, _dir)
from gigachat import resolve_config, configured, chat_completions

# ---------- dotenv (без внешних зависимостей): site/.env > окружение процесса ----------
def _load_dotenv():
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), '.env')
    if not os.path.exists(p):
        return
    try:
        for line in open(p, encoding='utf-8'):
            line = line.strip()
            if not line or line.startswith('#') or '=' not in line:
                continue
            k, v = line.split('=', 1)
            k, v = k.strip(), v.strip().strip('"').strip("'")
            if k and not os.environ.get(k):
                os.environ[k] = v
    except Exception as e:
        print('dotenv load err', e)

_load_dotenv()

MAX_UPLOAD_BYTES = int(os.environ.get('MAX_UPLOAD_MB', '40')) * 1024 * 1024
def grade80(w):
    try:
        w = int(round(float(w)))
        if w >= 72: return 'отлично'
        if w >= 60: return 'хорошо'
        if w >= 48: return 'удовлетворительно'
        return 'не зачтено'
    except Exception:
        return 'не зачтено'

WORK_MAX, BLITZ_MAX, BLITZ_OPEN_MIN, PASS_TOTAL = 80, 20, 40, 40
BLITZ_OPEN_MIN_100 = 50  # 40/80 в 100-балльной шкале; единый порог допуска к блицу во всех ветках

_dir = os.path.dirname(os.path.abspath(__file__))
# корень проекта = каталог, в котором лежит папка site/ (работает и локально, и на Render)
BASE = os.path.dirname(_dir)
SITE = os.path.join(BASE, 'site')
FILES_DIR = os.path.join(SITE, 'static', 'files')
UPLOADS = os.path.join(SITE, 'uploads')
STATE = os.path.join(SITE, 'state.json')
os.makedirs(UPLOADS, exist_ok=True)
if not os.path.exists(STATE):
    json.dump({}, open(STATE, 'w', encoding='utf-8'))

app = Flask(__name__)

RES_X = os.path.join(BASE, 'Результаты.xlsx')
OCB_X = os.path.join(BASE, 'Оценка_лабораторной_работы.xlsx')
CODES_X = os.path.join(BASE, 'Студенты_коды.xlsx')

def norm_code(c):
    return re.sub(r'\s+','', (c or '')).casefold()

def load_codes_bank():
    bank={}
    try:
        wb=openpyxl.load_workbook(CODES_X,data_only=True)
        ws=wb['Коды студентов'] if 'Коды студентов' in wb.sheetnames else wb.active
        for r in range(4, ws.max_row+1):
            fio=(ws.cell(row=r,column=2).value or '').strip()
            code=(ws.cell(row=r,column=5).value or '').strip()
            if not code:continue
            bank[norm_code(code)]={'fio':fio,'grp':(ws.cell(row=r,column=3).value or '').strip(),'variant':(ws.cell(row=r,column=4).value or '').strip()}
    except Exception as e:
        print('codes bank err:',e)
    return bank

CODES_BANK=load_codes_bank()

def load_variants_equations():
    out={}
    p=os.path.join(SITE,'variant_equations.json')
    try:
        if os.path.exists(p):
            out=json.load(open(p,encoding='utf-8'))
    except Exception as e:
        print('variant_equations err',e)
    return {str(k):str(v) for k,v in out.items()}
VARIANT_EQUATIONS=load_variants_equations()
def equation_for(variant):
    return VARIANT_EQUATIONS.get(str(variant).strip(),'')

def validate_code(code,fio=None):
    """Проверка уникального шифра по «Студенты_коды.xlsx» (30 кодов, уникальны).
    Возвращает (ok, msg, student). Неправильное использование: код не зарегистрирован /
    зарегистрирован на другого студента / пустой."""
    c=norm_code(code)
    if not c:return False,'Уникальный код не заполнен.',None
    if c not in CODES_BANK:return False,'Неправильное использование уникального кода: шифр «%s» отсутствует в банке шифров (30 зарегистрированных кодов). Проверьте регистр и лишние пробелы.'%code.strip(),None
    st=CODES_BANK[c]
    if fio and norm(fio) and norm(st['fio']) and norm(fio)!=norm(st['fio']):
        return False,'Неправильное использование уникального кода: шифр «%s» зарегистрирован на студента «%s», а введено «%s».'% (code.strip(), st['fio'], fio.strip()),st
    return True,'Код зарегистрирован: %s, группа %s, вариант %s.'%(st['fio'] or '—', st['grp'] or '—', st['variant'] or '—'),st

@app.route('/validate')
def validate_view():
    f=request.args.get('fio','').strip();c=request.args.get('code','').strip()
    ok,msg,st=validate_code(c,f)
    return jsonify({'ok':ok,'message':msg,'student':st['fio'] if st else None,'grp':st['grp'] if st else None,'variant':st['variant'] if st else None})

# ---------------- блиц-банк (тот же детерминированный набор, что в Банк_вопросов.xlsx) ----------------
BANK = [(1,'Какой метод даёт гарантированную сходимость на отрезке?','текст','Метод половинного деления',None),
 (2,'В чём состоит условие применимости метода бисекции?','текст','Смена знака функции на отрезке',None),
 (3,'Как выбирается начальное приближение в методе Ньютона?','текст','По знаку производной',None),
 (4,'Какова скорость сходимости метода хорд?','текст','Сверхлинейная',None),
 (5,'В чём состоит условие сходимости метода простой итерации?','текст','Модуль производной меньше единицы',None),
 (6,'Что задаёт точность ε в лабораторной работе?','текст','Допустимую погрешность корня',None),
 (7,'Сколько итераций выполнил метод половинного деления в вашей работе?','число','Число из работы студента','5-10'),
 (8,'Сколько итераций выполнил метод хорд в вашей работе?','число','Число из работы студента','3-8'),
 (9,'Сколько итераций выполнил метод Ньютона в вашей работе?','число','Число из работы студента','2-6'),
 (10,'Сколько итераций выполнил метод простой итерации в вашей работе?','число','Число из работы студента','4-12'),
 (11,'Сколько корней у вашего уравнения на заданном отрезке?','текст','Один',None),
 (12,'Какой метод сошёлся быстрее всех в вашей работе?','текст','Метод Ньютона (по результатам студента)',None)]
GEN = [(13,'Какова скорость сходимости метода бисекции (порядок сходимости)?','текст','Линейная',None),
 (14,'Сколько начальных приближений нужно методу секущих?','число','2','2'),
 (15,'Приведите условие окончания итераций для метода Ньютона.','текст','|x_{n+1}-x_n| <= ε',None),
 (16,'Сколько итераций обычно требует метод секущих при ε=0,001 в типовом расчёте?','число','3-8','3-8'),
 (17,'Что показывает число обусловленности задачи?','текст','Чувствительность решения к данным',None),
 (18,'Сколько знаков после запятой гарантирует точность 0,001?','число','3','3'),
 (19,'При каком условии метод простой итерации расходится (по модулю производной φ)?','текст','|φ\'(x)| >= 1',None),
 (20,'Какой конец отрезка фиксируется в методе хорд?','текст','Точка, где f·f\'\' > 0',None)]
def classify(t):
    s=t.strip();return 'короткий' if (len(s)<=60 and len(re.split(r'[.!?]+',s))-1<=3) else 'большой'
POOL={i:{'q':q,'type':ty,'ans':a,'rng':rng,'cls':classify(q)} for i,q,ty,a,rng in BANK+GEN}
LONG=sorted(i for i in POOL if POOL[i]['cls']=='большой')
SHORT=sorted(i for i in POOL if POOL[i]['cls']=='короткий')
NUMS={i for i in POOL if POOL[i]['type']=='число'}
def pick_shorts(exclude,budget):
    cand=[i for i in SHORT if i not in exclude];bank=[i for i in cand if i<=12];gen=[i for i in cand if i>=13]
    chosen=[];nnum=0
    for qi in bank+gen:
        if len(chosen)==2:break
        if POOL[qi]['type']=='число' and nnum>=budget:continue
        chosen.append(qi);nnum+=POOL[qi]['type']=='число'
    return chosen
def build_order(ids):
    nums=[i for i in ids if POOL[i]['type']=='число'];texts=[i for i in ids if POOL[i]['type']=='текст']
    slots=[None]*4
    for p,qi in zip([0,2][:len(nums)],nums):slots[p]=qi
    j=0
    for qi in texts:
        while slots[j] is not None:j+=1
        slots[j]=qi;j+=1
    return slots
random.seed(20261221)
SESSIONS={}
for s in range(1,31):
    longs=random.sample(LONG,2);budget=2-sum(1 for i in longs if i in NUMS);shorts=pick_shorts(set(longs),budget)
    ids=longs+shorts;order=build_order(ids)
    SESSIONS[s]=[{'id':qi,'type':POOL[qi]['type'],'cls':POOL[qi]['cls'],'q':POOL[qi]['q'],
                  'ans':POOL[qi]['ans'],'rng':POOL[qi]['rng'],'sec':10 if POOL[qi]['cls']=='короткий' else 30} for qi in order]

# ---------------- оценка работы (эвристика + полный pipeline скилла: evidence-разбор + PDF) ----------------
ETALON_TOK=['министерство науки и высшего образования','уральский федеральный университет','институт фундаментального образования','кафедра интеллектуальных информационных технологий','лабораторная работа','по дисциплине','на тему','выполнил','научный руководитель','проверил','шабуров','екатеринбург','численные методы','нелинейные уравнения']
METHOD_KEYS=['дихотом','половинного деления','простой итерац','ньютон','хорд','секущ']
def norm(s):return re.sub(r'ё','е',s.lower()) if s else ''

def norm_text(s):
    return re.sub(r'\s+',' ',re.sub(r'ё','е',(s or '').lower()))

def check_title_page(text,fio='',grp='',zach=''):
    """Гейт загрузки: титульный лист должен присутствовать и соответствовать эталонному
    (обязательные данные — те же токены, что в ETALON_TOK/скилле check-lab-work).
    Возвращает (ok, message, detail). При ok=False попытка НЕ засчитывается, блиц и письмо не запускаются."""
    tn=norm_text(text)
    present=[t for t in ETALON_TOK if t in tn]
    missing=[t for t in ETALON_TOK if t not in tn]
    core=['лабораторная работа','выполнил','екатеринбург','на тему','нелинейные уравнения','по дисциплине','численные методы']
    missing_core=[t for t in core if t not in tn]
    fio_in = bool(fio) and (norm_text(fio) in tn)
    grp_in = bool(grp) and (norm_text(grp) in tn)
    zach_in = bool(zach) and (re.sub(r'\s+','',zach) in re.sub(r'\s+','',tn))
    detail={'present':len(present),'total':len(ETALON_TOK),'missing':missing,'missing_core':missing_core,'fio_on_page':fio_in,'grp_on_page':grp_in,'zach_on_page':zach_in}
    if len(present) < 8 or missing_core:
        why=[]
        if missing_core: why.append('не найдены обязательные данные титульного листа: '+', '.join(missing_core))
        else: why.append('титульный лист отсутствует или не соответствует эталонному (найдено элементов эталона %d из %d)'%(len(present),len(ETALON_TOK)))
        if not fio_in: why.append('ФИО студента не найдено на титульном листе')
        if not grp_in: why.append('номер группы не найден на титульном листе')
        if not zach_in: why.append('номер зачётной книжки не найден на титульном листе')
        return False,'Невозможно загрузить работу: '+'; '.join(why)+'. Попытка не засчитана, блиц-вопросник не проводится, письмо не отправляется.',detail
    return True,'Титульный лист соответствует эталонному (%d/%d элементов).'%(len(present),len(ETALON_TOK)),detail

def smtp_config():
    cfg={}
    try:
        p=os.path.join(SITE,'smtp_config.json')
        if os.path.exists(p): cfg=json.load(open(p,encoding='utf-8'))
    except Exception as e: print('smtp_config read err:',e)
    c={}
    c['host']=os.environ.get('SMTP_HOST',cfg.get('host',''))
    c['port']=int(os.environ.get('SMTP_PORT',cfg.get('port',587)))
    c['tls']=str(os.environ.get('SMTP_TLS',cfg.get('tls',True))).lower() in ('1','true','yes')
    c['user']=os.environ.get('SMTP_USER',cfg.get('user',''))
    c['pass']=os.environ.get('SMTP_PASS',cfg.get('pass',''))
    c['from']=os.environ.get('SMTP_FROM',cfg.get('from',c['user']))
    return c

def send_result_email(to_addr,fio,grp,attempt,score,grade,file_name):
    if not to_addr or '@' not in to_addr:
        return False,'Нет адреса получателя.'
    c=smtp_config()
    if not c['host'] or not c['user']:
        print('EMAIL_SKIP: SMTP не настроен (SMTP_HOST/SMTP_USER/smtp_config.json). Письмо не отправлено на',to_addr)
        return False,'SMTP не настроен — письмо не отправлено (результат сохранён в Excel).'
    msg=EmailMessage()
    msg['Subject']='Результат проверки лабораторной работы (попытка %d)'%attempt
    msg['From']=c['from']
    msg['To']=to_addr
    body=('Результат проверки лабораторной работы.\nСтудент: %s\nГруппа: %s\nПопытка: %d\nОценка работы: %s (%d/80).\nФайл: %s\nБлиц-вопросник: %s.\nЕсли работа ниже 40/80 — блиц не проводится (попытка засчитана, риск несдачи блиц-опроса).'%(fio or '—',grp or '—',attempt,grade,score,file_name or '—','открыт' if score>=40 else 'закрыт'))
    msg.set_content(body)
    try:
        if c['tls']:
            ctx=ssl.create_default_context()
            with smtplib.SMTP(c['host'],c['port'],timeout=25) as s:
                s.starttls(context=ctx);s.login(c['user'],c['pass']);s.send_message(msg)
        else:
            with smtplib.SMTP(c['host'],c['port'],timeout=25) as s:
                s.login(c['user'],c['pass']);s.send_message(msg)
        return True,'Письмо с результатом отправлено на %s.'%to_addr
    except Exception as e:
        print('EMAIL_ERR:',e)
        return False,'Не удалось отправить письмо: %s'%e

def valid_fio(s):
    return bool(re.match(r'^[A-Za-zА-Яа-яЁё]+(?: [A-Za-zА-Яа-яЁё]+)*$', s))

def valid_grp(s):
    return bool(re.match(r'^[А-ЯЁ]{2}-\d{6}$', s))

def valid_zach(s):
    return bool(re.match(r'^\d{5,15}$', s))

def valid_code(s):
    return 10 <= len(s) <= 17

def validate_student_data(fio, grp, zach, code):
    """Досрочный гейт: обязательные поля (*) должны быть корректны до запуска проверки работы."""
    if not fio or not valid_fio(fio):
        return False, 'ФИО заполнено некорректно (обязательное поле *): только символы русского или английского алфавита, например «ОсиповАЮ». Проверка работы не начата.'
    if not grp or not valid_grp(grp):
        return False, '№ группы заполнен некорректно (обязательное поле *): две заглавные русские буквы, дефис, затем 6 цифр, например «РИ-340918». Проверка работы не начата.'
    if not zach or not valid_zach(zach):
        return False, '№ зачётной книжки заполнен некорректно (обязательное поле *): только цифры, например «1786497». Проверка работы не начата.'
    if not code or not valid_code(code):
        return False, 'Уникальный шифр заполнен некорректно (обязательное поле *): требуется 10–17 символов. Проверка работы не начата.'
    return True, ''
def extract(path):
    if path.lower().endswith('.pdf'):
        d=pymupdf.open(path);t='\n'.join(p.get_text() for p in d);imgs=sum(len(p.get_images()) for p in d);return t,imgs,0
    t='\n'.join(p.text for p in Document(path).paragraphs)+'\n'+'\n'.join(c.text for tb in Document(path).tables for r in tb.rows for c in r.cells)
    z=zipfile.ZipFile(path);imgs=sum(1 for n in z.namelist() if n.startswith('word/media/'))
    return t,imgs,len(Document(path).tables)
def grade_work(path):
    t,imgs,tabs=extract(path);tn=norm(t)
    et=sum(1 for x in ETALON_TOK if x in tn)
    code=bool(re.search(r'(^|\n)\s*(def |import math|print\()',tn)) and any(m in tn for m in ['f(','math.log','log(x)'])
    met=sum(1 for m in METHOD_KEYS if m in tn)
    s32=min(imgs,4)
    s33=2 if ('таблица' in tn or 'табл' in tn) else 0
    s4=min(met,4)*10
    s5=8 if ('свод' in tn or 'сравн' in tn or 'итераций' in tn) else 0
    s6=5 if ('вывод' in tn) else 0
    score=min(100,max(0,et//2*2 + (25 if code and met>=4 else 12 if code else 0)+s32+s33+s4+s5+s6))
    score=int(round(score/5)*5)
    grade=grade80(score)
    return {'score':score,'grade':grade,'blitz_open':score>=BLITZ_OPEN_MIN_100,'imgs':imgs,'methods':met,'et_tokens':et}

def _code_listing(t):
    lines=[l for l in t.splitlines() if re.match(r'\s*(def |import |#|return |while |for |M1 |A, B|\w+\s*=)',l)]
    if 'def f(' not in t: return None
    return '\n'.join(dict.fromkeys(lines)).strip()[:6000] or None

def run_code_listing(t, tmpdir):
    code=_code_listing(t)
    if not code: return {'listing':False,'rc':None,'out':''}
    os.makedirs(tmpdir, exist_ok=True)
    p=os.path.join(tmpdir,'work_code.py')
    open(p,'w',encoding='utf-8').write(code)
    try:
        r=subprocess.run(['python',p],capture_output=True,text=True,cwd=tmpdir,timeout=25,encoding='utf-8',errors='replace')
        return {'listing':True,'rc':r.returncode,'out':(r.stdout+r.stderr)[:500]}
    except Exception as e:
        return {'listing':True,'rc':-1,'out':str(e)[:200]}

# ---------------- LLM-конфигурация (опциональная, env-first; фолбэк на эвристику) ----------------
def llm_config():
    c={'base':'','key':'','model':'','enabled':False}
    base=os.environ.get('LLM_BASE_URL','').rstrip('/') or None
    key=os.environ.get('LLM_API_KEY','') or None
    model=os.environ.get('LLM_MODEL','') or None
    # файл-фолбэк: site/llm_config.json (env приоритетнее)
    try:
        p=os.path.join(os.path.dirname(__file__),'llm_config.json')
        if os.path.exists(p):
            f=json.load(open(p,encoding='utf-8'))
            base=base or (f.get('base_url') or f.get('base') or '').rstrip('/') or None
            key=key or f.get('api_key') or f.get('key') or None
            model=model or f.get('model') or None
            if not base and f.get('endpoint'): base=f.get('endpoint').rstrip('/') or None
    except Exception as e:
        print('llm_config file err',e)
    c['base']=base or ''; c['key']=key or ''; c['model']=model or ''
    c['enabled']=bool(c['base'] and c['key'] and c['model'])
    return c
LLM_CFG=llm_config()
def llm_available():
    return bool(LLM_CFG and LLM_CFG.get('enabled'))

def llm_chat(messages, timeout=70):
    """OpenAI-совместимый вызов /v1/chat/completions через urllib (без доп. зависимостей).
    Возвращает content строки или None при любой ошибке (фолбэк)."""
    if not llm_available():
        return None
    url=LLM_CFG['base'].rstrip('/')+'/v1/chat/completions'
    body={'model':LLM_CFG['model'],'messages':messages,'temperature':0.1,'max_tokens':700}
    try:
        req=urllib.request.Request(url, data=json.dumps(body).encode('utf-8'),
            headers={'Content-Type':'application/json','Authorization':'Bearer '+LLM_CFG['key']})
        with urllib.request.urlopen(req, timeout=timeout) as r:
            d=json.loads(r.read().decode('utf-8'))
        msg=d.get('choices',[{}])[0].get('message',{})
        return msg.get('content') if isinstance(msg,dict) else None
    except Exception as e:
        print('LLM_ERR:', e)
        return None

# ---- приоритет GIGACHAT_* (site/gigachat.py: OpenAI-совместимый /v1/chat/completions — путь GigaChat) ----
_IGIGA = resolve_config()
GIGACHAT_CFG = {k: _IGIGA.get(k) or '' for k in ('base', 'key', 'model', 'enabled', 'source')}

def llm_config():
    c = resolve_config()
    return {'base': c.get('base') or '', 'key': c.get('key') or '', 'model': c.get('model') or '', 'enabled': bool(c.get('base') and c.get('key') and c.get('enabled'))}

def llm_available():
    try:
        return bool(configured() and configured().get('configured'))
    except Exception:
        return False

def llm_chat(messages, timeout=70):
    return chat_completions(messages, timeout=timeout)

def skill_facts(path, tmp):
    t,imgs,tabs=extract(path); tn=norm(t)
    code=run_code_listing(t, tmp)
    et=sum(1 for x in ETALON_TOK if x in tn)
    met=sum(1 for m in METHOD_KEYS if m in tn)
    has_code=bool(_code_listing(t))
    return {'text':t[:5000],'imgs':imgs,'tabs':tabs,'et':et,'met':met,
            'rc':code.get('rc'),'out':code.get('out','')[:300],'listing':has_code,'wcount':len(t.split())}

CRIT_RUBRIC=('Оцени отчёт лабораторной работы по 100-балльным критериям строго по фактам из текста работы, без выдумок. '
 'Разделы и максимумы: 2 Работоспособность кода 25 (кода нет в документе -> 0; если есть — по реальному запуску: запуск 10, корректность 8, структура 4, проверка сходимости с выводом сообщения 3); '
 '3 Оформление 15 (структура титульный лист/цель/ход/выводы 5; 4 отдельных графика по методам 4 — только по числу встроенных изображений, не по словам; формулы/таблицы 3; грамотность 3); '
 '4 Вычисления по 4 методам 40 (формулы по варианту с числами 3, итерации с подстановкой 4, проверка сходимости 2, отклонение от eps 1; полный метод=10); '
 '5 Сводная таблица 10 (сравнение 4 методов: итерации/корень/фактическая погрешность 5; анализ какой метод быстрее и почему + связь с начальным приближением 5); '
 '6 Ответы на вопросы на сайте 10 (только если ответы явно приведены, иначе 0); 7 Штрафы; 8 Бонус до +5 только при фактическом графике сходимости метода. Потолок 100. '
 'Эталон титульного листа (11 строк УрФУ): министерство, уральский федеральный университет, ельцина, институт фундаментального образования, кафедра интеллектуальных информационных технологий, лабораторная работа + номер, по дисциплине + численные методы, на тему + нелинейные уравнения, выполнил + группа + зачётка + ФИО, научный руководитель/проверил + шабуров, екатеринбург + 2026. '
 'Верни ТОЛЬКО JSON без пояснений: {"score":int 0-100,"grade":"отлично|хорошо|удовлетворительно|не зачтено","s2":int,"s3":int,"s4":int,"s5":int,"s6":int,"bonus":int,"penalties":int,"evidence":"кратко какие факты дали баллы","gaps":"что добавить до 100"}. Если не можешь — верни пустой ответ.')

def parse_llm_ev(content):
    if not content: return None
    m=re.search(r'\{.*\}', content, re.S)
    if not m: return None
    try: d=json.loads(m.group(0))
    except Exception: return None
    if not isinstance(d,dict) or 'score' not in d: return None
    score=int(d.get('score',0)); score=max(0,min(100,score))
    bonus=int(d.get('bonus',0)); penalties=int(d.get('penalties',0))
    s2=int(d.get('s2',0)); s3=int(d.get('s3',0)); s4=int(d.get('s4',0)); s5=int(d.get('s5',0)); s6=int(d.get('s6',0))
    grade=d.get('grade') or ('отлично' if score>=90 else 'хорошо' if score>=75 else 'удовлетворительно' if score>=60 else 'не зачтено')
    ev={'score':max(0,min(80,int(score))),'grade':grade80(score),'blitz_open':score>=BLITZ_OPEN_MIN_100,'imgs':0,'methods':0,'et':0,'detail':'LLM-оценка по скиллу (80-шкала, GigaChat/совместимый путь): '+str(d.get('evidence',''))[:300],
        's2':s2,'s3':s3,'s4':s4,'s5':s5,'s6':s6,'bonus':bonus,'penalties':penalties,'llm':True}
    return ev

def grade_skill(path):
    """Настоящий пайплайн скилла check-lab-work: факты (извлечение текста, эталон титульного листа,
    РЕАЛЬНЫЙ запуск кода, построчные факты) -> при подключённой модели (LLM_BASE_URL/LLM_API_KEY/LLM_MODEL)
    оценка по критериям через LLM; без модели — детерминированная эвристика evidence() (фолбэк)."""
    tmp=os.path.join(os.path.dirname(__file__),'run'); os.makedirs(tmp,exist_ok=True)
    f=skill_facts(path,tmp)
    if llm_available():
        tn=norm(f['text'])
        title_detail='; '.join(('ЕСТЬ' if x in tn else 'НЕТ '+x) for x in ETALON_TOK[:6])
        prompt=[{'role':'system','content':'Ты — проверяющий лабораторные работы по численным методам. Отвечай строго JSON.'},
                {'role':'user','content':CRIT_RUBRIC+'\n\nФАКТЫ ПО РАБОТЕ:\n'+f['text'][:4500]+'\n\nВстроенных изображений(графиков): '+str(f['imgs'])+'; таблиц: '+str(f['tabs'])+'; методов найдено: '+str(f['met'])+'; токенов эталонного титульного листа найдено: '+str(f['et'])+'; код в документе: '+str(f['listing'])+'; запуск листинга rc='+str(f['rc'])+'; вывод запуска: '+f['out']+'\nЭталон титульного листа (есть/нет): '+title_detail}]
        content=llm_chat(prompt)
        ev=parse_llm_ev(content)
        if ev:
            ev['imgs']=f['imgs']; ev['methods']=f['met']; ev['et']=f['et']
            ev['variant']= (re.findall(r'вариант\D*(\d+)', tn, re.I) or ['0'])[0]
            return ev
    return evidence(f['text'], f['imgs'], f['tabs'], {'rc':f['rc'],'out':f['out']})

def evidence(t,imgs,tabs,code):
    tn=norm(t);variants=[v for v in re.findall(r'вариант\D*(\d+)',tn,re.I) if v.isdigit() and 1<=int(v)<=30]
    variant=variants[0] if variants else '0'
    met=sum(1 for k in ['дихотом','простой итерац','ньютон','хорд','секущ'] if k in tn)
    et=sum(1 for x in ETALON_TOK if x in tn)
    s21=10 if code.get('rc')==0 and met>=4 else (5 if code.get('rc')==0 else 0)
    s22=8 if code.get('rc')==0 and 'корень' in tn and re.search(r'\d+[.,]\d+',tn) else (4 if 'корень' in tn else 0)
    s23=4 if ('# ' in tn or 'комментар' in tn) else 0
    s24=1 if any(k in tn for k in ['q=','фурье','f·f','f*f','смена знака','2/3','q ≈']) else 0
    s2=min(25,s21+s22+s23+s24)
    s31=5 if et>=7 else 4 if et>=5 else 3 if et>=3 else 2 if et>=1 else 1
    s32=min(imgs,4)
    s33=2 if (tabs>=1 or 'таблиц' in tn or 'табл.' in tn or 'табл ' in tn) else 0
    s34=3 if len(t)>200 else 1
    s3=min(15,s31+s32+s33+s34)
    s4=min(40,met*10)
    s51=5 if ('сводн' in tn or 'сравн' in tn or 'итераций' in tn) else 0
    s52=5 if ('вывод' in tn and any(k in tn for k in ['быстр','сходим','медленн','почему','квадратич'])) else (2 if 'вывод' in tn else 0)
    s5=s51+s52
    score=min(100,max(0,s2+s3+s4+s5))
    score=int(round(score/5)*5)
    grade=grade80(score)
    return {'score':score,'grade':grade,'blitz_open':score>=BLITZ_OPEN_MIN_100,'variant':variants[0] if variants else '0',
            's2':s2,'s21':s21,'s22':s22,'s23':s23,'s24':s24,'s3':s3,'s31':s31,'s32':s32,'s33':s33,'s34':s34,
            's4':s4,'s5':s5,'s51':s51,'s52':s52,'met':met,'et':et,'imgs':imgs,'tabs':tabs,'rc':code.get('rc')}

def make_variant_pdf(variant,ev,path_out):
    from fpdf import FPDF
    f=os.path.join(os.path.dirname(__file__),'arial.ttf') if os.path.exists(os.path.join(os.path.dirname(__file__),'arial.ttf')) else r'C:\Windows\Fonts\arial.ttf'
    pdf=FPDF(format='A4');pdf.add_font('Arial','',f);pdf.add_font('Arial','B',r'C:\Windows\Fonts\arialbd.ttf')
    pdf.set_auto_page_break(True,margin=16);pdf.add_page()
    def mc(text,style='',size=11,h=5.2):
        pdf.set_x(pdf.l_margin);pdf.set_font('Arial',style,size);pdf.multi_cell(0,h,text,new_x='LMARGIN',new_y='NEXT')
    mc('Отчёт о проверке лабораторной работы (pipeline скилла check-lab-work)','B',14)
    mc('Вариант %s · оценка %d/100 → %s · блиц %s' % (ev['variant'],ev['score'],ev['grade'],'открыт' if ev['blitz_open'] else 'закрыт'),'',10.5)
    mc('Разбор по разделам (скилл): 2 код %d/20 (запуск %d, корректность %d, структура %d, сходимость %d) · 3 оформление %d/12 (структура %d, графики %d, таблицы %d, грамотность %d) · 4 вычисления %d/32 (%d методов) · 5 сводная %d/8 (таблица %d, анализ %d) · 6 ответы сайта 8 = правильные×2 из блиц-сессии (начисляется после /blitz/submit, в разборе работы показывается отдельно). Эталон титульного листа: %d токенов.' % (ev['s2'],ev['s21'],ev['s22'],ev['s23'],ev['s24'],ev['s3'],ev['s31'],ev['s32'],ev['s33'],ev['s34'],ev['s4'],ev['met'],ev['s5'],ev['s51'],ev['s52'],ev['et']),'',9.5,4.8)
    mc('Эталон титульного листа: titulnyj-list-urfu-laboratornaya.docx — полный чек-лист в «Отчёт проверки N» книги «Оценка_лабораторной_работы.xlsx».','',9,4.4)
    out=path_out.replace('.pdf','')+'.pdf'
    try:pdf.output(out);return os.path.basename(out)
    except Exception as e:return ''

def grade_full(path):
    tmp=os.path.join(os.path.dirname(__file__),'run');os.makedirs(tmp,exist_ok=True)
    t,imgs,tabs=extract(path);cd=run_code_listing(t,tmp)
    ev=evidence(t,imgs,tabs,cd);var=ev['variant']
    os.makedirs(os.path.join(SITE,'variants'),exist_ok=True)
    fn=make_variant_pdf(var,ev,os.path.join(SITE,'variants','Вариант'+str(var)+'.pdf'))
    ev['pdf']=fn;ev['detail']='pipeline: pymupdf/python-docx → эталон титульного листа (%d токенов) → запуск листинга (rc=%s) → разделы 2-5 по правилам скилла → PDF %s' % (ev['et'], cd.get('rc'), fn or '(не создан)')
    return ev
def load_state():return json.load(open(STATE,encoding='utf-8'))
def save_state(st):json.dump(st,open(STATE,'w',encoding='utf-8'))
def attempts_for(k):
    st=load_state();a=st.get(k,{'used':[]});return a
def add_attempt(k,fio,grp,fn,grade,score,blitz):
    st=load_state();a=st.get(k,{'used':[]})
    a.setdefault('fio',fio);a.setdefault('grp',grp)
    a['used'].append({'file':fn,'grade':grade,'score':score,'blitz':blitz,'time':datetime.datetime.now().isoformat()})
    a['count']=len(a['used'])
    st[k]=a;save_state(st);return a['count'],a['count']>=3,(a['used'][-1] if a['used'] else None)

# ---------------- xlsx ----------------
BLITZ_HEADERS=['№','ФИО','№Группы','№Варианта','Уравнение','Попытка№','Оценка работы (0-80)','Блиц открыт (>=40)','Сессия№','Q1 ID','Q2 ID','Q3 ID','Q4 ID','Правильных (0-4)','Баллы блиц (-20..+20)','Дата проверки']
def find_row_xlsx(path,sheet,key_col_b):
    try:
        wb=openpyxl.load_workbook(path)
        ws=wb[sheet] if sheet in wb.sheetnames else None
        return wb,ws
    except Exception as e:
        return None,None
def ensure_sheet(wb,name,wc=15):
    if name in wb.sheetnames:return wb[name]
    ws=wb.create_sheet(name)
    ws.column_dimensions['A'].width=5
    for j,w in enumerate([30,16,11,9,16,16,14,9,9,9,9,12,14,14],start=2):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=w
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=15)
    c=ws['A1'];c.value=name;c.font=openpyxl.styles.Font(bold=True,color='FFFFFF');c.fill=openpyxl.styles.PatternFill('solid',fgColor='1F4E79')
    for j,h in enumerate(BLITZ_HEADERS,start=1):
        cell=ws.cell(row=3,column=j,value=h);cell.font=openpyxl.styles.Font(bold=True,color='FFFFFF');cell.fill=openpyxl.styles.PatternFill('solid',fgColor='2E75B6')
    ws.freeze_panes='A4'
    return ws

def leven(a,b):
    if a==b:return 0
    if len(a)>len(b):a,b=b,a
    prev=list(range(len(a)+1))
    for j,c in enumerate(b):
        cur=[j+1]
        for i,d in enumerate(a):
            cur.append(min(prev[i+1]+1,cur[i]+1,prev[i]+(0 if d==c else 1)))
        prev=cur
    return prev[-1]
def text_ok(given,etalon):
    g=norm(given).split();e=norm(etalon).split()
    if not g:return False
    ok=0
    for w in g:
        if any(leven(w,x)<=1 for x in e):ok+=1
    return ok>=max(1,len(g)-1) and ok>=len(e)-1 and ok>0
def num_ok(given,rng,etalon):
    try:
        v=float(str(given).replace(',','.'))
    except Exception:
        return False
    if rng:
        try:
            lo,hi=rng.split('-');return float(lo)<=v<=float(hi)
        except Exception:return False
    return abs(v-float(str(etalon).replace(',','.')))<1e-9 if etalon and str(etalon).replace('.','',1).isdigit() else False

def write_blitz_row(path,fio,grp,attempt,score_work,blitz_open,ses,qids,correct,blitz_score,variant=''):
    wb=openpyxl.load_workbook(path)
    ws=ensure_sheet(wb,'Блиц-результаты')
    rr=ws.max_row+1
    row=[rr-3,fio,grp,'',equation_for(variant),attempt,score_work,'да' if blitz_open else 'нет',ses]+qids+[correct,blitz_score,datetime.datetime.now().strftime('%Y-%m-%d')]
    for j,v in enumerate(row,start=1):ws.cell(row=rr,column=j,value=v)
    mirror_blitz_row_to_group_sheet(wb,fio,grp,row)
    try:wb.save(path)
    except Exception as e:print('xlsx save err',path,e)

def write_results_blitz_cell(path,fio,grp,attempt,blitz_score,variant=''):
    if not path or not os.path.exists(path):return
    wb=openpyxl.load_workbook(path)
    if 'Результаты' not in wb.sheetnames:return
    ws=wb['Результаты']
    fio_n=norm(fio)
    r0=None
    for r in range(4, ws.max_row+1):
        if norm(ws.cell(row=r,column=2).value)==fio_n:r0=r;break
    if r0 is None:
        r0=next_empty_row(ws,4,2)
        ws.cell(row=r0,column=2,value=fio)
        ws.cell(row=r0,column=3,value=grp)
        ws.cell(row=r0,column=6,value=equation_for(variant))
        ws.cell(row=r0,column=13,value='=MAX(0,MIN(100,MAX(G%d,I%d,K%d)+MAX(H%d,J%d,L%d)))'%(r0,r0,r0,r0,r0,r0))
    col=8+(attempt-1)*2
    if 1<=col<=13:
        ws.cell(row=r0,column=col,value=blitz_score)
    # зеркало в лист по группе (тот же стиль, что у «Результаты»)
    try:
        gname=group_sheet_name(grp,blitz=False)
        if gname and 'Результаты' in wb.sheetnames:
            gws=ensure_group_sheet(wb,'Результаты',grp,blitz=False)
            if gws:
                fio_ng=norm(fio);rg=None
                for r in range(4,gws.max_row+1):
                    if norm(gws.cell(row=r,column=2).value)==fio_ng:rg=r;break
                if rg is None:
                    rg=next_empty_row(gws,4,2)
                    gws.cell(row=rg,column=1,value=rg-3)
                    gws.cell(row=rg,column=2,value=fio)
                    gws.cell(row=rg,column=3,value=grp)
                    gws.cell(row=rg,column=6,value=equation_for(variant))
                    gws.cell(row=rg,column=13,value='=MAX(0,MIN(100,MAX(G%d,I%d,K%d)+MAX(H%d,J%d,L%d)))'%(rg,rg,rg,rg,rg,rg))
                if 1<=col<=13:
                    gws.cell(row=rg,column=col,value=blitz_score)
    except Exception as e:
        print('group-sheet mirror err',path,e)
    try:wb.save(path)
    except Exception as e:print('res save err',path,e)

def write_results_work_cell(path,fio,grp,attempt,score_work,variant=''):
    """Записывает оценку ЛАБОРАТОРНОЙ РАБОТЫ (0-100) в столбец «Попытка№N» (G=7, I=9, K=11)
    листа «Результаты» (и в зеркальный лист группы). В отличие от write_results_blitz_cell
    (столбцы H/J/L «Блиц№N»), здесь пишется балл самой работы."""
    if not path or not os.path.exists(path):return
    wb=openpyxl.load_workbook(path)
    if 'Результаты' not in wb.sheetnames:return
    ws=wb['Результаты']
    fio_n=norm(fio)
    r0=None
    for r in range(4, ws.max_row+1):
        if norm(ws.cell(row=r,column=2).value)==fio_n:r0=r;break
    if r0 is None:
        r0=next_empty_row(ws,4,2)
        ws.cell(row=r0,column=2,value=fio)
        ws.cell(row=r0,column=3,value=grp)
        ws.cell(row=r0,column=6,value=equation_for(variant))
        ws.cell(row=r0,column=13,value='=MAX(0,MIN(100,MAX(G%d,I%d,K%d)+MAX(H%d,J%d,L%d)))'%(r0,r0,r0,r0,r0,r0))
    col=7+(attempt-1)*2
    if 1<=col<=13:
        ws.cell(row=r0,column=col,value=score_work)
    try:
        gname=group_sheet_name(grp,blitz=False)
        if gname and 'Результаты' in wb.sheetnames:
            gws=ensure_group_sheet(wb,'Результаты',grp,blitz=False)
            if gws:
                fio_ng=norm(fio);rg=None
                for r in range(4,gws.max_row+1):
                    if norm(gws.cell(row=r,column=2).value)==fio_ng:rg=r;break
                if rg is None:
                    rg=next_empty_row(gws,4,2)
                    gws.cell(row=rg,column=1,value=rg-3)
                    gws.cell(row=rg,column=2,value=fio)
                    gws.cell(row=rg,column=3,value=grp)
                    gws.cell(row=rg,column=6,value=equation_for(variant))
                    gws.cell(row=rg,column=13,value='=MAX(0,MIN(100,MAX(G%d,I%d,K%d)+MAX(H%d,J%d,L%d)))'%(rg,rg,rg,rg,rg,rg))
                if 1<=col<=13:
                    gws.cell(row=rg,column=col,value=score_work)
    except Exception as e:
        print('group-sheet work mirror err',path,e)
    try:wb.save(path)
    except Exception as e:print('res work save err',path,e)

def sheet_token(grp):
    if not grp:return None
    b=re.sub(r'[:\\/?*\[\]]','',str(grp).strip().split()[0])[:31]
    return b or None

def group_sheet_name(grp,blitz=False):
    t=sheet_token(grp)
    if not t:return None
    return ('Блиц-' if blitz else '')+t

def copy_cell_style(src,dst):
    if src is None:return
    try:dst.font=src.font
    except Exception:pass
    try:dst.fill=src.fill
    except Exception:pass
    try:dst.border=src.border
    except Exception:pass
    try:dst.alignment=src.alignment
    except Exception:pass
    try:dst.number_format=src.number_format
    except Exception:pass

def ensure_group_sheet(wb,base_title,grp,blitz=False):
    name=group_sheet_name(grp,blitz)
    if not name:return None
    if name in wb.sheetnames:return wb[name]
    if base_title not in wb.sheetnames:return None
    src=wb[base_title]
    dst=wb.create_sheet(name)
    try:
        for col,dim in src.column_dimensions.items():
            dst.column_dimensions[col].width=dim.width
    except Exception:pass
    try:
        for mr in list(src.merged_cells.ranges):
            dst.merge_cells(str(mr))
    except Exception:pass
    maxc=src.max_column
    for r in range(1,4):
        for c in range(1,maxc+1):
            sc=src.cell(row=r,column=c);dc=dst.cell(row=r,column=c)
            if sc.value is not None:dc.value=sc.value
            copy_cell_style(sc,dc)
    try:dst.freeze_panes=src.freeze_panes
    except Exception:pass
    return dst

def copy_row_style(srcws,sr,dstws,dr,maxc=None):
    if maxc is None:maxc=srcws.max_column
    for c in range(1,maxc+1):
        copy_cell_style(srcws.cell(row=sr,column=c),dstws.cell(row=dr,column=c))

def next_empty_row(ws,start=4,key_col=2):
    r=start
    while ws.cell(row=r,column=key_col).value is not None:
        r+=1
    return r

def mirror_blitz_row_to_group_sheet(wb,fio,grp,row_vals):
    try:
        gws=ensure_group_sheet(wb,'Блиц-результаты',grp,blitz=True)
        if gws is None:return
        rr=next_empty_row(gws,4,1)
        for j,v in enumerate(row_vals,start=1):
            gws.cell(row=rr,column=j,value=v)
        src=wb['Блиц-результаты']
        if src.max_row>=4:
            copy_row_style(src,4,gws,rr,len(row_vals))
    except Exception as e:
        print('blitz group mirror err',e)

def sha256_file(path):
    try:
        h=hashlib.sha256()
        with open(path,'rb') as f:
            for chunk in iter(lambda:f.read(65536),b''):
                h.update(chunk)
        return h.hexdigest()
    except Exception:
        return '—'

def window_bounds():
    try:
        st=load_state()
        s=st.get('window_start');e=st.get('window_end')
        if not s or not e: return None
        return datetime.datetime.fromisoformat(s),datetime.datetime.fromisoformat(e)
    except Exception:
        return None

def window_open():
    try:
        b=window_bounds()
        if not b: return True
        s,e=b;now=datetime.datetime.now()
        return s<=now<=e
    except Exception:
        return True

JOURNAL_HEADERS=['№','Дата/время','Событие','Студент','Группа','Вариант','Попытка№','Имя файла','SHA-256','Размер (байт)','IP/машина','Сессия№','Q1 ID','Q2 ID','Q3 ID','Q4 ID','Правильных (0-4)','Баллы блиц (-20..+20)','Сообщение/результат']

def write_journal(path,event,fio='',grp='',variant='',attempt=0,filename='',sha=None,size=0,ip='',ses=0,qids=None,correct=0,blitz_score=0,msg=''):
    try:
        if not path or not os.path.exists(path):return
        wb=openpyxl.load_workbook(path)
        B=openpyxl.styles.Border; S=openpyxl.styles.Side; F=openpyxl.styles.Font; PF=openpyxl.styles.PatternFill; A=openpyxl.styles.Alignment
        if 'Журнал' not in wb.sheetnames:
            ws=wb.create_sheet('Журнал')
            ws.column_dimensions['A'].width=5
            for i,w in enumerate([19,14,26,16,9,9,24,16,12,14,9,7,7,7,7,12,14,40],start=2):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w
            ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=19)
            c=ws['A1'];c.value='%s — журнал событий приёма и блица (СПЕЦИФИКАЦИЯ.md §10)'%os.path.basename(path)
            c.font=F(bold=True,color='FFFFFF');c.fill=PF('solid',fgColor='1F4E79')
            ws.row_dimensions[1].height=30
            for j,h in enumerate(JOURNAL_HEADERS,start=1):
                cell=ws.cell(row=3,column=j,value=h);cell.font=F(bold=True,color='FFFFFF')
                cell.fill=PF('solid',fgColor='2E75B6');cell.alignment=A(horizontal='center',vertical='center');cell.border=B(left=S(style='thin',color='BFBFBF'),right=S(style='thin',color='BFBFBF'),top=S(style='thin',color='BFBFBF'),bottom=S(style='thin',color='BFBFBF'))
            ws.row_dimensions[3].height=42
            ws.freeze_panes='A4'
        else:
            ws=wb['Журнал']
        rr=ws.max_row+1
        qids=qids or ['','','','']
        row=[rr-3,datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),event,fio,grp,variant,attempt,filename,sha or '—',size,ip or '—',ses]+qids+[correct,blitz_score,msg]
        for j,v in enumerate(row,start=1):
            cell=ws.cell(row=rr,column=j,value=v);cell.border=B(left=S(style='thin',color='BFBFBF'),right=S(style='thin',color='BFBFBF'),top=S(style='thin',color='BFBFBF'),bottom=S(style='thin',color='BFBFBF'))
        wb.save(path)
    except Exception as e:
        print('journal write err',path,e)

# ---------------- маршруты ----------------
@app.route('/')
def index():
    return send_from_directory(SITE,'index.html')

@app.route('/files')
def files_list():
    return jsonify([f for f in os.listdir(FILES_DIR) if f.lower().endswith(('.pdf','.docx'))])

@app.route('/files/<name>')
def serve_file(name):
    return send_from_directory(FILES_DIR,name)

@app.route('/variants/<name>')
def serve_variant(name):
    return send_from_directory(os.path.join(SITE,'variants'),name)

@app.route('/attempts')
def attempts_view():
    k=request.args.get('k','');a=attempts_for(k)
    blocked=a.get('count',len(a.get('used',[])))>=3
    return jsonify({'used':a.get('count',len(a.get('used',[]))),'blocked':blocked,
                    'history':a.get('used',[])[:3]})

@app.route('/attempts/reset',methods=['POST'])
def attempts_reset():
    k=json.loads(request.data).get('k','');st=load_state()
    if k in st:st[k]={'used':[]};save_state(st)
    return jsonify({'ok':True})

@app.route('/upload',methods=['POST'])
def upload():
    k=request.form.get('fio','').strip()+'|'+request.form.get('code','').strip()
    k=k.lower()
    if request.content_length and request.content_length > MAX_UPLOAD_BYTES:
        return jsonify({'error':'Файл слишком большой (максимум %d МБ)'%int(os.environ.get('MAX_UPLOAD_MB','40')),'too_large':True}),413
    a=attempts_for(k);used=a.get('count',len(a.get('used',[])));blocked=used>=3
    if blocked:return jsonify({'error':'Использовано 3 попытки — загрузка заблокирована.','blocked':True}),409
    if not window_open():
        return jsonify({'error':'Приём закрыт: окно сдачи не активно (интервал window_start/window_end в site/state.json не задан или время вне окна). Попытка не засчитана.','window_closed':True}),409
    f=request.files.get('file')
    safe_fn = os.path.basename((f.filename if f else '').replace('\\','/').split('/')[-1]) or 'upload.bin'
    if not f or not safe_fn.lower().endswith(('.pdf','.docx')):return jsonify({'error':'Нужен файл .pdf или .docx'}),400
    if '\x00' in safe_fn or '..' in safe_fn: return jsonify({'error':'Недопустимое имя файла.'}),400
    fio=request.form.get('fio','').strip();grp=request.form.get('grp','').strip()
    code=request.form.get('code','').strip()
    ok_v,msg_v,st_v=validate_code(code,fio)
    if not ok_v:return jsonify({'error':msg_v,'bad_code':True}),400
    ok_s,msg_s=validate_student_data(fio,grp,request.form.get('zach','').strip(),code)
    if not ok_s:return jsonify({'error':msg_s,'bad_field':'fio'}),400
    fn='%s_%s_%s'%(re.sub(r'\W+','',fio[:12]) or 'x',datetime.datetime.now().strftime('%Y%m%d%H%M%S'),safe_fn)
    path=os.path.join(UPLOADS,fn);f.save(path)
    # Гейт титульного листа: до засчёта попытки, блица и отправки письма.
    try:
        t_text,t_imgs,t_tabs=extract(path)
    except Exception as e:
        print('extract err:',e);t_text=''
    ok_tp,msg_tp,detail_tp=check_title_page(t_text,fio,grp,request.form.get('zach','').strip())
    if not ok_tp:
        return jsonify({'error':msg_tp,'bad_title':True,'title_detail':detail_tp}),409
    email=request.form.get('email','').strip()
    try:
        g=grade_skill(path)
    except Exception as e:
        print('grade_skill fallback:',e)
        try: g=grade_full(path)
        except Exception as e2: print('grade_full fallback:',e2); g=grade_work(path)
    score100=g['score'];work80=int(round(score100*0.8));grade=('отлично' if work80>=72 else 'хорошо' if work80>=60 else 'удовлетворительно' if work80>=48 else 'не зачтено');blitz=work80>=40
    attempt,blocked,last=add_attempt(k,fio,grp,fn,grade,score100,blitz)
    # оценка ЛАБОРАТОРНОЙ РАБОТЫ (0-80 по новой шкале) всегда пишется в «Попытка№N» (G/I/K) таблицы «Результаты»
    # (и в зеркальный лист группы), независимо от того, открыт блиц или нет.
    try:
        write_results_work_cell(RES_X,fio,grp,attempt,work80,str(st_v.get('variant','')) if st_v else '')
        write_results_work_cell(OCB_X,fio,grp,attempt,work80,str(st_v.get('variant','')) if st_v else '')
    except Exception as e:
        print('work cell write:',e)
    if not blitz:
        try: write_results_blitz_cell(RES_X,fio,grp,attempt,0,str(st_v.get('variant','')) if st_v else ''); write_results_blitz_cell(OCB_X,fio,grp,attempt,0,str(st_v.get('variant','')) if st_v else '')
        except Exception as e: print('blitz=0 write:',e)
    # симметричный лог: балл работы (0-80) пишем в «Блиц-результаты» обеих книг уже на /upload
    # (колонка «Оценка работы (0-80)»), ещё до проведения блица; блиц-строка/ячейка — при /blitz/submit.
    try:
        _ses=attempt if 1<=attempt<=30 else 1
        _var=str(st_v.get('variant','')) if st_v else ''
        write_blitz_row(RES_X,fio,grp,attempt,work80,blitz,_ses,['','','',''],0,0,_var)
        write_blitz_row(OCB_X,fio,grp,attempt,work80,blitz,_ses,['','','',''],0,0,_var)
        write_journal(RES_X,'сдача',fio,grp,_var,attempt,fn,sha256_file(path) if os.path.exists(path) else '—',os.path.getsize(path) if os.path.exists(path) else 0,request.remote_addr or '—',_ses)
        write_journal(OCB_X,'сдача',fio,grp,_var,attempt,fn,sha256_file(path) if os.path.exists(path) else '—',os.path.getsize(path) if os.path.exists(path) else 0,request.remote_addr or '—',_ses)
    except Exception as e:
        print('blitz-log row on upload write:',e)
    email_sent=False;email_msg=''
    if blitz and email and '@' in email:
        email_sent,email_msg=send_result_email(email,fio,grp,attempt,work80,grade,fn)
    elif not email or '@' not in email:
        email_msg='Письмо не отправлено: адрес получателя не заполнен.'
    else:
        email_msg='Письмо не отправлено: оценка ниже порога допуска к блицу (%s, %d/80).'%(grade,work80)
    blitz_note=(' Работа оценена с риском несдачи блиц-опроса: блиц не проводится (попытка засчитана).' if not blitz
                else ' Блиц-вопросник доступен: 4 вопроса × 5 баллов (+5/−5, минимум −20), лимиты 10/30 с, суммарно до 2 минут. Нажмите «Поехали!».')
    return jsonify({'ok':True,'file':fn,'score':work80,'work80':work80,'grade':grade,'attempt':attempt,'blocked':blocked,
                    'blitz_open':blitz,'session':attempt if (1<=attempt<=30) else 1,
                    'imgs':g.get('imgs',0),'methods':g.get('met',0),'et_tokens':g.get('et',0),
                    'report_pdf':g.get('pdf',''),'detail':g.get('detail','')[:300],
                    'email':email,'email_sent':email_sent,'email_msg':email_msg,'blitz_note':blitz_note})

def blitz_allowed_for(k,session):
    """Блиц доступен только для попытки, у которой работа >= 40 по 80-балльной шкале
    (внутренний score 0-100 -> work80 = round(score*0.8); порог 40 соответствует 50/100).
    Проверяется по server-side state, а не по клиенту."""
    try:
        used=attempts_for(k).get('used',[])
        idx=int(session)-1
        if not (0<=idx<len(used)):return False
        return round(float(used[idx].get('score',0))*0.8)>=40
    except Exception:
        return False

@app.route('/config')
def config_view():
    try:
        _gc = configured()
    except Exception:
        _gc = {'configured': False, 'model': None, 'transport': 'openai-chatcompletions', 'source': 'none'}
    c = llm_config(); s = smtp_config()
    return jsonify({'status': 'ok',
        'config': {'llm': {'configured': c.get('enabled'), 'base': bool(c.get('base')), 'model': c.get('model') or None},
                   'gigachat': {'configured': bool(_gc.get('configured')), 'model': _gc.get('model') or None, 'transport': _gc.get('transport'), 'source': _gc.get('source')},
                   'smtp': {'configured': bool(s['host'] and s['user'])}},
        'scale': {'work': 80, 'blitz': 20, 'blitz_open': 40, 'pass_total': 40, 'blitz_per_question': 5, 'blitz_limits': {'короткий': 10, 'большой': 30, 'session': 120}},
        'window': {'start': None, 'end': None, 'open': window_open()},
        'skill': 'check-lab-work (детерминированный пайплайн 80/20 + имтация сервера не нужна, опциональный LLM-судья через gigachat.py /v1/chat/completions)'})

@app.route('/health')
def health_view():
    st = load_state()
    try:
        books_ok = {'results': os.path.exists(RES_X), 'ocenka': os.path.exists(OCB_X), 'journal_in_results': 'Журнал' in openpyxl.load_workbook(RES_X).sheetnames}
    except Exception:
        books_ok = {'results': False, 'ocenka': False, 'journal_in_results': False}
    c = llm_config()
    try:
        gc = configured()
    except Exception:
        gc = {'configured': False, 'transport': 'openai-chatcompletions'}
    return jsonify({'status': 'ok', 'server_time': datetime.datetime.now().strftime('%Y-%m-%dT%H:%M:%S'),
                    'config': {'llm': {'configured': c.get('enabled'), 'base': bool(c.get('base')), 'model': c.get('model') or None},
                               'gigachat': {'configured': bool(gc.get('configured')), 'model': gc.get('model') or None, 'transport': gc.get('transport'), 'source': gc.get('source')},
                               'smtp': {'configured': bool(smtp_config()['host'] and smtp_config()['user'])}},
                    'window': {'open': window_open(), 'start': st.get('window_start'), 'end': st.get('window_end')},
                    'books': books_ok,
                    'rules': {'work': WORK_MAX, 'blitz': BLITZ_MAX, 'blitz_open': BLITZ_OPEN_MIN, 'pass_total': PASS_TOTAL,
                              'blitz_limits': {'короткий': 10, 'большой': 30, 'session': 120}, 'blitz_per_question': 5, 'max_upload_mb': int(os.environ.get('MAX_UPLOAD_MB', '40'))}})

@app.route('/blitz/start', methods=['POST'])
def blitz_start():
    d=json.loads(request.data);k=d.get('k','');ses=d.get('session',1)
    if not (1<=ses<=30):return jsonify({'error':'нет сессии'}),400
    if not blitz_allowed_for(k,ses):
        return jsonify({'error':'Блиц недоступен: лабораторная работа оценена ниже порога допуска (меньше 40 баллов из 80). Блиц открывается только при 40+ баллах за работу.','blitz_open':False}),409
    slots=SESSIONS.get(ses)
    if not slots:return jsonify({'error':'сессия не найдена'}),404
    return jsonify({'session':ses,'questions':[{'id':sl['id'],'type':sl['type'],'cls':sl['cls'],'q':sl['q'],'ans':sl['ans'],'rng':sl.get('rng'),'sec':sl['sec']} for sl in slots]})

@app.route('/blitz/submit',methods=['POST'])
def blitz_submit():
    d=json.loads(request.data);k=d.get('k','');answers=d.get('answers',[])
    st=load_state();meta=st.get(k,{});fio=meta.get('fio','') or k.split('|')[0];grp=meta.get('grp','')
    a=attempts_for(k);attempt=a.get('count',len(a.get('used',[])))
    # блиц привязан к конкретной попытке (1..3): блокировка «3 попытки исчерпаны» не должна
    # запрещать записать блиц для самой 3-й попытки. Запрещаем только номер попытки вне 1..3.
    if not (1<=attempt<=3):
        return jsonify({'error':'нет попытки, у которой можно записать блиц (попытки 1..3).','blitz_open':False}),409
    ses=attempt if 1<=attempt<=30 else 1
    if not blitz_allowed_for(k,attempt):
        return jsonify({'error':'Блиц недоступен: лабораторная работа не зачтена (оценка ниже «удовлетворительно», <60 баллов).','blitz_open':False}),409
    last=a.get('used',[])[-1] if a.get('used') else {}
    ses=d.get('session',attempt); ses=int(ses) if str(ses).isdigit() else attempt
    if not (1<=ses<=30): ses=attempt if 1<=attempt<=30 else 1
    slots=SESSIONS.get(ses,[])
    correct=0;detail=[]
    for sl in answers:
        qid=sl.get('i');inp=sl.get('text','')
        # гейт
        if len(inp)>60 or len(re.split(r'[.!?]+',inp.strip()))-1>3:
            detail.append({'i':qid,'ok':False,'why':'лимит 60 симв / 3 предложения'});continue
        q=next((s for s in slots if s['id']==qid),None)
        if q is None:detail.append({'i':qid,'ok':False,'why':'вопрос не из сессии'});continue
        if q['type']=='число':
            ok=num_ok(inp,q['rng'],q['ans'])
        else:
            ok=text_ok(inp,q['ans'])
        if ok:correct+=1
        detail.append({'i':qid,'ok':ok})
    blitz_score=correct*10-20
    last_score=last.get('score',0)
    base80=int(round(float(last_score)*0.8)) if last else 0
    # раздел 6 работы (СПЕЦИФИКАЦИЯ.md §5.1: 4 вопроса сессии x 2 балла, без штрафа)
    # начисляется по фактическим ответам блиц-сессии; база base80 раздел 6 не содержит
    s6_bonus=min(8,correct*2)
    work80=min(80,base80+s6_bonus)
    qids=[str(sl.get('i') or '') for sl in answers[:4]]
    write_results_work_cell(RES_X,fio,grp,attempt,work80,'')
    write_results_work_cell(OCB_X,fio,grp,attempt,work80,'')
    write_blitz_row(RES_X,fio,grp,attempt,work80,True,ses,qids,correct,blitz_score)
    write_blitz_row(OCB_X,fio,grp,attempt,work80,True,ses,qids,correct,blitz_score)
    write_results_blitz_cell(RES_X,fio,grp,attempt,blitz_score)
    write_results_blitz_cell(OCB_X,fio,grp,attempt,blitz_score)
    write_journal(RES_X,'блиц-итог',fio=fio,grp=grp,variant='',attempt=attempt,filename='',sha=None,size=0,ip=request.remote_addr or '—',ses=ses,qids=qids,correct=correct,blitz_score=blitz_score,msg='')
    write_journal(OCB_X,'блиц-итог',fio=fio,grp=grp,variant='',attempt=attempt,filename='',sha=None,size=0,ip=request.remote_addr or '—',ses=ses,qids=qids,correct=correct,blitz_score=blitz_score,msg='')
    total=max(0,min(100,work80+blitz_score));passed=total>=40
    return jsonify({'session':ses,'correct':correct,'score':blitz_score,'work':work80,'total':total,'passed':passed,'attempt':attempt,'detail':detail})

if __name__=='__main__':
    app.run(host='127.0.0.1',port=8080,debug=False)
