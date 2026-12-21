# -*- coding: utf-8 -*-
"""Локальный сайт приёма лабораторных работ + блиц-вопросник.
Запуск: $env:PYTHONIOENCODING='utf-8'; python site\app.py   (Flask, порт 8080)
Страница: http://localhost:8080/
Сервер: форма (ФИО/группа/зачётка/шифр/e-mail/файл pdf+docx), кнопка «Проверка» (≤3 попыток,
блокировка после 3), предвычисление оценки, блиц (4 вопроса: 2 коротких + 2 больших),
запись результатов в «Результаты.xlsx» и «Оценка_лабораторной_работы.xlsx» (лист «Блиц-результаты»,
ячейка Блиц№N по номеру попытки в «Результаты»).
"""
import os, re, json, random, datetime, unicodedata
from collections import Counter
from flask import Flask, request, jsonify, send_from_directory
import openpyxl
from openpyxl.comments import Comment
import pymupdf
from docx import Document
import zipfile

BASE = r'C:\Users\Александр Шабуров\OneDrive\Desktop\projectminobr'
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
                  'ans':POOL[qi]['ans'],'rng':POOL[qi]['rng'],'sec':random.choice([7,8,9]) if POOL[qi]['cls']=='короткий' else random.choice([22,25,28])} for qi in order]

# ---------------- оценка работы (эвристика + полный pipeline скилла: evidence-разбор + PDF) ----------------
ETALON_TOK=['министерство науки и высшего образования','уральский федеральный университет','институт фундаментального образования','кафедра интеллектуальных информационных технологий','лабораторная работа','по дисциплине','на тему','выполнил','научный руководитель','проверил','шабуров','екатеринбург','численные методы','нелинейные уравнения']
METHOD_KEYS=['дихотом','половинного деления','простой итерац','ньютон','хорд','секущ']
def norm(s):return re.sub(r'ё','е',s.lower()) if s else ''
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
    grade='отлично' if score>=90 else 'хорошо' if score>=75 else 'удовлетворительно' if score>=60 else 'не зачтено'
    return {'score':score,'grade':grade,'blitz_open':score>=60,'imgs':imgs,'methods':met,'et_tokens':et}

def _code_listing(t):
    lines=[l for l in t.splitlines() if re.match(r'\s*(def |import |#|return |while |for |M1 |A, B|\w+\s*=)',l)]
    if 'def f(' not in t: return None
    return '\n'.join(dict.fromkeys(lines)).strip()[:6000] or None

def run_code_listing(t, tmpdir):
    code=_code_listing(t)
    if not code: return {'listing':False,'rc':None,'out':''}
    p=os.path.join(tmpdir,'work_code.py')
    open(p,'w',encoding='utf-8').write('"""\n'+code+'\n"""' if not code.startswith('"""') else code)
    try:
        r=subprocess.run(['python',p],capture_output=True,text=True,cwd=tmpdir,timeout=25)
        return {'listing':True,'rc':r.returncode,'out':(r.stdout+r.stderr)[:500]}
    except Exception as e:
        return {'listing':True,'rc':-1,'out':str(e)[:200]}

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
    grade='отлично' if score>=90 else 'хорошо' if score>=75 else 'удовлетворительно' if score>=60 else 'не зачтено'
    return {'score':score,'grade':grade,'blitz_open':score>=60,'variant':variants[0] if variants else '0',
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
    mc('Разбор по разделам (скилл): 2 код %d/25 (запуск %d, корректность %d, структура %d, сходимость %d) · 3 оформление %d/15 (структура %d, графики %d, таблицы %d, грамотность %d) · 4 вычисления %d/40 (%d методов) · 5 сводная %d/10 (таблица %d, анализ %d). Эталон титульного листа: %d токенов.' % (ev['s2'],ev['s21'],ev['s22'],ev['s23'],ev['s24'],ev['s3'],ev['s31'],ev['s32'],ev['s33'],ev['s34'],ev['s4'],ev['met'],ev['s5'],ev['s51'],ev['s52'],ev['et']),'',9.5,4.8)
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
BLITZ_HEADERS=['№','ФИО','№Группы','№Варианта','Попытка№','Оценка работы (0-100)','Блиц открыт (>=60)','Сессия№','Q1 ID','Q2 ID','Q3 ID','Q4 ID','Правильных (0-4)','Баллы блиц (0-20)','Дата проверки']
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

def write_blitz_row(path,fio,grp,attempt,score_work,blitz_open,ses,qids,correct,blitz_score):
    wb=openpyxl.load_workbook(path)
    ws=ensure_sheet(wb,'Блиц-результаты')
    rr=ws.max_row+1
    row=[rr-3,fio,grp,'',attempt,score_work,'да' if blitz_open else 'нет',ses]+qids+[correct,blitz_score,datetime.datetime.now().strftime('%Y-%m-%d')]
    for j,v in enumerate(row,start=1):ws.cell(row=rr,column=j,value=v)
    try:wb.save(path)
    except Exception as e:print('xlsx save err',path,e)

def write_results_blitz_cell(path,fio,attempt,blitz_score):
    wb=openpyxl.load_workbook(path)
    ws=wb['Результаты'] if 'Результаты' in wb.sheetnames else (wb.active if wb.sheetnames else None)
    if ws is None:return
    fio_n=norm(fio)
    r0=None
    for r in range(4,34):
        if norm(ws.cell(row=r,column=2).value)==fio_n:r0=r;break
    if r0 is None:
        r0=ws.max_row+1;ws.cell(row=r0,column=2,value=fio)
    col=6+(attempt-1)*2+1
    if 1<=col<=12:
        ws.cell(row=r0,column=col,value=blitz_score)
    try:wb.save(path)
    except Exception as e:print('res save err',path,e)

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
    a=attempts_for(k);used=a.get('count',len(a.get('used',[])));blocked=used>=3
    if blocked:return jsonify({'error':'Использовано 3 попытки — загрузка заблокирована.','blocked':True}),409
    f=request.files.get('file')
    if not f or not f.filename.lower().endswith(('.pdf','.docx')):return jsonify({'error':'Нужен файл .pdf или .docx'}),400
    fio=request.form.get('fio','').strip();grp=request.form.get('grp','').strip()
    code=request.form.get('code','').strip()
    ok_v,msg_v,st_v=validate_code(code,fio)
    if not ok_v:return jsonify({'error':msg_v,'bad_code':True}),400
    fn='%s_%s_%s'%(re.sub(r'\W+','',fio[:12]) or 'x',datetime.datetime.now().strftime('%Y%m%d%H%M%S'),f.filename)
    path=os.path.join(UPLOADS,fn);f.save(path)
    try:
        g=grade_full(path)
    except Exception as e:
        print('grade_full fallback:',e);g=grade_work(path)
    score=g['score'];grade=g['grade'];blitz=g['blitz_open']
    attempt,blocked,last=add_attempt(k,fio,grp,fn,grade,score,blitz)
    if not blitz:
        try: write_results_blitz_cell(RES_X,fio,attempt,0); write_results_blitz_cell(OCB_X,fio,attempt,0)
        except Exception as e: print('blitz=0 write:',e)
    return jsonify({'ok':True,'file':fn,'score':score,'grade':grade,'attempt':attempt,'blocked':blocked,
                    'blitz_open':blitz,'session':attempt if (1<=attempt<=30) else 1,
                    'imgs':g.get('imgs',0),'methods':g.get('met',0),'et_tokens':g.get('et',0),
                    'report_pdf':g.get('pdf',''),'detail':g.get('detail','')[:300]})

@app.route('/blitz/start',methods=['POST'])
def blitz_start():
    d=json.loads(request.data);k=d.get('k','');ses=d.get('session',1)
    if not (1<=ses<=30):return jsonify({'error':'нет сессии'}),400
    slots=SESSIONS.get(ses)
    if not slots:return jsonify({'error':'сессия не найдена'}),404
    return jsonify({'session':ses,'questions':[{'id':sl['id'],'type':sl['type'],'cls':sl['cls'],'q':sl['q'],'sec':sl['sec']} for sl in slots]})

@app.route('/blitz/submit',methods=['POST'])
def blitz_submit():
    d=json.loads(request.data);k=d.get('k','');answers=d.get('answers',[])
    st=load_state();meta=st.get(k,{});fio=meta.get('fio','') or k.split('|')[0];grp=meta.get('grp','')
    a=attempts_for(k);attempt=a.get('count',len(a.get('used',[])));blocked=attempt>=3
    if blocked:return jsonify({'error':'попытки исчерпаны'}),409
    last=a.get('used',[])[-1] if a.get('used') else {}
    ses=attempt if 1<=attempt<=30 else 1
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
    blitz_score=correct*5
    last_score=last.get('score',0)
    qids=[str(sl.get('id')) for sl in answers[:4]]
    write_blitz_row(RES_X,fio,grp,attempt,last_score,last.get('blitz',False),ses,qids,correct,blitz_score)
    write_blitz_row(OCB_X,fio,grp,attempt,last_score,last.get('blitz',False),ses,qids,correct,blitz_score)
    write_results_blitz_cell(RES_X,fio,attempt,blitz_score)
    write_results_blitz_cell(OCB_X,fio,attempt,blitz_score)
    return jsonify({'session':ses,'correct':correct,'score':blitz_score,'attempt':attempt,'detail':detail})

if __name__=='__main__':
    app.run(host='127.0.0.1',port=8080,debug=False)
