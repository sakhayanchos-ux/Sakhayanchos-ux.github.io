"""Private backend. Run behind an HTTPS reverse proxy; no external dependencies."""
import os, json, sqlite3, secrets, hmac, time, re, threading, io, zipfile, mimetypes
from datetime import datetime, timezone, timedelta
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, quote
from http.cookies import SimpleCookie
from xml.sax.saxutils import escape

ROOT=Path(__file__).resolve().parent
LOCAL=os.environ.get('QR_LOCAL_TEST')=='1'
ORIGIN=os.environ.get('QR_ORIGIN','http://127.0.0.1:8765' if LOCAL else '')
ADMIN=os.environ.get('QR_ADMIN_PASSWORD',''); STAFF=os.environ.get('QR_STAFF_PASSWORD','')
DATA=os.environ.get('QR_DATA_DIR',''); CONFIG=os.environ.get('QR_CONFIG','')
if not (ORIGIN and DATA and CONFIG and len(ADMIN)>=12 and len(STAFF)>=12 and ADMIN!=STAFF): raise SystemExit('Set QR_ORIGIN, QR_DATA_DIR, QR_CONFIG and two different passwords (12+ characters).')
if not LOCAL and not ORIGIN.startswith('https://'): raise SystemExit('Production needs HTTPS.')
os.umask(0o077)
PRIVATE=Path(DATA).resolve(); PRIVATE.mkdir(mode=0o700,parents=True,exist_ok=True)
if PRIVATE==ROOT or ROOT in PRIVATE.parents: raise SystemExit('QR_DATA_DIR must be outside the website.')
cfg=json.loads(Path(CONFIG).read_text()); COACHES=cfg['coaches']; PRIVACY=cfg['privacy']
if not COACHES or not PRIVACY.strip() or len({c['id'] for c in COACHES})!=len(COACHES): raise SystemExit('Specify unique real consultant IDs and privacy information.')
for coach in COACHES:
 if not re.fullmatch(r'[A-Za-z0-9_-]{1,60}',coach['id']): raise SystemExit('Invalid coach ID.')
 if not str(coach.get('photo','')).startswith('photos/') or not re.fullmatch(r'photos/[A-Za-z0-9_.-]+\.(?:png|jpe?g|webp)',coach['photo'],re.I):
  if coach.get('photo'): raise SystemExit('Photos must use photos/filename.jpg or png/webp.')
DB=PRIVATE/'survey.sqlite3'
FIELDS=[('first_name','Имя'),('last_name','Фамилия'),('phone','Телефон / WhatsApp'),('source','Как узнали о мероприятии?'),('interest','Что вас заинтересовало?'),('club','Посещаете ли клуб питания?'),('product_experience','Знакомы ли вы с продуктами Herbalife?'),('wishes','Пожелания / вопросы'),('business_income','Интересна ли вам возможность дополнительного дохода?'),('business_start','Хотели бы вы узнать, с чего начать?')]
LEGACY_FIELDS=[('address','Как к вам обращаться?'),('goal','Какая у вас цель?'),('herbalife','Знакомы ли вы с Herbalife?'),('products','Пользовались ли продуктами Herbalife?'),('extra','Дополнительная информация'),('business_partner','Хотели бы вы узнать, как стать консультантом Herbalife?')]
CONSENT_DATA='Согласен(на) на обработку моих персональных данных и передачу выбранному консультанту для обработки анкеты.'
CONSENT_MSG='Согласен(на) получать сообщения от консультанта через WhatsApp.'
CONSENT_REF='Подтверждаю согласие указанных знакомых на передачу их контактов.'

COACH_IDS={c['id'] for c in COACHES}
SESSIONS={}; LOCK=threading.Lock(); LIMIT={}
def now(): return datetime.now(timezone.utc).isoformat()
def db():
 c=sqlite3.connect(DB,timeout=10);c.row_factory=sqlite3.Row;c.execute('PRAGMA foreign_keys=ON');return c
with db() as c:
 c.executescript('''CREATE TABLE IF NOT EXISTS events(id TEXT PRIMARY KEY,title TEXT NOT NULL,created TEXT NOT NULL,open INTEGER NOT NULL CHECK(open IN(0,1)));CREATE UNIQUE INDEX IF NOT EXISTS only_open_event ON events(open) WHERE open=1;CREATE TABLE IF NOT EXISTS submissions(token TEXT PRIMARY KEY,request_id TEXT NOT NULL UNIQUE,event_id TEXT NOT NULL REFERENCES events(id),coach_id TEXT NOT NULL,answers TEXT NOT NULL,refs TEXT NOT NULL,consent_message INTEGER NOT NULL,created TEXT NOT NULL,gift TEXT NOT NULL DEFAULT '', consent_data INTEGER NOT NULL DEFAULT 1, ref_consent INTEGER NOT NULL DEFAULT 0);CREATE INDEX IF NOT EXISTS submissions_coach ON submissions(event_id,coach_id);''')
def active(c): return c.execute('SELECT * FROM events WHERE open=1').fetchone()
def row(r):
 d=dict(r);d['answers']=json.loads(d['answers']);d['refs']=json.loads(d['refs']);return d
class Problem(Exception):
 def __init__(self,status,message): self.status=status;self.message=message

def clean(x,m=100):
 if not isinstance(x,str) or len(x)>m: raise Problem(400,'Проверьте длину полей.')
 return x.strip()
def phone(s):return bool(re.fullmatch(r'\+?[\d\s()\-]{7,32}',s) and 7<=len(re.sub(r'\D','',s))<=15)
def validate(b):
 cid=b.get('coach_id');a=b.get('answers');refs=b.get('refs');rid=b.get('request_id')
 if not isinstance(cid,str) or cid not in COACH_IDS:raise Problem(400,'Пожалуйста, выберите консультанта.')
 if not isinstance(a,dict) or not isinstance(refs,list) or len(refs)>10 or not isinstance(rid,str) or not re.fullmatch('[a-f0-9]{32}',rid):raise Problem(400,'Проверьте форму.')
 ans={k:clean(a.get(k,''),500 if k in ('extra','wishes') else 100) for k,_ in FIELDS}
 ans['name']=ans['first_name']+' '+ans['last_name']
 if not ans['first_name'] or not ans['last_name'] or not phone(ans['phone']) or b.get('consent_data') is not True:raise Problem(400,'Имя, фамилия, телефон и согласие обязательны.')
 if refs and b.get('ref_consent') is not True:raise Problem(400,'Подтвердите согласие знакомых.')
 rr=[]
 for r in refs:
  if not isinstance(r,dict):raise Problem(400,'Проверьте рекомендации.')
  n=clean(r.get('name',''));p=clean(r.get('phone',''),32)
  if len(n.split())<2 or not phone(p):raise Problem(400,'Укажите имя, фамилию и телефон каждой рекомендации.')
  rr.append({'name':n,'phone':p})
 return cid,ans,rr,rid

XLSX_STYLES='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="4"><font><sz val="12"/><color rgb="FF20352C"/><name val="Arial"/><family val="2"/></font><font><b/><sz val="15"/><color rgb="FF123D32"/><name val="Arial"/></font><font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FF516458"/><name val="Arial"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF123D32"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF1F4EC"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFD8E1D2"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="49" fontId="1" fillId="0" borderId="1" xfId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="49" fontId="2" fillId="2" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="49" fontId="3" fillId="3" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'

def xlsx(rows,coach_name):
 ns='http://schemas.openxmlformats.org/'
 def sheet(data):
  def txt(v):return escape(re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(v or '')))
  def make_row(i,pair):
   style,value=pair;v=str(value or '');lines=sum(max(1,(len(line)+31)//32) for line in v.split('\n'));ht=8 if style==0 else min(409,max(29 if style==1 else 26 if style==2 else 19 if style==3 else 22,lines*(20 if style==1 else 15 if style==3 else 18)+6))
   return f'<row r="{i+1}" ht="{ht}" customHeight="1"><c r="A{i+1}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{txt(value)}</t></is></c></row>'
  return '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="'+ns+'spreadsheetml/2006/main"><sheetViews><sheetView showGridLines="0" zoomScale="100" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="19"/><cols><col min="1" max="1" width="43" customWidth="1"/></cols><sheetData>'+''.join(make_row(i,r) for i,r in enumerate(data))+'</sheetData><pageMargins left="0.25" right="0.25" top="0.35" bottom="0.35" header="0" footer="0"/></worksheet>'
 def q(list_,k,v):list_.extend([(3,k),(4,v or '—')])
 def yes(v):return 'Да' if v else 'Нет'
 def name(r):
  a=r['answers'];return ' '.join(x for x in (a.get('first_name'),a.get('last_name')) if x) or a.get('name') or 'Участник'
 def answer(r,k):
  a=r['answers']
  if k=='first_name' and not a.get(k) and a.get('name'):return a['name']
  if k=='last_name' and not a.get(k) and a.get('name') and not a.get('first_name'):return 'Не разделено в старой анкете'
  return a.get(k) or '—'
 data=[(1,'Анкеты'),(4,coach_name)];refs=[(1,'Рекомендации'),(4,coach_name)]
 for i,r in enumerate(rows,1):
  n=name(r);data.extend([(0,''),(2,f'{i}. {n}')]);q(data,'Дата заполнения (Якутск)',datetime.fromisoformat(r['created']).astimezone(timezone(timedelta(hours=9))).strftime('%d.%m.%Y %H:%M:%S'));q(data,'Кто ваш консультант?',coach_name)
  for k,label in FIELDS:
   if k not in ('product_experience','business_start') or k in r['answers']:q(data,label,answer(r,k))
  for k,label in LEGACY_FIELDS:
   if r['answers'].get(k):q(data,label+' (старая анкета)',r['answers'][k])
  q(data,CONSENT_DATA,yes(r.get('consent_data')));q(data,CONSENT_MSG,yes(r.get('consent_message')));q(data,CONSENT_REF,yes(r.get('ref_consent')));q(data,'Количество рекомендаций',str(len(r['refs'])));q(data,'Подарок',r.get('gift') or 'Не выдан')
  refs.extend([(0,''),(2,f'{i}. {n}')])
  if not r['refs']:refs.append((4,'Нет рекомендаций'))
  for j,f in enumerate(r['refs'],1):
   refs.append((3,f'Рекомендация {j}'));q(refs,'Имя и фамилия',f['name']);q(refs,'Телефон',f['phone'])
 files={'[Content_Types].xml':f'<Types xmlns="{ns}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>','_rels/.rels':f'<Relationships xmlns="{ns}package/2006/relationships"><Relationship Id="rId1" Type="{ns}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>','xl/workbook.xml':f'<workbook xmlns="{ns}spreadsheetml/2006/main" xmlns:r="{ns}officeDocument/2006/relationships"><sheets><sheet name="Анкеты" sheetId="1" r:id="rId1"/><sheet name="Рекомендации" sheetId="2" r:id="rId2"/></sheets><calcPr calcMode="autoNoTable" iterate="1" iterateCount="100" iterateDelta="0.001"/></workbook>','xl/_rels/workbook.xml.rels':f'<Relationships xmlns="{ns}package/2006/relationships"><Relationship Id="rId1" Type="{ns}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{ns}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="{ns}officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>','xl/styles.xml':XLSX_STYLES,'xl/worksheets/sheet1.xml':sheet(data),'xl/worksheets/sheet2.xml':sheet(refs)}
 out=io.BytesIO()
 with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
  for n,s in files.items():z.writestr(n,s.encode())
 return out.getvalue()

class Handler(BaseHTTPRequestHandler):
 def log_message(self,*a):pass # Do not log personal fields or voucher URLs.
 def respond(self,status,payload,kind='application/json; charset=utf-8',headers=None):
  b=json.dumps(payload,ensure_ascii=False).encode() if kind.startswith('application/json') else payload
  self.send_response(status);self.send_header('Content-Type',kind);self.send_header('Content-Length',str(len(b)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('Referrer-Policy','no-referrer');self.send_header('X-Frame-Options','DENY');self.send_header('Content-Security-Policy',"default-src 'self'; style-src 'self' 'unsafe-inline'; script-src 'self'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'")
  if not LOCAL:self.send_header('Strict-Transport-Security','max-age=31536000')
  for k,v in (headers or {}).items():self.send_header(k,v)
  self.end_headers();self.wfile.write(b)
 def fail(self,e):self.respond(e.status,{'error':e.message})
 def cookies(self):
  jar=SimpleCookie();jar.load(self.headers.get('Cookie',''));return jar['ny_qr_session'].value if 'ny_qr_session' in jar else ''
 def role(self,allow):
  s=SESSIONS.get(self.cookies());
  if not s or s[1]<time.time() or s[0] not in allow:raise Problem(401,'Войдите в систему.')
  return s[0]
 def cookie(self,val,maxage):return f'ny_qr_session={val}; HttpOnly; SameSite=Strict; Path=/; Max-Age={maxage}'+('' if LOCAL else '; Secure')
 def limited(self,key,max_count,secs):
  with LOCK:
   t=time.time()
   for k in list(LIMIT):
    if LIMIT[k][0]<t-3600: LIMIT.pop(k,None)
   start,count=LIMIT.get(key,(t,0))
   if t-start>=secs:start,count=t,0
   if count>=max_count:raise Problem(429,'Слишком много попыток. Попробуйте позже.')
   LIMIT[key]=(start,count+1)
 def body(self):
  if self.headers.get('Origin')!=ORIGIN or 'application/json' not in self.headers.get('Content-Type',''):raise Problem(403,'Недопустимый запрос.')
  try:
   n=int(self.headers.get('Content-Length','0'))
   if not 0<n<=32768:raise ValueError()
   b=json.loads(self.rfile.read(n));
   if not isinstance(b,dict):raise ValueError()
   return b
  except Exception:raise Problem(400,'Некорректный запрос.')
 def do_GET(self):
  try:
   p=urlparse(self.path); path=p.path.strip('/')
   if path=='api/config':
    with db() as c:
     e=active(c); return self.respond(200,{'coaches':COACHES,'privacy':PRIVACY,'open':bool(e),'title':e['title'] if e else ''})
   if path=='api/staff/session':self.role({'staff','admin'});return self.respond(200,{'ok':True})
   if path=='api/dashboard':
    self.role({'admin'})
    with db() as c:
     events=[dict(x) for x in c.execute('SELECT * FROM events ORDER BY created DESC')];rows=[row(x) for x in c.execute('SELECT * FROM submissions ORDER BY created DESC')];return self.respond(200,{'events':events,'rows':rows,'coaches':COACHES})
   if path=='api/export':
    self.role({'admin'});q=parse_qs(p.query);eid=q.get('event',[''])[0];cid=q.get('coach',[''])[0]
    if cid not in COACH_IDS:raise Problem(400,'Консультант не найден.')
    with db() as c:rows=[row(x) for x in c.execute('SELECT * FROM submissions WHERE event_id=? AND coach_id=? ORDER BY created',(eid,cid))]
    coach_name=next(x['name'] for x in COACHES if x['id']==cid);name=coach_name+' — анкеты.xlsx';return self.respond(200,xlsx(rows,coach_name),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',{'Content-Disposition':"attachment; filename=ankety.xlsx; filename*=UTF-8''"+quote(name)})
   if path in ('','index.html'):return self.respond(200,(ROOT/'index.html').read_text().replace('<html lang="ru">','<html lang="ru" data-live="true">').encode(),'text/html; charset=utf-8')
   if path in {'app.js','style.css','qr.js','jsqr.js','tanita.webp'} or re.fullmatch(r'photos/[A-Za-z0-9_.-]+\.(?:jpg|jpeg|png|webp)',path,re.I):
    p=ROOT/path
    if not p.is_file():raise Problem(404,'Файл не найден.')
    return self.respond(200,p.read_bytes(),mimetypes.guess_type(p)[0] or 'application/octet-stream')
   raise Problem(404,'Страница не найдена.')
  except Problem as e:self.fail(e)
  except Exception:self.fail(Problem(500,'Ошибка сервера.'))
 def do_POST(self):
  try:
   b=self.body();path=urlparse(self.path).path.strip('/')
   if path=='api/login':
    self.limited('login:'+self.client_address[0],12,300);role=b.get('role');pw=b.get('password','');want=ADMIN if role=='admin' else STAFF if role=='staff' else None
    if not want or not isinstance(pw,str) or not hmac.compare_digest(pw.encode(),want.encode()):raise Problem(401,'Неверный пароль.')
    s=secrets.token_urlsafe(32)
    with LOCK:
     for key,val in list(SESSIONS.items()):
      if val[1]<time.time():SESSIONS.pop(key,None)
     SESSIONS[s]=(role,time.time()+28800)
    return self.respond(200,{'ok':True},headers={'Set-Cookie':self.cookie(s,28800)})
   if path=='api/logout':SESSIONS.pop(self.cookies(),None);return self.respond(200,{'ok':True},headers={'Set-Cookie':self.cookie('',0)})
   if path=='api/submit':
    self.limited('submit:'+self.client_address[0],120,60);cid,answers,refs,rid=validate(b)
    with db() as c:
     c.execute('BEGIN IMMEDIATE');existing=c.execute('SELECT token FROM submissions WHERE request_id=?',(rid,)).fetchone()
     if existing:return self.respond(200,{'token':existing['token']})
     e=active(c)
     if not e:raise Problem(409,'Мероприятие уже завершилось.')
     token=secrets.token_hex(16)
     c.execute('INSERT INTO submissions(token,request_id,event_id,coach_id,answers,refs,consent_message,created,ref_consent) VALUES (?,?,?,?,?,?,?,?,?)',(token,rid,e['id'],cid,json.dumps(answers,ensure_ascii=False),json.dumps(refs,ensure_ascii=False),int(b.get('consent_message') is True),now(),int(b.get('ref_consent') is True)))
    return self.respond(200,{'token':token})
   if path in ('api/event/open','api/event/close'):
    self.role({'admin'})
    with db() as c:
     c.execute('BEGIN IMMEDIATE')
     if path.endswith('/close'):c.execute('UPDATE events SET open=0 WHERE open=1')
     elif not active(c):
      title=clean(b.get('title','Новогодняя встреча')) or 'Новогодняя встреча';c.execute('INSERT INTO events VALUES(?,?,?,1)',(secrets.token_hex(16),title,now()))
    return self.respond(200,{'ok':True})
   if path=='api/redeem':
    self.role({'staff','admin'});token=clean(b.get('token',''),64);gift=clean(b.get('gift',''))
    if not gift:raise Problem(400,'Укажите подарок.')
    with db() as c:
     c.execute('BEGIN IMMEDIATE');r=c.execute('SELECT gift FROM submissions WHERE token=?',(token,)).fetchone()
     if not r:raise Problem(404,'QR-код не найден.')
     if r['gift']:raise Problem(409,'Подарок уже выдан.')
     c.execute('UPDATE submissions SET gift=? WHERE token=?',(gift,token))
    return self.respond(200,{'ok':True})
   raise Problem(404,'Запрос не найден.')
  except Problem as e:self.fail(e)
  except Exception:self.fail(Problem(500,'Ошибка сервера.'))

if __name__=='__main__':
 ThreadingHTTPServer(('127.0.0.1',int(os.getenv('QR_PORT','8765'))),Handler).serve_forever()
