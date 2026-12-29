"""Private backend. Run behind an HTTPS reverse proxy; no external dependencies."""
import os, json, sqlite3, secrets, hmac, time, re, threading, io, zipfile, mimetypes
from datetime import datetime, timezone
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
FIELDS=[('name','Имя и фамилия'),('address','Как обращаться'),('phone','Телефон / WhatsApp'),('source','Источник'),('interest','Интересы'),('goal','Цель'),('club','Клуб'),('herbalife','Знакомство с Herbalife'),('products','Продукты Herbalife'),('extra','Дополнительная информация'),('wishes','Пожелания')]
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
 if not ans['name'] or not phone(ans['phone']) or b.get('consent_data') is not True:raise Problem(400,'Имя, телефон и согласие обязательны.')
 if refs and b.get('ref_consent') is not True:raise Problem(400,'Подтвердите согласие знакомых.')
 rr=[]
 for r in refs:
  if not isinstance(r,dict):raise Problem(400,'Проверьте рекомендации.')
  n=clean(r.get('name',''));p=clean(r.get('phone',''),32)
  if not n or not phone(p):raise Problem(400,'Укажите имя и телефон каждой рекомендации.')
  rr.append({'name':n,'phone':p})
 return cid,ans,rr,rid

def xlsx(rows):
 ns='http://schemas.openxmlformats.org/'
 def col(i):
  s='';i+=1
  while i:i,j=divmod(i-1,26);s=chr(65+j)+s
  return s
 def sheet(data):
  def txt(v):return escape(re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(v or '')))
  return '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="'+ns+'spreadsheetml/2006/main"><sheetData>'+''.join(f'<row r="{i+1}">'+''.join(f'<c r="{col(j)}{i+1}" t="inlineStr"><is><t xml:space="preserve">{txt(v)}</t></is></c>' for j,v in enumerate(r))+'</row>' for i,r in enumerate(data))+'</sheetData></worksheet>'
 data=[['Дата',*[label for _,label in FIELDS],'Согласие на сообщения','Подарок']]+[[r['created'],*[r['answers'].get(k,'') for k,_ in FIELDS],'Да' if r['consent_message'] else 'Нет',r['gift']] for r in rows]
 refs=[['Участник','Имя знакомого','Телефон']]+[[r['answers']['name'],f['name'],f['phone']] for r in rows for f in r['refs']]
 files={'[Content_Types].xml':f'<Types xmlns="{ns}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>','_rels/.rels':f'<Relationships xmlns="{ns}package/2006/relationships"><Relationship Id="rId1" Type="{ns}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>','xl/workbook.xml':f'<workbook xmlns="{ns}spreadsheetml/2006/main" xmlns:r="{ns}officeDocument/2006/relationships"><sheets><sheet name="Анкеты" sheetId="1" r:id="rId1"/><sheet name="Рекомендации" sheetId="2" r:id="rId2"/></sheets></workbook>','xl/_rels/workbook.xml.rels':f'<Relationships xmlns="{ns}package/2006/relationships"><Relationship Id="rId1" Type="{ns}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{ns}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>','xl/worksheets/sheet1.xml':sheet(data),'xl/worksheets/sheet2.xml':sheet(refs)}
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
    name=next(x['name'] for x in COACHES if x['id']==cid)+' — анкеты.xlsx';return self.respond(200,xlsx(rows),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',{'Content-Disposition':"attachment; filename=ankety.xlsx; filename*=UTF-8''"+quote(name)})
   if path in ('','index.html'):return self.respond(200,(ROOT/'index.html').read_text().replace('<html lang="ru">','<html lang="ru" data-live="true">').encode(),'text/html; charset=utf-8')
   if path in {'app.js','style.css','qr.js'} or re.fullmatch(r'photos/[A-Za-z0-9_.-]+\.(?:jpg|jpeg|png|webp)',path,re.I):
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
