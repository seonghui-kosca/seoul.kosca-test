import os, io, json, secrets, hashlib, hmac, time, sqlite3, threading, base64, zipfile, html, re
from pathlib import Path
from datetime import datetime, timezone, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from http.cookies import SimpleCookie
from urllib.parse import urlsplit, parse_qs, quote
from contextlib import contextmanager
os.environ.setdefault('OPENCV_IO_MAX_IMAGE_PIXELS','16000000')
import cv2, numpy as np, qrcode
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
BASE=Path(__file__).resolve().parent
LOCAL=os.environ.get('LOCAL_TEST')=='1'
DSN=os.environ.get('DATABASE_URL','')
if not LOCAL and not DSN: raise RuntimeError('DATABASE_URL is required; local storage is disabled in hosted mode')
if DSN:
 import psycopg
 from psycopg.rows import dict_row
KEY=os.environ.get('SESSION_SECRET','')
ADMIN=os.environ.get('ADMIN_PASSWORD',''); STAFF=os.environ.get('STAFF_PASSWORD','')
if len(KEY)<32 or min(len(ADMIN),len(STAFF))<12 or ADMIN==STAFF: raise RuntimeError('Set a 32+ character SESSION_SECRET and distinct 12+ character ADMIN_PASSWORD and STAFF_PASSWORD')
KEY=KEY.encode(); TZ=timezone(timedelta(hours=9))
CARDS=os.environ.get('ENABLE_ATTENDEE_LINKS','0')=='1'
SQLITE=os.environ.get('LOCAL_DB',str(BASE/'local_test.sqlite3'))
LOCK=threading.Lock(); LIMIT={}; DECODES=threading.BoundedSemaphore(2)

def now():return datetime.now(TZ).isoformat(timespec='seconds')
def eq(a,b):return hmac.compare_digest(str(a).encode(),str(b).encode())
def session_hash(s):return hmac.new(KEY,s.encode(),hashlib.sha256).hexdigest()
class DB:
 def __init__(self,c):self.c=c
 def execute(self,s,args=()):return self.c.execute(s.replace('?','%s') if DSN else s,args)
@contextmanager
def db(write=False):
 c=psycopg.connect(DSN,row_factory=dict_row) if DSN else sqlite3.connect(SQLITE,timeout=15)
 if not DSN:c.row_factory=sqlite3.Row;c.execute('PRAGMA foreign_keys=ON');c.execute('BEGIN IMMEDIATE' if write else 'BEGIN')
 try:yield DB(c);c.commit()
 except: c.rollback();raise
 finally:c.close()

def init():
 with db(True) as c:
  c.execute('CREATE TABLE IF NOT EXISTS events (id TEXT PRIMARY KEY, name TEXT NOT NULL, created TEXT NOT NULL)')
  c.execute('''CREATE TABLE IF NOT EXISTS people (id TEXT PRIMARY KEY,event TEXT NOT NULL REFERENCES events(id), no TEXT NOT NULL, dept TEXT NOT NULL,name TEXT NOT NULL,desk TEXT NOT NULL,page TEXT NOT NULL, token TEXT NOT NULL UNIQUE, kind TEXT NOT NULL DEFAULT '', proxy TEXT NOT NULL DEFAULT '', signed INTEGER NOT NULL DEFAULT 0, paid INTEGER NOT NULL DEFAULT 0, badge INTEGER NOT NULL DEFAULT 0, method TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', version INTEGER NOT NULL DEFAULT 0, updated TEXT NOT NULL DEFAULT '', UNIQUE(event,no))''')
  # Add attendance fields without replacing existing tables, event IDs or QR tokens.
  if DSN:
   columns={r['column_name'] for r in c.execute("SELECT column_name FROM information_schema.columns WHERE table_schema=current_schema() AND table_name='people'")}
  else:
   columns={r['name'] for r in c.execute('PRAGMA table_info(people)')}
  migrate='checked_in_at' not in columns
  if migrate:c.execute("ALTER TABLE people ADD COLUMN checked_in_at TEXT NOT NULL DEFAULT ''")
  if 'checkin_method' not in columns:c.execute("ALTER TABLE people ADD COLUMN checkin_method TEXT NOT NULL DEFAULT ''")
  if migrate:
   c.execute("UPDATE people SET checked_in_at=CASE WHEN updated='' THEN ? ELSE updated END,checkin_method=CASE WHEN method='' THEN '수기' ELSE method END WHERE signed=1",(now(),))
  c.execute('CREATE TABLE IF NOT EXISTS scans (event TEXT NOT NULL, desk TEXT NOT NULL, no TEXT NOT NULL, seq TEXT NOT NULL, PRIMARY KEY(event,desk))')
  c.execute('CREATE TABLE IF NOT EXISTS sessions (id TEXT PRIMARY KEY,role TEXT NOT NULL,expires BIGINT NOT NULL)')
  if not c.execute('SELECT id FROM events LIMIT 1').fetchone():
   e='demo';c.execute('INSERT INTO events VALUES (?,?,?)',(e,'제42회 정기총회 · 가상 명단 테스트',now()))
   for n,d,p in [(1,'(주)대한건설','김가상'),(2,'(주)서울건설','박가상'),(3,'미래전문건설(주)','이가상'),(4,'(주)한빛건설','최가상')]:
    add(c,e,str(n).zfill(3),d,p,'01' if n<=2 else '02','1')
def add(c,e,no,dept,name,desk,page):
 c.execute('INSERT INTO people(id,event,no,dept,name,desk,page,token) VALUES (?,?,?,?,?,?,?,?)',(secrets.token_hex(16),e,no,dept,name,desk,page,'KOSCA-'+secrets.token_hex(16).upper()))
def public(p):return {k:p[k] for k in ('no','dept','name','desk','page','checked_in_at','checkin_method')}
def state(e):
 with db() as c:return [public(p) for p in c.execute('SELECT * FROM people WHERE event=? ORDER BY no',(e,))]
def qr(token):
 img=qrcode.make(token,box_size=8,border=4);f=io.BytesIO();img.save(f,format='PNG');return f.getvalue()
def decode(raw):
 im=cv2.imdecode(np.frombuffer(raw,dtype=np.uint8),cv2.IMREAD_COLOR)
 if im is None:return None
 h,w=im.shape[:2]
 if max(h,w)>1800:im=cv2.resize(im,(round(w*1800/max(h,w)),round(h*1800/max(h,w))))
 for frame in (im,cv2.cvtColor(im,cv2.COLOR_BGR2GRAY)):
  try:
   val,_,_=cv2.QRCodeDetector().detectAndDecode(frame)
   if val:return val.strip().upper()
  except cv2.error:pass
 return None

def publish(c,e,p,desk):
 seq=str(time.time_ns())+'-'+secrets.token_hex(4)
 for d in sorted({desk,'all',p['desk']}):
  c.execute('INSERT INTO scans VALUES (?,?,?,?) ON CONFLICT(event,desk) DO UPDATE SET no=excluded.no,seq=excluded.seq',(e,d,p['no'],seq))
 return seq

def checkin(c,e,p,method,desk):
 # Caller holds a row lock (Postgres) or an immediate write transaction (SQLite).
 # Preserve the original check-in time and method even on repeated scans.
 duplicate=bool(p['checked_in_at'])
 if not duplicate:
  c.execute("UPDATE people SET checked_in_at=?,checkin_method=? WHERE event=? AND no=? AND checked_in_at=''",(now(),method,e,p['no']))
  p=c.execute('SELECT * FROM people WHERE event=? AND no=?',(e,p['no'])).fetchone()
 seq=publish(c,e,p,desk)
 return {'no':p['no'],'person':public(p),'duplicate':duplicate,'seq':seq}

def safe_xlsx(ws,heads,rows):
 ws.append(heads)
 for vals in rows:
  ws.append(vals)
  for cell in ws[ws.max_row]:
   if isinstance(cell.value,str):cell.data_type='s'
 for cell in ws[1]:cell.fill=PatternFill('solid',fgColor='215A8A');cell.font=Font(bold=True,color='FFFFFF');cell.alignment=Alignment(vertical='center')
 ws.row_dimensions[1].height=25;ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
 for i,head in enumerate(heads,1):ws.column_dimensions[get_column_letter(i)].width=52 if ('링크' in head or '식별번호' in head) else 24 if '상호' in head or '수정' in head or '비고' in head else 16

def workbook(e,actual=False,issue=False,base=''):
 wb=Workbook();ws=wb.active
 if issue:
  ws.title='QR 발급대장'
  with db() as c:people=list(c.execute('SELECT * FROM people WHERE event=? ORDER BY no',(e,)))
  safe_xlsx(ws,['연번','상호·소속','대표자명','서명대','서명부 쪽','QR 식별번호','개인 QR 확인 링크'],[[p['no'],p['dept'],p['name'],p['desk'],p['page'],p['token'],base+'/card/'+p['token'] if CARDS else '참석자 링크 비활성화'] for p in people])
 else:
  ws.title='실제 참석자' if actual else '전체 관리대장'
  safe_xlsx(ws,['연번','상호·소속','대표자명','서명대','출석 여부','등록방식','최초 출석 등록시간(KST)'],[[p['no'],p['dept'],p['name'],p['desk'],'출석' if p['checked_in_at'] else '미등록',p['checkin_method'],p['checked_in_at'].replace('T',' ',1)] for p in state(e) if not actual or p['checked_in_at']])
 f=io.BytesIO();wb.save(f);return f.getvalue()

def import_rows(raw):
 # Guard against unusually large decompressed workbooks and formula cells.
 with zipfile.ZipFile(io.BytesIO(raw)) as z:
  if len(z.infolist())>1500 or sum(x.file_size for x in z.infolist())>30_000_000:raise ValueError('엑셀 파일이 너무 큽니다.')
 wb=load_workbook(io.BytesIO(raw),read_only=True,data_only=False);ws=wb.active
 if ws.max_row>1001 or ws.max_column>60:raise ValueError('첫 시트는 제목행 1개와 참석자 최대 1,000명으로 구성하세요.')
 values=ws.iter_rows(values_only=True);headers=next(values,())
 def norm(x):return re.sub(r'[\s·/]+','',str(x or '')).lower()
 hn=[norm(x) for x in headers]
 def idx(*aliases):
  for a in aliases:
   if norm(a) in hn:return hn.index(norm(a))
  return None
 col=[idx('연번','번호'),idx('상호','회사상호','회사명','소속','부서','팀','상호·소속'),idx('대표자명','대표자','대표자 성명','성명','이름','성명·대표자'),idx('서명대','서명대 번호'),idx('서명부 쪽','서명부 페이지','페이지')]
 if col[1] is None or col[2] is None:raise ValueError('첫 행에 상호(또는 소속)와 대표자명(또는 성명) 열이 필요합니다.')
 def val(row,i):
  x=row[i] if i is not None and i<len(row) else None
  if x is None:return ''
  if isinstance(x,str) and x.startswith('='):raise ValueError('수식 대신 값을 붙여넣은 명단을 사용하세요.')
  if isinstance(x,float) and x.is_integer():x=int(x)
  return str(x).strip()
 rows=[];seen=set()
 for row in values:
  if not any(x is not None and str(x).strip() for x in row):continue
  n=len(rows)+1;no,dept,name,desk,page=[val(row,i) for i in col]
  no=no or str(n);desk=desk or str((n-1)//50+1);page=page or str(((n-1)%50)//15+1)
  if no.isdigit():no=no.zfill(3)
  if desk.isdigit():desk=desk.zfill(2)
  if not dept or not name or no in seen or len(no)>20 or len(dept)>160 or len(name)>80 or not re.fullmatch(r'\d{2,3}',desk) or not re.fullmatch(r'\d{1,4}',page):raise ValueError(f'{n+1}행: 필수정보, 연번 중복, 서명대·페이지 형식을 확인하세요.')
  seen.add(no);rows.append((no,dept,name,desk,page))
 if not rows:raise ValueError('명단이 비어 있습니다.')
 return rows

def session(role):
 sid=secrets.token_urlsafe(32)
 with db(True) as c:
  c.execute('DELETE FROM sessions WHERE expires<?',(int(time.time()),));c.execute('INSERT INTO sessions VALUES (?,?,?)',(session_hash(sid),role,int(time.time())+8*3600))
 return sid
class Handler(BaseHTTPRequestHandler):
 def log_message(self,*a):pass
 def send(self,status,body,ctype='application/json; charset=utf-8',headers=None):
  if isinstance(body,(dict,list)):body=json.dumps(body,ensure_ascii=False).encode()
  elif isinstance(body,str):body=body.encode()
  self.send_response(status);self.send_header('Content-Type',ctype);self.send_header('Content-Length',str(len(body)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('Referrer-Policy','no-referrer');self.send_header('X-Frame-Options','DENY');self.send_header('X-Robots-Tag','noindex, nofollow');self.send_header('Permissions-Policy','camera=(self), microphone=(), geolocation=()');self.send_header('Content-Security-Policy',"default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; media-src 'self' blob:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'")
  if not LOCAL:self.send_header('Strict-Transport-Security','max-age=31536000')
  for k,v in (headers or {}).items():self.send_header(k,v)
  self.end_headers();self.wfile.write(body)
 def base_url(self):
  b=os.environ.get('PUBLIC_BASE_URL') or os.environ.get('RENDER_EXTERNAL_URL')
  if b:return b.rstrip('/')
  return ('http://' if LOCAL else 'https://')+self.headers.get('Host','localhost')
 def cookie(self):
  try:c=SimpleCookie();c.load(self.headers.get('Cookie',''));return c['qr_session'].value if 'qr_session' in c else ''
  except:return ''
 def auth(self):
  sid=self.cookie()
  if not sid or len(sid)>100:return None
  with db() as c:p=c.execute('SELECT role FROM sessions WHERE id=? AND expires>?',(session_hash(sid),int(time.time()))).fetchone()
  return p['role'] if p else None
 def getbody(self,limit):
  n=int(self.headers.get('Content-Length','0'))
  if n<=0 or n>limit:raise ValueError('파일 또는 입력 크기를 확인하세요.')
  return self.rfile.read(n)
 def query(self):return parse_qs(urlsplit(self.path).query)
 def event(self):
  e=self.query().get('event',['demo'])[0]
  with db() as c:found=c.execute('SELECT id FROM events WHERE id=?',(e,)).fetchone()
  if not found:raise ValueError('회의를 선택하세요.')
  return e
 def do_GET(self):
  try:self.get()
  except ValueError as e:self.send(400,{'error':str(e)})
  except (BrokenPipeError,ConnectionResetError):pass
  except Exception as e:print('GET error',type(e).__name__,flush=True);self.send(500,{'error':'서버 처리 오류'})
 def get(self):
  path=urlsplit(self.path).path
  if path=='/health':return self.send(200,'ok','text/plain')
  if path=='/robots.txt':return self.send(200,'User-agent: *\nDisallow: /','text/plain')
  if path=='/':return self.send(200,(BASE/'index.html').read_bytes(),'text/html; charset=utf-8')
  if path.startswith('/card/') and CARDS:
   token=path.split('/')[-1]
   if not re.fullmatch('KOSCA-[0-9A-F]{32}',token):return self.send(404,'참석증을 찾을 수 없습니다.','text/plain; charset=utf-8')
   with db() as c:p=c.execute('SELECT people.desk,people.token,events.name AS event_name FROM people JOIN events ON people.event=events.id WHERE token=?',(token,)).fetchone()
   if not p:return self.send(404,'참석증을 찾을 수 없습니다.','text/plain; charset=utf-8')
   im=base64.b64encode(qr(token)).decode();name=html.escape(p['event_name']);desk=html.escape(p['desk'])
   return self.send(200,f'''<!doctype html><html lang="ko"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>개인 QR 참석증</title><style>body{{font:16px system-ui,sans-serif;margin:0;background:#edf4f9;color:#1b3b56;padding:20px}}main{{max-width:380px;margin:10px auto;background:white;border-radius:18px;padding:26px;text-align:center;box-shadow:0 10px 35px #173b5912}}img{{width:100%;max-width:280px}}.desk{{background:#205c8f;color:white;padding:20px;border-radius:12px;font-size:22px}}b{{display:block;font-size:45px}}small{{color:#637b8d}}</style><main><small>대한전문건설협회 서울특별시회</small><h2>{name}</h2><p>개인별 QR 참석증</p><img alt="개인 QR코드" src="data:image/png;base64,{im}"><div class="desk">지정 서명대<b>{desk}번</b></div><p>지정 서명대에서 이 화면을 직원에게 보여 주세요.</p><small>참석증 링크는 다른 사람과 공유하지 마세요.<br>QR은 본인 인증 또는 수당 지급 증빙이 아닙니다.</small></main></html>''','text/html; charset=utf-8')
  role=self.auth()
  if not role:return self.send(401,{'error':'직원 로그인이 필요합니다.'})
  if path=='/api/events':
   with db() as c:events=[dict(p) for p in c.execute('SELECT * FROM events ORDER BY created DESC')]
   return self.send(200,{'events':events,'role':role,'cards':CARDS,'ui_version':3})
  e=self.event()
  if path=='/api/state':return self.send(200,state(e))
  if path=='/api/latest':
   d=self.query().get('desk',['all'])[0]
   with db() as c:
    p=c.execute('SELECT no,seq FROM scans WHERE event=? AND desk=?',(e,d)).fetchone()
    person=c.execute('SELECT * FROM people WHERE event=? AND no=?',(e,p['no'])).fetchone() if p else None
   return self.send(200,{'no':p['no'],'seq':p['seq'],'person':public(person)} if p and person else {})
  if path in ('/api/export','/api/issue','/api/qrzip'):
   if role!='admin':return self.send(403,{'error':'관리자 권한이 필요합니다.'})
   if path=='/api/qrzip':
    with db() as c:people=list(c.execute('SELECT no,token FROM people WHERE event=? ORDER BY no',(e,)))
    b=io.BytesIO()
    with zipfile.ZipFile(b,'w',zipfile.ZIP_DEFLATED) as z:
     for i,p in enumerate(people,1):z.writestr(f'{i:04d}.png',qr(p['token']))
     z.writestr('readme.txt','QR images are in the same order as the issue workbook. Do not publish them.')
    return self.send(200,b.getvalue(),'application/zip',{'Content-Disposition':'attachment; filename="personal_qr.zip"'})
   actual=self.query().get('actual',['0'])[0]=='1';issue=path=='/api/issue';fname='qr_issue.xlsx' if issue else 'actual_attendance.xlsx' if actual else 'attendance_all.xlsx'
   return self.send(200,workbook(e,actual,issue,self.base_url()),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',{'Content-Disposition':f'attachment; filename="{fname}"'})
  return self.send(404,{'error':'페이지를 찾을 수 없습니다.'})
 def do_POST(self):
  try:self.post()
  except (ValueError,TypeError,KeyError,zipfile.BadZipFile) as e:self.send(400,{'error':str(e) if isinstance(e,ValueError) else '입력 내용을 확인하세요.'})
  except (BrokenPipeError,ConnectionResetError):pass
  except Exception as e:print('POST error',type(e).__name__,flush=True);self.send(500,{'error':'서버 처리 오류'})
 def post(self):
  path=urlsplit(self.path).path;origin=self.headers.get('Origin')
  if origin and origin!=self.base_url():return self.send(403,{'error':'허용되지 않은 요청입니다.'})
  if path=='/api/login':
   ip=self.headers.get('CF-Connecting-IP') or self.client_address[0];t=time.monotonic()
   with LOCK:
    failures=[x for x in LIMIT.get(ip,[]) if t-x<300];LIMIT[ip]=failures
    if len(failures)>=12:return self.send(429,{'error':'로그인 시도가 많습니다. 5분 후 다시 시도하세요.'})
    data=json.loads(self.getbody(2048));pw=data.get('pin','');role='admin' if eq(pw,ADMIN) else 'staff' if eq(pw,STAFF) else ''
    if not role:failures.append(t)
   if not role:return self.send(403,{'error':'접속 암호가 올바르지 않습니다.'})
   sid=session(role);return self.send(200,{'ok':True,'role':role},headers={'Set-Cookie':f'qr_session={sid}; HttpOnly; SameSite=Strict; Path=/; Max-Age=28800'+('' if LOCAL else '; Secure')})
  role=self.auth()
  if not role:return self.send(401,{'error':'직원 로그인이 필요합니다.'})
  if path=='/api/logout':
   with db(True) as c:c.execute('DELETE FROM sessions WHERE id=?',(session_hash(self.cookie()),))
   return self.send(200,{'ok':True},headers={'Set-Cookie':'qr_session=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0'+('' if LOCAL else '; Secure')})
  if path=='/api/import':
   if role!='admin':return self.send(403,{'error':'관리자 권한이 필요합니다.'})
   name=self.query().get('name',[''])[0].strip()
   if not name or len(name)>100:raise ValueError('회의명을 입력하세요.')
   rows=import_rows(self.getbody(5*1024*1024));e=secrets.token_hex(12)
   with db(True) as c:
    c.execute('INSERT INTO events VALUES (?,?,?)',(e,name,now()))
    for r in rows:add(c,e,*r)
   return self.send(200,{'id':e,'count':len(rows)})
  e=self.event()
  if path in ('/api/decode','/api/lookup'):
   if path=='/api/decode':
    raw=self.getbody(8*1024*1024)
    if not DECODES.acquire(False):return self.send(503,{'error':'다른 QR을 처리 중입니다. 다시 시도하세요.'})
    try:token=decode(raw)
    finally:DECODES.release()
    desk=self.query().get('desk',['all'])[0]
   else:
    data=json.loads(self.getbody(4096));token=str(data.get('token','')).strip().upper();desk=str(data.get('desk','all'))
   if desk!='all' and not re.fullmatch(r'\d{2,3}',desk):desk='all'
   with db(True) as c:
    p=c.execute('SELECT * FROM people WHERE event=? AND token=?'+(' FOR UPDATE' if DSN else ''),(e,token)).fetchone()
    result=checkin(c,e,p,'QR',desk) if p else None
   return self.send(200,result) if result else self.send(422,{'error':'이 회의에서 발급한 QR이 아니거나 인식하지 못했습니다. QR 전체를 선명하게 담아 다시 시도하세요.'})
  if path=='/api/checkin':
   data=json.loads(self.getbody(4096));no=str(data.get('no',''))
   with db(True) as c:
    p=c.execute('SELECT * FROM people WHERE event=? AND no=?'+(' FOR UPDATE' if DSN else ''),(e,no)).fetchone()
    result=checkin(c,e,p,'수기','all') if p else None
   return self.send(200,result) if result else self.send(404,{'error':'참석자를 찾을 수 없습니다.'})
  if path=='/api/save':return self.send(410,{'error':'이전 접수 기능입니다. 홈페이지를 새로고침해 주세요.'})
  return self.send(404,{'error':'기능을 찾을 수 없습니다.'})
if __name__=='__main__':
 init();cv2.setNumThreads(1);port=int(os.environ.get('PORT','10000'));print(f'QR web listening on {port}',flush=True);ThreadingHTTPServer(('0.0.0.0',port),Handler).serve_forever()
