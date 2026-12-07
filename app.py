from collections import Counter
import os, sqlite3, secrets, hashlib, hmac, html, csv, io, datetime, smtplib, tempfile, json, zipfile, threading, time, shutil, math
from email.message import EmailMessage
from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.sessions import SessionMiddleware
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from server_config import DATA, DATABASE_PATH, SESSION_SECRET, HTTPS_ONLY

STATIC = Path(__file__).resolve().parent / 'static'
app = FastAPI()
app.add_middleware(SessionMiddleware, secret_key=SESSION_SECRET, https_only=HTTPS_ONLY, same_site='lax')
app.mount('/static',StaticFiles(directory=STATIC),name='static')
@app.exception_handler(HTTPException)
async def friendly_http_error(r:Request,exc:HTTPException):
 message=html.escape(str(exc.detail or 'تعذر تنفيذ الطلب'))
 if exc.status_code==400 and r.method=='POST':
  try:
   form=await r.form(); draft={k:str(v) for k,v in form.multi_items() if k!='csrf' and 'password' not in k.lower() and not hasattr(v,'filename')}
  except Exception:draft={}
  payload=json.dumps(draft,ensure_ascii=False).replace('<','\\u003c')
  return HTMLResponse(f'''<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8"><script>sessionStorage.setItem('legal-form-draft',JSON.stringify({payload}));sessionStorage.setItem('legal-form-error',{json.dumps(str(exc.detail or 'تحقق من البيانات'),ensure_ascii=False)});history.back()</script><body>إعادة النموذج مع رسائل التحقق…</body></html>''',status_code=exc.status_code)
 status='البيانات تحتاج مراجعة' if exc.status_code==400 else ('لا تملك صلاحية الوصول' if exc.status_code in (401,403) else 'تعذر فتح الصفحة')
 return HTMLResponse(f'''<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{status}</title><style>body{{font:16px Tahoma,Arial;background:#f3f7f6;color:#18362f;margin:0;padding:8vh 16px}}main{{max-width:620px;margin:auto;background:white;border:1px solid #dce7e3;border-radius:16px;padding:28px;box-shadow:0 8px 28px #123b2010}}h1{{font-size:22px}}.error{{background:#fff4f2;border:1px solid #f2d3cf;color:#9b302e;border-radius:10px;padding:14px}}button,a{{display:inline-block;margin-top:18px;background:#087653;color:#fff;border:0;border-radius:8px;padding:11px 16px;text-decoration:none;font:inherit;cursor:pointer}}</style><main><h1>{status}</h1><div class="error">{message}</div><button onclick="history.back()">العودة للنموذج</button> <a href="/">لوحة التحكم</a></main></html>''',status_code=exc.status_code)
sections={'cases':'القضايا','hearings':'الجلسات','judgments':'الأحكام','deadlines':'المدد النظامية','requests':'طلب خدمة تقاضي','memos':'المذكرات والاعتمادات','settlements':'التسوية والصلح','execution':'التنفيذ والتحصيل','archive':'الأرشيف الإلكتروني'}
roles={'admin':'مسؤول النظام','director':'مدير إدارة الشؤون القانونية','manager':'مدير قسم القضايا','specialist':'الموظف المختص','dept_manager':'المدير الثاني','department':'موظف الإدارة المعنية','finance':'موظف المالية'}
def db():
 c=sqlite3.connect(DATABASE_PATH, timeout=15); c.row_factory=sqlite3.Row; return c
def hashpw(p,s=None):
 s=s or secrets.token_hex(16); return s+'$'+hashlib.pbkdf2_hmac('sha256',p.encode(),s.encode(),600000).hex()
with db() as c:
 c.executescript('''CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT, department TEXT, email TEXT); CREATE TABLE IF NOT EXISTS records(id INTEGER PRIMARY KEY, section TEXT, title TEXT, case_no TEXT, category TEXT, status TEXT, due TEXT, amount REAL, owner TEXT, department TEXT, notes TEXT, created TEXT, creator TEXT); CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, actor TEXT, action TEXT, stamp TEXT);''')
 # Idempotent, additive migrations: older releases had only a subset of the
 # workflow tables. Keep every existing row and add the schema expected by the app.
 c.executescript('''
 CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT);
 CREATE TABLE IF NOT EXISTS departments(name TEXT PRIMARY KEY,active INTEGER NOT NULL DEFAULT 1);
 CREATE TABLE IF NOT EXISTS department_contacts(id INTEGER PRIMARY KEY,department TEXT NOT NULL,name TEXT NOT NULL,email TEXT NOT NULL,active INTEGER NOT NULL DEFAULT 1);
 CREATE TABLE IF NOT EXISTS attachments(id INTEGER PRIMARY KEY,record_id INTEGER NOT NULL,filename TEXT NOT NULL,stored TEXT NOT NULL);
 CREATE TABLE IF NOT EXISTS approval_history(id INTEGER PRIMARY KEY,record_id INTEGER NOT NULL,actor TEXT,action TEXT,note TEXT,stamp TEXT,recipient TEXT);
 CREATE TABLE IF NOT EXISTS payments(id INTEGER PRIMARY KEY,record_id INTEGER NOT NULL,amount REAL,reference TEXT,stamp TEXT,actor TEXT);
 CREATE TABLE IF NOT EXISTS permissions(username TEXT,section TEXT,action TEXT,enabled INTEGER,PRIMARY KEY(username,section,action));
 CREATE TABLE IF NOT EXISTS feedback(id INTEGER PRIMARY KEY,actor TEXT,section TEXT,kind TEXT,note TEXT,rating INTEGER,status TEXT,subject TEXT,priority TEXT,stamp TEXT,reply TEXT);
 CREATE TABLE IF NOT EXISTS notifications(id INTEGER PRIMARY KEY,recipient TEXT NOT NULL,title TEXT NOT NULL,body TEXT NOT NULL,href TEXT NOT NULL DEFAULT '/',created TEXT NOT NULL,read_at TEXT);
 CREATE TABLE IF NOT EXISTS hearing_weekly_alerts(username TEXT NOT NULL,week_key TEXT NOT NULL,PRIMARY KEY(username,week_key));
 ''')
 for name,decl in {'name':'TEXT','active':'INTEGER NOT NULL DEFAULT 1'}.items():
  if name not in [x[1] for x in c.execute('PRAGMA table_info(departments)')]:c.execute(f'ALTER TABLE departments ADD COLUMN {name} {decl}')
 for name,decl in {'department':'TEXT','name':'TEXT','email':'TEXT','active':'INTEGER NOT NULL DEFAULT 1'}.items():
  if name not in [x[1] for x in c.execute('PRAGMA table_info(department_contacts)')]:c.execute(f'ALTER TABLE department_contacts ADD COLUMN {name} {decl}')
 user_columns={'active':'INTEGER NOT NULL DEFAULT 1','full_name':"TEXT NOT NULL DEFAULT ''",'job_title':"TEXT NOT NULL DEFAULT ''",'manager_username':"TEXT NOT NULL DEFAULT ''",'employee_no':"TEXT NOT NULL DEFAULT ''"}
 for name,decl in user_columns.items():
  if name not in [x[1] for x in c.execute('PRAGMA table_info(users)')]:c.execute(f'ALTER TABLE users ADD COLUMN {name} {decl}')
 record_columns={
  'court':'TEXT','subcourt':'TEXT','circuit':'TEXT','claim':'REAL','award':'REAL','saving':'REAL','finality':'TEXT','finality_reason':'TEXT','parent_id':'INTEGER','deleted':'INTEGER NOT NULL DEFAULT 0','contact':'TEXT','requirements':'TEXT','received':'REAL','debtor':'TEXT','hearing_time':'TEXT','hearing_link':'TEXT','hearing_mode':'TEXT','hearing_place':'TEXT','hearing_type':'TEXT','requirements_due':'TEXT','party_role':'TEXT','region':'TEXT','city':'TEXT','contact_snapshot':'TEXT','department_snapshot':'TEXT','amount_unknown':'INTEGER NOT NULL DEFAULT 0','financial_obligation':'INTEGER NOT NULL DEFAULT 0','exec_direction':'TEXT','exec_source':'TEXT','exec_reference':'TEXT','instrument_type':'TEXT','judgment_date':'TEXT','execution_court':'TEXT','judgment_text':'TEXT','objection_deadline':'TEXT','legal_opinion':'TEXT','recommendation':'TEXT','manager_notes':'TEXT','manager_username':'TEXT','other_requests':'TEXT','employee_no':'TEXT','employee_status':'TEXT','eos_amount':'REAL','exec_kind':'TEXT','debtor_type':'TEXT','debtor_identifier':'TEXT','collection_reason':'TEXT','remaining_due':'TEXT','other_party':'TEXT','category_other':'TEXT','opponent_name':'TEXT','identity_no':'TEXT','relationship':'TEXT','relationship_other':'TEXT','serial_no':'INTEGER','collection_reason_other':'TEXT','action_details':'TEXT'
 }
 for name,decl in record_columns.items():
  if name not in [x[1] for x in c.execute('PRAGMA table_info(records)')]:c.execute(f'ALTER TABLE records ADD COLUMN {name} {decl}')
 rows_without_serial=c.execute('SELECT id FROM records WHERE serial_no IS NULL ORDER BY id').fetchall()
 next_serial=(c.execute('SELECT COALESCE(MAX(serial_no),0)+1 FROM records').fetchone()[0] or 1)
 for old_row in rows_without_serial:
  c.execute('UPDATE records SET serial_no=? WHERE id=?',(next_serial,old_row['id']));next_serial+=1
 c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_records_serial_no ON records(serial_no)')
 c.execute("CREATE TRIGGER IF NOT EXISTS assign_record_serial AFTER INSERT ON records WHEN NEW.serial_no IS NULL BEGIN UPDATE records SET serial_no=(SELECT COALESCE(MAX(serial_no),0)+1 FROM records WHERE id<>NEW.id) WHERE id=NEW.id; END")
 c.execute("UPDATE records SET status=REPLACE(status,'قيد متابعة الوكيل','قيد متابعة الموظف المختص') WHERE status LIKE '%قيد متابعة الوكيل%'")
 c.execute("UPDATE records SET owner=REPLACE(owner,'الموظف المختص','الموظف المختص') WHERE owner LIKE '%الموظف المختص%'")
 audit_columns={'entity':'TEXT','before_value':'TEXT','after_value':'TEXT','reason':'TEXT'}
 if 'recipient' not in [x[1] for x in c.execute('PRAGMA table_info(approval_history)')]:c.execute('ALTER TABLE approval_history ADD COLUMN recipient TEXT')
 for name,decl in audit_columns.items():
  if name not in [x[1] for x in c.execute('PRAGMA table_info(audit)')]:c.execute(f'ALTER TABLE audit ADD COLUMN {name} {decl}')
 # Seed department lookup options from existing users and case/request records.
 c.execute("INSERT OR IGNORE INTO departments(name,active) SELECT DISTINCT department,1 FROM users WHERE COALESCE(department,'')!=''")
 c.execute("INSERT OR IGNORE INTO departments(name,active) SELECT DISTINCT department,1 FROM records WHERE COALESCE(department,'')!=''")
 c.execute("UPDATE users SET full_name=username WHERE COALESCE(full_name,'')=''")
 # Rebuild the contact lookup from stored snapshots when restoring a database
 # created before department_contacts existed; snapshots remain untouched.
 for row in c.execute("SELECT DISTINCT department,contact_snapshot FROM records WHERE COALESCE(contact_snapshot,'')!=''").fetchall():
  snapshot=str(row['contact_snapshot']);name,email=(snapshot.rsplit(' | ',1)+[''])[:2] if ' | ' in snapshot else (snapshot,'')
  if row['department'] and name and '@' in email:c.execute('INSERT OR IGNORE INTO department_contacts(department,name,email,active) VALUES(?,?,?,1)',(row['department'],name,email))
def e(x):return html.escape(str(x if x is not None else ''),quote=True)
def numeric_amount(value):
 if value is None:return 0.0
 raw=str(value).strip().translate(str.maketrans('٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬−','01234567890123456789.,-'))
 raw=raw.replace('ر.س','').replace('ريال','').replace('٬','').replace(',','').strip()
 try:
  amount=float(raw or 0)
  return amount if math.isfinite(amount) else 0.0
 except (TypeError,ValueError):return 0.0
def format_money(value):
 return f"{numeric_amount(value):,.0f} ريال سعودي"
def case_status(value):
 return {'جديد':'قضية جديدة','قيد العمل':'القضية قيد المداولة','قضية قيد المداولة':'القضية قيد المداولة','قفل باب المرافعة':'تم قفل باب المرافعة','تم صدور حكم ابتدائي':'تم صدور حكم ابتدائي','تم صدور حكم نهائي':'تم صدور حكم نهائي','بانتظار الإدارة المختصة':'معلق لدى الإدارة المختصة','بانتظار مدير القسم':'معلق لدى مدير القسم','بانتظار مدير الإدارة':'معلق لدى مدير إدارة الشؤون القانونية','بانتظار الإدارة المختصة':'معلق لدى الإدارة المختصة','معاد للتعديل':'معاد لاستكمال الإجراءات','معاد للاستكمال':'معاد لاستكمال الإجراءات','مطلوب إعداد مذكرة الاستئناف':'معلق لدى الموظف المختص لإعداد مذكرة الاستئناف','بانتظار استلام الإدارة':'تم صدور حكم نهائي'}.get(value,value)

def user(r):
 with db() as c: return c.execute('SELECT * FROM users WHERE username=? AND COALESCE(active,1)=1',(r.session.get('user',''),)).fetchone()
def finance_actor(u):
 return bool(u and (u['role']=='finance' or (u['role']=='department' and 'مال' in str(u['department'] or ''))))
def csrf(r):
 if 'csrf' not in r.session:r.session['csrf']=secrets.token_hex(24)
 return r.session['csrf']
def check(r,f):
 if not hmac.compare_digest(str(f.get('csrf','')),csrf(r)):raise HTTPException(403)
def audit(c,u,a,entity='',before=None,after=None,reason=''):
 enc=lambda value:json.dumps(value,ensure_ascii=False,default=str) if value is not None else None
 c.execute('INSERT INTO audit(actor,action,stamp,entity,before_value,after_value,reason) VALUES(?,?,?,?,?,?,?)',(u,a,datetime.datetime.now().isoformat(timespec='seconds'),entity,enc(before),enc(after),reason))
def setting(key, default=''):
 with db() as c:
  row=c.execute('SELECT value FROM settings WHERE key=?',(key,)).fetchone()
 return row['value'] if row else default
def send_email(to, subject, body):
 """Send only when a complete SMTP configuration is present; failures are audited, not fatal to a workflow."""
 host=os.getenv('SMTP_HOST'); username=os.getenv('SMTP_USER'); password=os.getenv('SMTP_PASSWORD'); sender=os.getenv('SMTP_SENDER') or username
 if not (host and username and password and sender and to):return False
 try:
  msg=EmailMessage();msg['Subject']=subject;msg['From']=sender;msg['To']=to;msg.set_content(body)
  with smtplib.SMTP(host,int(os.getenv('SMTP_PORT') or '587'),timeout=15) as server:
   server.starttls();server.login(username,password);server.send_message(msg)
  return True
 except Exception:
  return False
def visible(u):
 if finance_actor(u):return "section IN ('execution','settlements') AND status IN ('بانتظار المالية','مكتمل','قيد التنفيذ')",[]
 if u['role']=='department':return "(section='requests' AND creator=? AND department=?) OR (section IN ('settlements','execution') AND department=?) OR (section='cases' AND department=? AND (contact IN (SELECT id FROM department_contacts WHERE email=? AND active=1) OR (?!='' AND contact_snapshot LIKE ?)))",[u['username'],u['department'],u['department'],u['department'],u['email'] or '',u['email'] or '',('%'+str(u['email'] or '')+'%')]
 if u['role']=='finance':return "section IN ('execution','settlements') AND status IN ('بانتظار المالية','مكتمل','قيد التنفيذ')",[]
 if u['role']=='dept_manager':return "(section='requests' AND (creator=? OR creator IN (SELECT username FROM users WHERE manager_username=?))) OR (section='cases' AND department=? AND (contact IN (SELECT id FROM department_contacts WHERE email=? AND active=1) OR (?!='' AND contact_snapshot LIKE ?)))",[u['username'],u['username'],u['department'],u['email'] or '',u['email'] or '',('%'+str(u['email'] or '')+'%')]
 if u['role']=='specialist':return "section!='risks' AND (owner=? OR creator=? OR section='requests')",[u['username'],u['username']]
 return "section!='risks'",[]
def rows(u,s=None):
 w,p=visible(u)
 with db() as c:return [x for x in c.execute('SELECT * FROM records WHERE COALESCE(deleted,0)=0 AND ('+w+')'+(' AND section=?' if s else '')+' ORDER BY id DESC',p+([s] if s else [])).fetchall() if permitted(u,x['section'],'view')]

def page(r,title,body,u=None):
 icons={'cases':'⚖','hearings':'▦','judgments':'⚒','deadlines':'⌛','requests':'▤','memos':'▧','settlements':'◇','execution':'⇢','archive':'▣'}
 route=r.url.path
 links=[]
 if u:
  links.append(('<a href="/" class="'+('active' if route=='/' else '')+'"><span class="navicon">⌂</span>لوحة التحكم</a>',''))
  links.append(('<div class="navgroup">إدارة القضايا</div>',''))
  visible_sections=sections.items() if u['role'] not in ('department','finance','dept_manager') else ([('requests',sections['requests']),('settlements',sections['settlements']),('execution',sections['execution']),('cases',sections['cases'])] if u['role']=='department' else ([('requests',sections['requests']),('cases',sections['cases'])] if u['role']=='dept_manager' else [('settlements',sections['settlements']),('execution',sections['execution'])]))
  for k,v in visible_sections:
   if k=='deadlines':continue
   if permitted(u,k,'view'):
    links.append((f'<a href="/s/{k}" class="{"active" if route=="/s/"+k else ""}"><span class="navicon">{icons.get(k,"◈")}</span>{e(v)}</a>',''))
  links.append(('<div class="navgroup">المساندة والرقابة</div>',''))
  if u['role']=='admin':
   links.extend([('<a href="/reports" class="'+('active' if route=='/reports' else '')+'"><span class="navicon">▥</span>التقارير والإحصائيات</a>',''),('<a href="/users" class="'+('active' if route=='/users' else '')+'"><span class="navicon">♙</span>المستخدمون</a>',''),('<a href="/permissions" class="'+('active' if route=='/permissions' else '')+'"><span class="navicon">⛨</span>الصلاحيات</a>',''),('<a href="/audit" class="'+('active' if route=='/audit' else '')+'"><span class="navicon">≣</span>سجل التدقيق</a>',''),('<a href="/data-management" class="'+('active' if route=='/data-management' else '')+'"><span class="navicon">⤓</span>النسخ الاحتياطي</a>',''),('<a href="/settings" class="'+('active' if route=='/settings' else '')+'"><span class="navicon">⚙</span>الإعدادات</a>','')])
  links.append(('<div class="nav-bottom"><a href="/logout"><span class="navicon">⇥</span>تسجيل الخروج</a></div>',''))
 sidebar='<aside>'+''.join(x[0] for x in links)+'</aside>' if u else ''
 brand='<header class="topbar"><div class="top-brand"><span class="brand-mark" aria-hidden="true">⚖</span><div class="brand">شركة المثال التجريبية<small>نظام إدارة القضايا · نسخة استعراض</small></div></div>'+(f'<div class="top-title">نظام إدارة القضايا</div><div class="top-tools"><span class="role">{e(u["job_title"] or roles.get(u["role"]))} | {e(u["username"])}</span><a href="/notifications" title="الإشعارات">◷</a><a href="/profile" title="إعدادات الحساب">⚙</a></div>' if u else '<div class="top-title">نظام إدارة القضايا</div>')+'</header>'
 
 return HTMLResponse(f'<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8"><meta name="robots" content="noindex,nofollow"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{e(title)} | نظام إدارة القضايا</title><link rel="stylesheet" href="/static/app.css">{brand}{sidebar}<main class="{"" if u else "anonymous"}"><div class="pagehead"><div><h1>{e(title)}</h1><div class="sub">نظام إدارة القضايا <span aria-hidden="true">/</span> {e(title)}</div></div></div>{body}<script src="/static/forms.js"></script></main></html>')
def token(r):return f'<input type="hidden" name="csrf" value="{csrf(r)}">'
def field(n,l,v='',typ='text'):return f'<div class="field"><label>{l}</label><input name="{n}" type="{typ}" value="{e(v)}" step="any"></div>'
def select(n,l,opts):return f'<div class="field"><label>{l}</label><select name="{n}">'+''.join(f'<option value="{e(k)}">{e(v)}</option>' for k,v in opts.items())+'</select></div>'
@app.get('/login')
def login(r:Request):return page(r,'تسجيل الدخول',f'<div class="loginbrand"><span class="login-mark" aria-hidden="true">⚖</span><p class="demo-banner">واجهة عرض تجريبية · لا تتضمن بيانات فعلية</p><h2>الشؤون القانونية</h2><p>نظام إدارة القضايا · شركة المثال التجريبية</p></div><form class="panel" method="post" style="max-width:420px;margin:auto">{token(r)}{field("username","الرقم الوظيفي")}{field("password","كلمة المرور",typ="password")}<br><br><button>دخول</button></form>')
@app.post('/login')
async def loginpost(r:Request):
 f=await r.form();check(r,f)
 with db() as c:u=c.execute('SELECT * FROM users WHERE username=? OR employee_no=?',(f.get('username'),f.get('username'))).fetchone()
 if not u or not u['active'] or not hmac.compare_digest(u['password'],hashpw(str(f.get('password','')),u['password'].split('$')[0])):return page(r,'تعذر الدخول','<a href="/login">حاول مجدداً</a>')
 r.session.clear();r.session['user']=u['username']
 with db() as c:audit(c,u['username'],'تسجيل الدخول')
 return RedirectResponse('/',303)
@app.get('/profile')
def profile(r:Request):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 return page(r,'إعدادات الحساب',f'<form class="panel" method="post" action="/profile/password">{token(r)}<h2>تغيير كلمة المرور</h2>{field("current_password","كلمة المرور الحالية",typ="password")}{field("new_password","كلمة المرور الجديدة (٣ أحرف على الأقل)",typ="password")}{field("confirm_password","تأكيد كلمة المرور",typ="password")}<button>حفظ كلمة المرور</button></form>',u)
@app.post('/profile/password')
async def profile_password(r:Request):
 u=user(r);f=await r.form();check(r,f)
 if not u:raise HTTPException(403)
 old=str(f.get('current_password',''));new=str(f.get('new_password',''))
 if not hmac.compare_digest(u['password'],hashpw(old,u['password'].split('$')[0])):raise HTTPException(400,'كلمة المرور الحالية غير صحيحة')
 if len(new)<3 or new!=str(f.get('confirm_password','')):raise HTTPException(400,'تأكد من كلمة المرور الجديدة وتأكيدها (٣ أحرف على الأقل)')
 with db() as c:c.execute('UPDATE users SET password=? WHERE username=?',(hashpw(new),u['username']));audit(c,u['username'],'تغيير كلمة المرور من إعدادات الحساب')
 return RedirectResponse('/profile',303)
@app.get('/notifications')
def notifications_page(r:Request):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 with db() as c:items=c.execute('SELECT * FROM notifications WHERE recipient=? ORDER BY id DESC LIMIT 100',(u['username'],)).fetchall();c.execute('UPDATE notifications SET read_at=? WHERE recipient=? AND read_at IS NULL',(datetime.datetime.now().isoformat(timespec='seconds'),u['username']))
 body='<div class="card"><h2>الإشعارات داخل النظام</h2><div class="scroll"><table><thead><tr><th>التاريخ</th><th>الإشعار</th><th>التفاصيل</th><th></th></tr></thead><tbody>'+''.join(f'<tr><td>{e(x["created"])}</td><td>{e(x["title"])}</td><td>{e(x["body"])}</td><td><a href="{e(x["href"])}">فتح</a></td></tr>' for x in items)+'</tbody></table></div>'+('<div class="empty-state">لا توجد إشعارات حاليًا</div>' if not items else '')+'</div>'
 return page(r,'الإشعارات',body,u)
@app.get('/logout')
def logout(r:Request):r.session.clear();return RedirectResponse('/login',303)
@app.get('/')
def home(r:Request):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 rr=rows(u); today=datetime.date.today().isoformat()
 cases=[x for x in rr if x['section']=='cases']; hearings=[x for x in rr if x['section']=='hearings']; deadlines=[x for x in rr if x['section']=='deadlines']; requests=[x for x in rr if x['section']=='requests']; memos=[x for x in rr if x['section']=='memos']
 if u['role'] in ('department','dept_manager'):
  pending_contact=[x for x in cases if x['status']=='بانتظار الإدارة المختصة']
  docs_due=[x for x in pending_contact if x['requirements_due']]
  approvals=[]
  with db() as c:
   for case in cases:
    j=c.execute("SELECT id,title,status FROM records WHERE section='judgments' AND parent_id=? ORDER BY id DESC LIMIT 1",(case['id'],)).fetchone()
    if j and j['status'] in ('بانتظار مدير القسم','بانتظار مدير الإدارة'):
     approvals.append((case,j))
  pending_html=''.join(f'<a class="feedrow" href="/record/{x["id"]}"><span class="status amber">معلق</span><span><b>{e(x["case_no"] or x["title"])}</b><small>{e(x["title"])}</small></span><small>آخر موعد: {e(x["requirements_due"] or "غير محدد")}</small></a>' for x in pending_contact) or '<div class="empty-state">لا توجد قضايا معلقة لدى ضابط الاتصال</div>'
  approvals_html=''.join(f'<a class="feedrow" href="/record/{c["id"]}"><span class="status blue">{e(j["status"])}</span><span><b>{e(c["case_no"] or c["title"])}</b><small>{e(j["title"])}</small></span></a>' for c,j in approvals) or '<div class="empty-state">لا توجد أحكام بانتظار الاعتماد ضمن القضايا المرتبطة بك</div>'
  latest=[]
  with db() as c:latest=c.execute('SELECT title,body,href,created FROM notifications WHERE recipient=? AND read_at IS NULL ORDER BY id DESC LIMIT 5',(u['username'],)).fetchall()
  alerts_html=''.join(f'<a class="feedrow" href="{e(n["href"])}"><span class="status blue">جديد</span><span><b>{e(n["title"])}</b><small>{e(n["body"])}</small></span><small>{e(n["created"])}</small></a>' for n in latest) or '<div class="empty-state">لا توجد إشعارات جديدة</div>'
  due_html=''.join(f'<a class="feedrow" href="/record/{x["id"]}"><span class="status amber">{e(x["requirements_due"])}</span><span><b>{e(x["case_no"] or x["title"])}</b><small>آخر موعد لاستلام المستندات</small></span></a>' for x in sorted(docs_due,key=lambda z:z['requirements_due'])[:5]) or '<div class="empty-state">لا توجد مواعيد قريبة لاستلام المستندات</div>'
  body=f'<div class="hero"><div><h2>مرحباً بك يا {e(u["full_name"] or u["username"])} في نظام القضايا بإدارة الشؤون القانونية</h2></div><div class="hero-mark">⚖</div></div><div class="kpi-grid dashboard-kpis"><a class="kpi amber" style="text-decoration:none;color:inherit" href="/s/cases?docs_due=1"><div class="kpi-label">الطلبات المعلقة</div><div class="num">{len(pending_contact)}</div><div class="kpi-meta">قضايا بانتظار تزويد المستندات اللازمة</div></a><a class="kpi blue" style="text-decoration:none;color:inherit" href="#approval-tracking"><div class="kpi-label">اعتمادات الأحكام</div><div class="num">{len(approvals)}</div><div class="kpi-meta">متابعة حالة الأحكام المرتبطة بالقضايا</div></a></div><div class="dashboard-lower"><div class="card"><h2>الطلبات المعلقة</h2>{pending_html}<a class="more-link" href="/s/cases?docs_due=1">عرض جميع الطلبات المعلقة ←</a></div><div class="card" id="approval-tracking"><h2>اعتمادات الأحكام</h2>{approvals_html}</div><div class="card"><h2>المدد التي تتطلب متابعة</h2>{due_html}<a class="more-link" href="/s/cases?req_due=1">عرض مواعيد المستندات ←</a></div><div class="card"><h2>أحدث التنبيهات والإشعارات</h2>{alerts_html}<a class="more-link" href="/notifications">عرض جميع الإشعارات ←</a></div></div><style>.dashboard-kpis{{grid-template-columns:repeat(2,minmax(0,1fr))}}.dashboard-lower{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}}@media(max-width:760px){{.dashboard-kpis,.dashboard-lower{{grid-template-columns:1fr}}}}</style>'
  return page(r,'لوحة التحكم',body,u)
 pending=[x for x in rr if x['due'] and x['status'] not in ('مكتمل','مغلق','معتمد','مرفوض','تم تزويد المتطلبات')]; pending.sort(key=lambda x:x['due'])
 month=datetime.date.today().strftime('%Y-%m'); month_cases=[x for x in cases if (x['created'] or '')[:7]==month]
 active_cases=[x for x in cases if x['status'] not in ('تم صدور حكم ابتدائي','تم صدور حكم نهائي','مغلق','مكتمل')]; ended_cases=[x for x in cases if x['status'] in ('تم صدور حكم نهائي','مغلق','مكتمل')]; partial_cases=[x for x in cases if x['status']=='تم صدور حكم ابتدائي']
 with db() as c:
  approved_initial_ids={z['parent_id'] for z in c.execute("SELECT parent_id FROM records WHERE section='judgments' AND finality='ابتدائي' AND status='معتمد' AND parent_id IS NOT NULL").fetchall()}
 # Include every outstanding deadline tied to a fully approved initial judgment;
 # the panel is a work queue, not only a seven-day warning list.
 followup_deadlines=[x for x in deadlines if x['parent_id'] in approved_initial_ids and 'آخر موعد للاعتراض على الحكم الابتدائي' in str(x['title'] or '') and x['due'] and x['status'] not in ('مكتمل','مغلق','معتمد')]
 cards=[('القضايا النشطة',len(active_cases),'blue','/s/cases?active=1','القضايا التي ما زالت قيد الإجراء'),('القضايا منتهية جزئياً',len(partial_cases),'amber','/s/cases?partial=1','صدر فيها حكم ابتدائي'),('القضايا المنتهية',len(ended_cases),'green','/s/cases?ended=1','صدر فيها حكم نهائي معتمد'),('الجلسات القادمة',sum(1 for x in hearings if x['due'] and x['due']>=today and x['status'] not in ('مكتمل','مغلق')),'blue','/s/hearings?future=1','وفقاً للجلسات النشطة'),('مدد الاعتراض التي تتطلب متابعة',len(followup_deadlines),'red','/s/deadlines?appeal=1','جميع الأحكام الابتدائية المعتمدة ذات موعد اعتراض مفتوح'),('مذكرات بانتظار الاعتماد',sum(1 for x in memos if x['status'].startswith('بانتظار')),'green','/s/memos?active=1','وفقاً للمذكرات النشطة'),('إجمالي المطالبات للقضايا المسجلة هذا الشهر',f"{sum(numeric_amount(x['claim'] if x['claim'] not in (None,'') else x['amount']) for x in month_cases):,.0f} ر.س",'green','/s/cases?month='+month,'عن القضايا المقيدة هذا الشهر')]
 if u['role'] in ('manager','admin'):
  unassigned=[x for x in cases if x['status'] in ('جديد','بانتظار مدير القسم') and not str(x['owner'] or '').strip()]
  cards.insert(0,('قضايا جديدة بانتظار التكليف',len(unassigned),'amber','/s/cases?unassigned=1','وزّعها على الفريق أو كلّف نفسك'))
 kpis=''.join(f'<a class="kpi {tone}" href="{href}" style="text-decoration:none;color:inherit"><div class="kpi-label">{e(k)}</div><div class="num">{e(v)}</div><div class="kpi-meta">{e(meta)}</div></a>' for k,v,tone,href,meta in cards)
 cats=Counter(x['category'] or 'غير مصنف' for x in cases); palette=['#2875db','#18a586','#f09a22','#9063d8','#cf4c53']; total_cat=sum(cats.values()) or 1; cursor=0; stops=[]
 for (label,count),color in zip(cats.most_common(5),palette):
  end=cursor+count/total_cat*100;stops.append(f'{color} {cursor:.1f}% {end:.1f}%');cursor=end
 pie='conic-gradient('+','.join(stops)+')' if stops else '#e8efeb'
 category_chart=(f'<div class="pie-layout"><div class="pie" style="background:{pie}"><div><b>{len(cases)}</b><small>إجمالي القضايا</small></div></div><div class="pie-legend">'+''.join(f'<div><i style="background:{color}"></i><span>{e(label)}</span><b>{count}</b></div>' for (label,count),color in zip(cats.most_common(5),palette))+'</div></div>') if cases else '<div class="empty-state">لا توجد قضايا مسجلة</div>'
 months=[]; bymonth=Counter(str(x['created'] or '')[:7] for x in cases); claims_by_month=Counter()
 for row in cases:claims_by_month[str(row['created'] or '')[:7]]+=numeric_amount(row['claim'] if row['claim'] not in (None,'') else row['amount'])
 for back in range(5,-1,-1):
  d=datetime.date.today().replace(day=1)
  for _ in range(back):d=(d-datetime.timedelta(days=1)).replace(day=1)
  key=d.strftime('%Y-%m');months.append((d.strftime('%m/%y'),bymonth.get(key,0),claims_by_month.get(key,0)))
 peak=max((n for _,n,_ in months),default=0) or 1
 movement=''.join(f'<div class="chartbar"><b>{n}</b><i style="height:{max(4,n/peak*95):.0f}%"></i><span>{label}</span></div>' for label,n,_ in months)
 claim_peak=max((amount for _,_,amount in months),default=0) or 1
 monthly_claim_chart=''.join(f'<a class="chartbar" href="/s/cases?month={datetime.datetime.strptime(label,"%m/%y").strftime("%Y-%m")}" title="{amount:,.0f} ريال"><b>{amount:,.0f}</b><i style="height:{max(4,amount/claim_peak*95):.0f}%"></i><span>{label}</span></a>' for label,_,amount in months)
 sessions=sorted([x for x in hearings if x['due'] and x['due']>=today and x['status'] not in ('مكتمل','مغلق')],key=lambda x:(x['due'],x['hearing_time'] or ''))[:4]
 upcoming=''.join(f'<a class="feedrow" href="/record/{x["id"]}"><span class="date-pill">{e(x["due"])}</span><span><b>{e(x["case_no"] or x["title"])}</b><small>{e(x["court"] or "جهة غير محددة")}</small></span><small>{e(x["hearing_time"] or "—")}</small></a>' for x in sessions) or '<div class="empty-state">لا توجد جلسات قادمة</div>'
 near=sorted(followup_deadlines,key=lambda x:x['due'])
 near_html=''.join(f'<a class="feedrow" href="/record/{x["id"]}"><span class="status amber">{e(x["due"])}</span><span>{e(x["case_no"] or x["title"])}</span><small>حكم ابتدائي معتمد — متابعة الموعد النظامي</small></a>' for x in near) or '<div class="empty-state">لا توجد أحكام ابتدائية معتمدة تتطلب متابعة</div>'
 notices=sorted([x for x in pending if x['due']<today],key=lambda x:x['due'])[:2]+[x for x in requests if x['status'] in ('جديد','بانتظار مدير القسم','معاد للاستكمال')][:2]
 notices=notices[:4]
 notice_html=''.join(f'<a class="feedrow" href="/record/{x["id"]}"><span class="status {"red" if x["due"] and x["due"]<today else "amber"}">{"متأخر" if x["due"] and x["due"]<today else "إجراء"}</span><span>{e(x["title"])}</span><small>{e(x["status"])}</small></a>' for x in notices) or '<div class="empty-state">لا توجد تنبيهات عاجلة</div>'
 awards=[x for x in rr if x['section']=='judgments' and x['status']=='معتمد']
 financial=f'<div class="chartbars financial-chart">'+monthly_claim_chart+'</div><div class="data-note">إجمالي مبالغ المطالبات لكل شهر خلال الفترة نفسها</div>'
 body=f'<div class="hero"><div><h2>مرحباً بك يا {e(u["full_name"] or u["username"])} في نظام القضايا بإدارة الشؤون القانونية</h2></div><div class="hero-mark">⚖</div></div><div class="kpi-grid dashboard-kpis">'+kpis+'</div>'+('<div class="section-overview"><div class="card"><h2>توزيع القضايا حسب التصنيف</h2>'+category_chart+'</div><div class="card"><h2>حركة القضايا خلال آخر 6 أشهر</h2><div class="chartbars">'+movement+'</div><div class="data-note">عدد القضايا المسجلة شهرياً</div></div><div class="card"><h2>المؤشرات المالية للقضايا — آخر 6 أشهر</h2>'+financial+'</div></div>' if u['role'] in ('admin','director','manager','specialist') else '')+'<div class="dashboard-lower"><div class="card"><h2>أحدث التنبيهات والإشعارات</h2>'+notice_html+'<a class="more-link" href="/notifications">عرض جميع الإشعارات ←</a></div>'+('<div class="card"><h2>الجلسات القادمة</h2>'+upcoming+'<a class="more-link" href="/s/hearings">عرض جدول الجلسات ←</a></div>' if u['role'] in ('admin','director','manager','specialist') else '')+'<div class="card"><h2>المدد التي تتطلب متابعة</h2>'+near_html+'<a class="more-link" href="/s/deadlines?appeal=1">عرض مدد الاعتراض ←</a></div></div>'
 body+='<style>.dashboard-kpis{grid-template-columns:repeat(4,minmax(0,1fr))}.section-overview{display:grid;grid-template-columns:1fr 1.2fr 1.2fr;gap:11px;margin-top:12px}.pie-layout{display:flex;align-items:center;justify-content:space-around;gap:12px;min-height:155px}.pie{width:142px;height:142px;border-radius:50%;display:grid;place-items:center;flex:none}.pie>div{width:78px;height:78px;border-radius:50%;background:white;display:grid;place-content:center;text-align:center}.pie>div b{font-size:22px;color:#173d33}.pie>div small{font-size:9px;color:#71827a}.pie-legend{flex:1}.pie-legend>div{display:flex;align-items:center;gap:8px;padding:7px;border-bottom:1px solid #edf1ef;font-size:11px}.pie-legend>div span{flex:1}.pie-legend i{width:10px;height:10px;border-radius:50%}.chartbars{display:flex;align-items:end;gap:11px;height:137px;padding:10px 2px 0;border-bottom:1px solid #dfe9e4}.chartbar{height:100%;flex:1;display:flex;align-items:center;justify-content:end;flex-direction:column;gap:5px;font-size:9px;color:#6f817c;text-decoration:none;min-width:0}.chartbar i{display:block;width:26px;min-height:3px;border-radius:4px 4px 0 0;background:linear-gradient(180deg,#20a272,#087653)}.chartbar b{font-size:10px;color:#274a3e;white-space:nowrap}.financial-chart .chartbar b{font-size:9px}.dashboard-lower{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:11px;margin-top:12px}.feedrow{display:flex;align-items:center;gap:8px;padding:9px 0;border-bottom:1px solid #edf1ef;text-decoration:none;color:inherit;font-size:11px}.feedrow>span:nth-child(2){flex:1}.feedrow small{display:block;color:#71827a;font-size:10px}.date-pill{background:#eaf5ef;color:#177153;padding:7px;border-radius:8px;white-space:nowrap}.financial-total{font-size:21px;color:#087653;font-weight:900;margin:8px 0}.financial-total small{font-size:11px}.financial-row{display:flex;justify-content:space-between;padding:9px 0;border-top:1px solid #e7eeea;font-size:11px}.more-link{display:inline-block;color:#087653;font-size:11px;font-weight:bold;text-decoration:none;margin-top:9px}.data-note{font-size:10px;color:#71827a}.empty-state{text-align:center;padding:22px;color:#71827a;font-size:11px}@media(max-width:1100px){.dashboard-kpis{grid-template-columns:repeat(3,minmax(0,1fr))}.section-overview{grid-template-columns:1fr 1fr}.dashboard-lower{grid-template-columns:1fr 1fr}}@media(max-width:760px){.dashboard-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}.section-overview,.dashboard-lower{grid-template-columns:1fr}}</style>'
 return page(r,'لوحة التحكم',body,u)

def table(rr,section=None):
 if not rr:return '<div class="card empty-state">لا توجد سجلات مطابقة للفلاتر الحالية</div>'
 def cell(x,k):
  if k=='exec_direction':
   label='تحصيل ودي' if x['exec_kind']=='collection' else ('تنفيذ لصالح الشركة' if x[k]=='للشركة' else ('تنفيذ ضد الشركة' if x[k]=='ضد الشركة' else x[k]))
   return f'<td>{e(label)}</td>'
  if k=='status':
   shown=x[k]
   if section=='cases':shown=case_status(x[k])
   if section=='requests':shown='معتمد' if x[k] in ('معتمد','مكتمل','الاستمرار في رفع قضية') else ('مرفوض' if x[k] in ('مرفوض','مغلق') else 'معلق')
   tone='red' if x[k] in ('مرفوض','متأخر','معاد للتعديل') else ('amber' if str(x[k]).startswith('بانتظار') or x[k]=='جديد' else ('blue' if x[k]=='قيد العمل' else ''))
   return f'<td><span class="status {tone}">{e(shown)}</span></td>'
  if k in ('amount','claim','award','saving','received') and x[k] not in (None,''):
   try:return f'<td>{e(format_money(x[k]))}</td>'
   except (TypeError,ValueError):pass
  return f'<td>{e(x[k])}</td>'
 if section=='cases':
  cols=[('serial_no','الرقم التسلسلي'),('case_no','رقم القضية'),('title','الموضوع'),('party_role','الصفة'),('status','الحالة'),('court','الجهة القضائية'),('subcourt','الدائرة'),('created','تاريخ القيد'),('owner','الموظف المختص'),('claim','مبلغ المطالبة')]
 elif section=='hearings':
  cols=[('serial_no','الرقم التسلسلي'),('case_no','رقم القضية'),('title','الموضوع'),('court','الجهة القضائية'),('subcourt','الدائرة'),('due','تاريخ الجلسة'),('hearing_time','الوقت'),('hearing_mode','طريقة الحضور'),('owner','الموظف المختص'),('status','الحالة')]
 elif section=='requests':
  cols=[('serial_no','الرقم التسلسلي'),('title','الموضوع'),('status','الحالة'),('owner','مقدم الطلب'),('created','التاريخ'),('department','الإدارة')]
 elif section=='execution':
  cols=[('exec_direction','نوع طلب التنفيذ'),('exec_source','المصدر'),('case_no','رقم القضية'),('exec_reference','رقم الحكم / السند'),('title','الموضوع'),('status','الحالة'),('amount','المبلغ'),('received','المسدّد / المحصّل')]
 elif section=='archive':
  cols=[('case_no','رقم القضية / المرجع'),('title','الإجراء المؤرشف'),('owner','الموظف المختص'),('due','التاريخ'),('amount','المبلغ')]
 else:cols=[('serial_no','الرقم التسلسلي'),('case_no','رقم القضية / المرجع'),('title','الموضوع'),('status','الحالة'),('owner','الموظف المختص'),('due','التاريخ'),('amount','المبلغ')]
 return '<div class="scroll"><table><thead><tr>'+''.join(f'<th>{label}</th>' for _,label in cols)+ '<th>الإجراء</th></tr></thead><tbody>'+''.join('<tr>'+''.join(cell(x,k) for k,_ in cols)+f'<td><a href="/record/{x["id"]}">التفاصيل ←</a></td></tr>' for x in rr)+'</tbody></table></div>'
@app.get('/s/{s}')
def section(r:Request,s:str,q:str=''):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 if s not in sections or (u['role']=='department' and s not in ('requests','settlements','cases')) or (u['role']=='dept_manager' and s not in ('requests','cases')):raise HTTPException(403)
 rr=filtered(r,u,s); b='<div class="toolbar">'
 if s=='requests' and u['role']=='department':
  b+='<a class="btn" href="/new/requests">＋ خدمة تقاضي</a><a class="btn secondary" href="/s/requests">متابعة الطلب</a><a class="btn secondary" href="/s/requests?status=معتمد">الموافقات والقرارات</a>'
 if s=='requests' and u['role']=='dept_manager':
  b+='<a class="btn secondary" href="/s/requests?status=بانتظار المدير المباشر">طلبات بانتظار موافقتي</a>'
 if s not in ('deadlines','archive') and (u['role']!='department' or s=='requests' or (s=='cases' and u['department']=='الموارد البشرية')) and permitted(u,s,'create'):b+=f'<a class="btn" href="/new/{s}">＋ {labels.get(s,"إضافة سجل")}</a>'
 b+=f'<a class="btn secondary" href="/export?section={e(s)}">تصدير Excel</a></div>'
 if s in ('cases','hearings','judgments','deadlines','requests','memos'):
  today=datetime.date.today().isoformat()
  if s=='cases':stats=[('إجمالي القضايا',len(rr)),('القضايا النشطة',sum(x['status'] not in ('تم صدور حكم ابتدائي','تم صدور حكم نهائي','مغلق','مكتمل') for x in rr)),('القضايا المنتهية',sum(x['status'] in ('تم صدور حكم نهائي','مغلق','مكتمل') for x in rr))]
  elif s=='hearings':stats=[('جميع الجلسات',len(rr)),('الجلسات القادمة',sum(bool(x['due']) and x['due']>=today and x['status'] not in ('مكتمل','مغلق') for x in rr)),('الجلسات المنتهية',sum(bool(x['due']) and x['due']<today or x['status']=='مكتمل' for x in rr))]
  elif s=='judgments':stats=[('إجمالي الأحكام',len(rr)),('ابتدائية',sum(x['finality']=='ابتدائي' for x in rr)),('نهائية',sum(x['finality']=='نهائي' for x in rr))]
  elif s=='deadlines':stats=[('إجمالي المدد',len(rr)),('مستحقة خلال 7 أيام',sum(bool(x['due']) and today<=x['due']<=(datetime.date.today()+datetime.timedelta(days=7)).isoformat() and x['status']!='مكتمل' for x in rr)),('متأخرة',sum(bool(x['due']) and x['due']<today and x['status']!='مكتمل' for x in rr))]
  elif s=='requests':stats=[('إجمالي الطلبات',len(rr)),('المعلق',sum(x['status'] not in ('معتمد','مرفوض') for x in rr)),('المنتهي',sum(x['status'] in ('معتمد','مرفوض') for x in rr))]
  else:stats=[('إجمالي المذكرات',len(rr)),('مسودات',sum(x['status'] in ('مسودة','معاد للتعديل') for x in rr)),('بانتظار الاعتماد',sum(x['status'].startswith('بانتظار') for x in rr))]
  destinations={'القضايا':{'إجمالي القضايا':'/s/cases','القضايا النشطة':'/s/cases?active=1','القضايا المنتهية':'/s/cases?ended=1'},'الجلسات':{'جميع الجلسات':'/s/hearings','الجلسات القادمة':'/s/hearings?future=1','الجلسات المنتهية':'/s/hearings?past=1'},'الأحكام':{'إجمالي الأحكام':'/s/judgments','ابتدائية':'/s/judgments?status=حكم ابتدائي','نهائية':'/s/judgments?status=حكم نهائي'}}
  links=destinations.get(sections[s],{})
  if s=='judgments':stats=[('إجمالي الأحكام',len(rr)),('ابتدائية',sum(x['finality']=='ابتدائي' for x in rr)),('نهائية',sum(x['finality']=='نهائي' for x in rr))]
  if s=='requests':links={'إجمالي الطلبات':'/s/requests','المعلق':'/s/requests?status=معلق','المنتهي':'/s/requests?status=منتهي'}
  b+='<div class="kpi-grid">'+''.join(f'<a class="kpi" style="text-decoration:none;color:inherit" href="{e(links.get(k,"/s/"+s))}"><div class="kpi-label">{e(k)}</div><div class="num">{e(v)}</div></a>' for k,v in stats)+'</div>'
 b+=filters(r,s)+'<div class="card"><h2>السجلات والنتائج</h2>'+table(rr,s)+'</div>'
 return page(r,sections[s],b,u)
@app.get('/new/{s}')
def new(r:Request,s:str,kind:str=''):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 if s not in sections or s in ('deadlines','archive') or not permitted(u,s,'create') or (u['role']=='department' and s not in ('requests','settlements','execution') and not (s=='cases' and u['department']=='الموارد البشرية')):raise HTTPException(403)
 if s=='execution':
  return page(r,'إضافة طلب تنفيذ',execution_form(r,u,kind))
 if s=='memos':return page(r,'إيداع مذكرة',memo_form(r,u))
 if s=='hearings':
  with db() as c: cases=[dict(x) for x in c.execute("SELECT id,case_no,title,court,subcourt,circuit,department,owner,category,region,city,claim,party_role,status FROM records WHERE section='cases' AND COALESCE(deleted,0)=0 ORDER BY id DESC")]
  data=json.dumps(cases,ensure_ascii=False).replace('<','\\u003c')
  options=''.join('<option value="'+e(c['case_no'])+'">'+e(c['title'])+'</option>' for c in cases)
  body=f"""<form class=\"panel\" method=\"post\" enctype=\"multipart/form-data\">{token(r)}<input type=\"hidden\" name=\"title\" value=\"جلسة قضائية\"><div class=\"grid\"><div class=\"field\"><label>ابحث برقم القضية</label><input name=\"case_no\" list=\"hearing-cases\" required autocomplete=\"off\"><datalist id=\"hearing-cases\">{options}</datalist></div>{field('due','تاريخ الجلسة القادمة','','date')}{field('hearing_time','وقت الجلسة (الساعة والدقيقة مع ص أو م)')}{select('hearing_type','نوع الجلسة',{'':'اختر النوع','مرافعة':'مرافعة','نطق بالحكم':'نطق بالحكم','سماع أقوال':'سماع أقوال','مراجعة':'مراجعة','أخرى':'أخرى'})}{select('hearing_mode','طريقة الحضور',{'حضوري':'حضوري','عن بعد':'عن بعد'})}<div class=\"field hearing-place-wrap\">{field('hearing_place','مكان الجلسة')}</div><div class=\"field hearing-link-wrap\">{field('hearing_link','رابط الجلسة (اختياري)')}</div></div><div class=\"card\" id=\"hearing-case-summary\">اختر القضية لعرض بياناتها المقفلة من النظام.</div><label>ملاحظة</label><textarea name=\"notes\" rows=\"4\"></textarea><label>المرفقات</label><input type=\"file\" name=\"files\" multiple accept=\".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg\"><br><br><button>إضافة جلسة</button></form><script>const cases={data},no=document.querySelector('[name=case_no]'),summary=document.getElementById('hearing-case-summary'),mode=document.querySelector('[name=hearing_mode]');function sync(){{const c=cases.find(x=>x.case_no===no.value);summary.textContent=c?('القضية: '+c.case_no+' | '+c.title+' | الحالة: '+(c.status||'—')+' | المحكمة: '+(c.court||'—')+' | الدائرة: '+(c.subcourt||'—')+' | رقم الدائرة: '+(c.circuit||'—')+' | الصفة: '+(c.party_role||'—')+' | المطالبة: '+(c.claim||0)+' ريال | المنطقة/المدينة: '+(c.region||'—')+' / '+(c.city||'—')+' | الإدارة: '+(c.department||'—')+' | الموظف المختص: '+(c.owner||'—')):'اختر القضية لعرض بياناتها المقفلة من النظام.'}}function modeSync(){{document.querySelector('.hearing-place-wrap').style.display=mode.value==='حضوري'?'':'none';document.querySelector('.hearing-link-wrap').style.display=mode.value==='عن بعد'?'':'none'}}no.addEventListener('input',sync);mode.addEventListener('change',modeSync);modeSync()</script>"""
  return page(r,'إضافة جلسة',body,u)
 if s=='requests':
  relation=select('relationship','طبيعة العلاقة',{'':'اختر طبيعة العلاقة','مورد':'مورد','متعهد خدمة':'متعهد خدمة','موظف':'موظف','مستأجر':'مستأجر','موجر':'موجر','أخرى':'أخرى'})
  dep=f'<div class="field"><label>الإدارة</label><input value="{e(u["department"])}" readonly></div>'
  body=f'''<form class="panel" method="post" enctype="multipart/form-data">{token(r)}<div class="grid">{field('title','الموضوع')}{relation}{field('relationship_other','تحديد طبيعة العلاقة')}{field('opponent_name','اسم الطرف الآخر')}{field('identity_no','رقم السجل التجاري / الهوية / الإقامة')}{field('amount','المبلغ (ريال سعودي)',typ='number')}{dep}</div><label>التفاصيل</label><textarea name="notes" rows="5" required></textarea><label>الطلبات</label><textarea name="other_requests" rows="4"></textarea><label>المرفقات</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"><br><br><button>إرسال الطلب</button></form><script>(()=>{{const r=document.querySelector('[name=relationship]'),o=document.querySelector('[name=relationship_other]');function f(){{o.closest('.field').style.display=r.value==='أخرى'?'':'none';o.required=r.value==='أخرى'}}r.addEventListener('change',f);f()}})()</script>'''
  return page(r,'إنشاء طلب تقاضي',body,u)
 name='إضافة '+sections[s]
 fields=f'{field("title","الموضوع")}{case_field(u,s)}{select("category","التصنيف",{x:x for x in ["عمالية","تجارية","عقارية","إدارية","تنفيذ","استدعاء","أخرى"]})}'
 fields=fields.replace('name="title"','name="title" required',1)
 if s=='cases':fields+=field('requirements_due','آخر موعد لاستلام المستندات',typ='date')
 else:fields+=field('due','التاريخ',typ='date')
 if s not in ('requests','cases'):fields+=field('amount','المبلغ بالريال',typ='number')
 if s not in ('requests','cases','memos','settlements'):fields+=owner_field(u)
 if s=='settlements':fields+='<div class="field"><label><input type="checkbox" name="amount_unknown" value="1" style="width:auto"> المبلغ غير معلوم حاليًا</label></div><div class="field"><label><input type="checkbox" name="financial_obligation" value="1" style="width:auto"> يتضمن الصلح التزامًا ماليًا يحتاج تنفيذًا من المالية</label></div>'
 fields+=department_field(u,s)
 if s=='cases':fields+=contact_fields()
 fields+=extra(s,u)
 if s=='cases':fields=fields.replace('name="case_no"','name="case_no" required',1).replace('name="contact"','name="contact" required',1)
 if s=='cases':fields+='<script>(()=>{const c=document.querySelector("[name=category]"),o=document.querySelector("[name=category_other]");function f(){o.closest(".field").style.display=c.value==="أخرى"?"":"none";o.required=c.value==="أخرى"}c.addEventListener("change",f);f()})()</script>'
 details_label='التفاصيل' if s=='requests' else 'التفاصيل'
 extra_request='<label>الطلبات الأخرى</label><textarea name="other_requests" rows="4"></textarea>' if s=='requests' else ''
 notes_required=' required' if s=='requests' else ''
 return page(r,name,f'<form class="panel" method="post" enctype="multipart/form-data">{token(r)}<div class="grid">{fields}</div><label>{details_label}</label><textarea name="notes" rows="6"{notes_required}></textarea>{extra_request}<label>المرفقات</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"><br><br><button>إرسال</button></form>',u)
@app.post('/new/{s}')
async def create(r:Request,s:str):
 u=user(r)
 if not u or s not in sections or s in ('deadlines','archive') or not permitted(u,s,'create') or (u['role']=='department' and s not in ('requests','settlements','execution') and not (s=='cases' and u['department']=='الموارد البشرية')):raise HTTPException(403)
 f=await r.form();check(r,f)
 if s!='hearings' and not str(f.get('title','')).strip() and not (s=='execution' and f.get('exec_kind')=='collection' and str(f.get('debtor','')).strip()):raise HTTPException(400,'الموضوع مطلوب')
 if s=='hearings' and (not str(f.get('case_no','')).strip() or not f.get('due') or not f.get('hearing_time') or not f.get('hearing_type')):raise HTTPException(400,'رقم القضية وتاريخ الجلسة ووقتها ونوعها مطلوبة')
 if s=='hearings' and f.get('hearing_mode')=='حضوري' and not str(f.get('hearing_place','')).strip():raise HTTPException(400,'مكان الجلسة مطلوب عند اختيار الحضور الحضوري')
 if s=='execution' and f.get('exec_kind')=='collection':
  if f.get('collection_reason')=='أخرى' and not str(f.get('collection_reason_other','')).strip():raise HTTPException(400,'حدد سبب التحصيل عند اختيار أخرى')
  if f.get('debtor_type') not in ('موظف','عميل','مورد','أخرى') or (f.get('debtor_type')=='أخرى' and not str(f.get('debtor_type_other','')).strip()) or f.get('collection_reason') not in ('مسروقات','عهدة / نقص','تلف','غرامة','سلفة','أخرى'):raise HTTPException(400,'حدد نوع المدين وسبب التحصيل')
  try:received_value=float(f.get('received') or 0)
  except ValueError:raise HTTPException(400,'المبلغ المحصل غير صحيح')
  if not str(f.get('amount','')).strip() or not str(f.get('remaining_due','')).strip():raise HTTPException(400,'المبلغ المستحق وتاريخ استحقاق المتبقي مطلوبان')
  if received_value<0 or received_value>float(f.get('amount') or 0):raise HTTPException(400,'المبلغ المحصل يجب أن يكون بين صفر والمبلغ المستحق')
 if s=='execution' and f.get('exec_kind')!='collection':
  if f.get('exec_direction') not in ('للشركة','ضد الشركة') or f.get('exec_source') not in ('حكم قضائي نهائي','عقد إيجار موحد','سند لأمر','شيك','عقد موثق','محضر صلح','أخرى'):raise HTTPException(400,'حدد اتجاه التنفيذ ومصدره')
  if f.get('exec_source')=='حكم قضائي نهائي' and not str(f.get('case_no','')).strip():raise HTTPException(400,'اختر القضية ذات الحكم النهائي')
  if f.get('exec_direction')=='ضد الشركة' and f.get('exec_source')=='حكم قضائي نهائي':
   with db() as c:final_case=c.execute("SELECT 1 FROM records ca JOIN records ju ON ju.parent_id=ca.id WHERE ca.section='cases' AND ca.case_no=? AND ju.section='judgments' AND ju.finality='نهائي' AND ju.status='معتمد' AND COALESCE(ca.deleted,0)=0",(str(f.get('case_no','')).strip(),)).fetchone()
   if not final_case:raise HTTPException(400,'لم يصدر حكم نهائي في هذه القضية بعد، ولا يمكن الاستمرار في إنشاء طلب التنفيذ')
  if f.get('exec_direction')=='ضد الشركة' and f.get('exec_source')=='حكم قضائي نهائي' and not str(f.get('case_no','')).strip():raise HTTPException(400,'ابحث برقم القضية للتنفيذ ضد الشركة')
  if f.get('exec_source')=='أخرى' and not str(f.get('exec_source_other','')).strip():raise HTTPException(400,'حدد مصدر طلب التنفيذ عند اختيار أخرى')
  if f.get('exec_source')!='حكم قضائي نهائي' and not str(f.get('exec_reference','')).strip():raise HTTPException(400,'رقم السند أو المرجع مطلوب')
 if f.get('category')=='أحوال شخصية':raise HTTPException(400,'تصنيف الأحوال الشخصية غير معتمد في هذا النظام')
 import math
 try: amount=float(f.get('amount') or 0)
 except ValueError:raise HTTPException(400,'مبلغ غير صحيح')
 if not math.isfinite(amount) or amount<0:raise HTTPException(400,'مبلغ غير صحيح')
 with db() as c:
  department=u['department'] if s=='requests' or u['role']=='department' else (str(f.get('department','')) or '')
  title=str(f.get('title') or '').strip()
  if s=='hearings':title='جلسة '+str(f.get('hearing_type',''))+' — '+str(f.get('case_no','')).strip()
  if s=='execution' and f.get('exec_kind')=='collection':title='تحصيل ودي — '+str(f.get('debtor','')).strip()
  initial='بانتظار المدير المباشر' if s=='requests' else ('بانتظار الإدارة المختصة' if s=='cases' else ('بانتظار مدير القسم' if s in ('settlements','execution','memos') else 'جديد'))
  owner=u['username'] if s in ('memos','execution','settlements') else ('' if s in ('cases','requests') else (u['username'] if u['role'] in ('specialist','department') else f.get('owner','')))
  cur=c.execute('INSERT INTO records(section,title,case_no,category,status,due,amount,owner,department,notes,created,creator,serial_no) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',(s,title,f.get('case_no','') if s!='requests' else '',f.get('category',''),initial,f.get('due','') if s!='requests' else '',float(f.get('amount') or 0),owner,department,f.get('notes',''),datetime.date.today().isoformat(),u['username'],c.execute('SELECT COALESCE(MAX(serial_no),0)+1 FROM records').fetchone()[0])); rid=cur.lastrowid; save_extra(c,rid,s,f,u);
  direct_manager=c.execute('SELECT manager_username FROM users WHERE username=?',(u['username'],)).fetchone() if s=='requests' else None
  if s=='requests' and not (direct_manager and direct_manager['manager_username']):
   initial='بانتظار مدير القسم';c.execute('UPDATE records SET status=? WHERE id=?',(initial,rid))
  if s=='memos':c.execute('UPDATE records SET owner=?,manager_notes=? WHERE id=?',(str(f.get('owner') or u['username']),str(f.get('memo_notes','')).strip(),rid))
  create_auto_deadline(c,rid,s,f,u);save_attachments(c,rid,f,u);audit(c,u['username'],'إضافة '+s+' '+title)
  if s=='cases':
   # Keep both fields used below: a contact may have an email but no matching
   # department user account, in which case the approval history names the
   # contact instead of a username.
   contact=c.execute('SELECT name,email FROM department_contacts WHERE id=? AND department=? AND active=1',(str(f.get('contact','')),department)).fetchone()
   if contact and contact['email']:
    con_row=c.execute('SELECT id FROM department_contacts WHERE id=?',(str(f.get('contact','')),)).fetchone()
    recipient=c.execute("SELECT username FROM users WHERE role IN ('department','dept_manager') AND department=? AND email=? AND active=1 ORDER BY CASE role WHEN 'department' THEN 0 ELSE 1 END LIMIT 1",(department,contact['email'])).fetchone()
    if recipient:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(recipient['username'],'قضية جديدة تتطلب مستندات','يرجى إرفاق المستندات المطلوبة للقضية '+str(f.get('case_no','')),'/record/'+str(rid),datetime.datetime.now().isoformat(timespec='seconds')))
    c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(rid,u['username'],'تم قيد قضية في النظام','',datetime.datetime.now().isoformat(timespec='seconds'),recipient['username'] if recipient else contact['name']))
    send_email(contact['email'],'مطلوب إرفاق مستندات قضية','أُسندت القضية '+str(f.get('case_no',''))+' إلى إدارتكم. يرجى الدخول إلى النظام وإرفاق المستندات المطلوبة.')
  if s=='memos':c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(rid,u['username'],'إرسال الطلب','',datetime.datetime.now().isoformat(timespec='seconds'),'مدير قسم القضايا'))
  if s=='requests':
   next_status='بانتظار المدير المباشر' if direct_manager and direct_manager['manager_username'] else 'بانتظار مدير القسم'
   recipient=direct_manager['manager_username'] if next_status=='بانتظار المدير المباشر' else 'مدير قسم القضايا'
   c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(rid,u['username'],'إرسال الطلب','',datetime.datetime.now().isoformat(timespec='seconds'),str(recipient)))
   direct=c.execute("SELECT m.email FROM users u JOIN users m ON m.username=u.manager_username WHERE u.username=? AND m.role='dept_manager' AND m.active=1",(u['username'],)).fetchone()
   if next_status=='بانتظار المدير المباشر' and direct and direct['email']:send_email(direct['email'],'طلب خدمة تقاضي بانتظار موافقتك',f'الطلب {title} من الموظف {u["full_name"] or u["username"]} بانتظار موافقتك.')
   elif next_status=='بانتظار مدير القسم':notify_role(c,'manager',department,title)
  elif s in ('settlements','execution','memos','cases'):notify_role(c,'manager',department,title)
  if s in ('settlements','execution'):
   c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(rid,u['username'],'إرسال الطلب','',datetime.datetime.now().isoformat(timespec='seconds'),'مدير قسم القضايا'))
  elif s=='hearings':
   c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(rid,u['username'],'إضافة جلسة','',datetime.datetime.now().isoformat(timespec='seconds'),owner or 'الموظف المختص'))
 return RedirectResponse('/s/'+s,303)
@app.get('/record/{i}')
def record(r:Request,i:int):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 x=next((x for x in rows(u) if x['id']==i),None)
 if not x:raise HTTPException(404)
 actions=allowed(u,x) if (permitted(u,x['section'],'update') or (x['section']=='cases' and can_add_attachments(u,x))) else []
 fields=[('serial_no','الرقم التسلسلي'),('case_no','رقم القضية / المرجع'),('party_role','الصفة'),('status','الحالة'),('owner','الموظف المختص'),('department','الإدارة'),('region','المنطقة'),('city','المدينة'),('created','تاريخ القيد'),('due','التاريخ'),('requirements_due','آخر موعد لاستلام المستندات'),('employee_no','الرقم الوظيفي'),('employee_status','حالة الموظف'),('eos_amount','مكافأة نهاية الخدمة المستحقة'),('court','الجهة القضائية'),('subcourt','الدائرة'),('circuit','رقم الدائرة'),('claim','مبلغ المطالبة'),('award','مبلغ الحكم'),('saving','فرق المطالبة والحكم'),('contact','ضابط الاتصال'),('requirements','المتطلبات'),('opponent_name','اسم الطرف الآخر'),('identity_no','رقم السجل التجاري / الهوية / الإقامة'),('relationship','طبيعة العلاقة'),('relationship_other','تحديد طبيعة العلاقة'),('amount','المبلغ'),('received','مبلغ الحكم')]
 if x['section']=='judgments':
  fields=[('serial_no','الرقم التسلسلي'),('case_no','رقم القضية'),('title','نوع الحكم'),('status','الحالة'),('finality','نوع الحكم'),('finality_reason','سبب النهائية'),('claim','مبلغ المطالبة'),('award','مبلغ الحكم'),('saving','الفرق بين المطالبة والحكم'),('judgment_date','تاريخ الحكم'),('objection_deadline','آخر موعد للاعتراض'),('judgment_text','منطوق الحكم'),('legal_opinion','الرأي القانوني'),('recommendation','التوصية للاعتراض / الاستئناف'),('owner','الموظف المختص'),('department','الإدارة المختصة')]
 if x['section']=='execution':
  fields=[('exec_direction','نوع طلب التنفيذ'),('exec_source','مصدر التنفيذ'),('case_no','رقم القضية'),('exec_reference','رقم الحكم / السند'),('instrument_type','نوع السند التنفيذي'),('judgment_date','تاريخ الحكم / السند'),('execution_court','جهة التنفيذ'),('amount','المبلغ المطلوب'),('received','المسدّد / المحصّل'),('department','الإدارة المختصة'),('owner','الموظف المختص'),('status','الحالة'),('created','تاريخ الطلب')]
  if x['exec_kind']=='collection':fields=[('debtor_type','نوع المدين'),('debtor','اسم المدين'),('debtor_identifier','الرقم الوظيفي / رقم الحساب / السجل التجاري'),('collection_reason','سبب التحصيل'),('amount','المبلغ المستحق'),('received','المبلغ المحصل'),('remaining_due','تاريخ استحقاق المبلغ المتبقي'),('department','الإدارة المعنية'),('contact','بيانات التواصل'),('status','الحالة'),('created','تاريخ الطلب')]
 if x['section'] in ('cases','hearings','judgments','deadlines','requests','memos','execution'):
  visible_fields=[(k,l) for k,l in fields if x[k] not in (None,'') and not (x['section']=='cases' and k=='amount') and not (x['section']=='requests' and k in ('case_no','due','award','received')) and not (k in ('award','amount','received','eos_amount','saving') and numeric_amount(x[k])==0)]
  with db() as c:contact_row=c.execute('SELECT name,email FROM department_contacts WHERE id=?',(str(x['contact']),)).fetchone() if str(x['contact'] or '').isdigit() else None
  contact_display=x['contact_snapshot'] or ((contact_row['name']+' — '+contact_row['email']) if contact_row else '')
  detail_cards=[]
  for k,l in visible_fields:
   value=x[k]
   if k=='contact':value=contact_display
   elif k=='subcourt' and x['court'] and x['court'] not in courts:value='—'
   elif k in ('claim','award','saving','amount','received','eos_amount'):value=format_money(value)
   elif k=='status' and x['section']=='cases':value=case_status(value)
   elif k=='status' and x['section']=='requests':
    value='معتمد' if value in ('معتمد','مكتمل','الاستمرار في رفع قضية') else ('مرفوض' if value in ('مرفوض','مغلق') else 'معلق')
   detail_cards.append(f'<div class="detail-item"><small>{l}</small><b>{e(value)}</b></div>')
  b='<div class="card"><div class="detail-grid">'+''.join(detail_cards)+'</div>'
  if x['notes']:b+=f'<div class="detail-notes"><b>ملاحظات</b><p>{e(x["notes"]) or "لا توجد ملاحظات"}</p></div>'
  if x['section']=='cases' and x['action_details']:b+=f'<div class="detail-notes"><b>تفاصيل آخر إجراء</b><p>{e(x["action_details"])}</p></div>'
  if x['section']=='judgments' and x['finality']=='ابتدائي' and x['status'] in ('بانتظار مدير الإدارة','معتمد'):
   for key,label in [('legal_opinion','الرأي القانوني'),('recommendation','التوصية للاعتراض / الاستئناف')]:
    if x[key]:b+=f'<div class="card"><h2>{label}</h2><div class="detail-notes"><p>{e(x[key])}</p></div></div>'
  b+='</div>'
  if x['section']=='settlements':
   b+='<div class="card"><h2>بيانات التسوية</h2><p>المبلغ: '+('غير معلوم حاليًا' if x['amount_unknown'] else e(f"{float(x['amount'] or 0):,.2f} ريال"))+'</p><p>الالتزام المالي: '+('يتطلب مرورًا على المالية' if x['financial_obligation'] else 'لا يوجد التزام مالي')+'</p></div>'
  if x['section']=='requests':
   for key,label in [('requirements','المتطلبات اللازمة لبدء الإجراءات'),('legal_opinion','الرأي القانوني'),('recommendation','التوصية القانونية')]:
    if x[key] and (key not in ('legal_opinion','recommendation') or x['status'] in ('معتمد','الاستمرار في رفع قضية','مغلق')):b+=f'<div class="card"><h2>{label}</h2><div class="detail-notes"><p>{e(x[key])}</p></div></div>'
   if x['other_requests']:b+=f'<div class="card"><h2>الطلبات</h2><div class="detail-notes"><p>{e(x["other_requests"])}</p></div></div>'
 else:b='<div class="card">'+''.join(f'<p><b>{l}:</b> {e(x[k])}</p>' for k,l in fields+[('notes','التفاصيل')])+'</div>'
 if permitted(u,x['section'],'update') and x['status'] not in ('معتمد','مغلق','مكتمل') and u['role']!='specialist':
  b+=f'<a class="btn" href="/record/{i}/edit">تعديل الطلب</a> '
 if u['role']=='admin':b+=f'<form method="post" action="/record/{i}/delete" style="display:inline" onsubmit="return confirm(\'سيتم إخفاء السجل مع الاحتفاظ به في سجل التدقيق. متابعة؟\')">{token(r)}<button style="background:#b42318">حذف إلى الأرشيف</button></form>'
 b+=related_panel(r,u,x)
 if x['section']=='execution' and x['exec_kind']=='collection':
  remaining=max(0,float(x['amount'] or 0)-float(x['received'] or 0))
  b+='<div class="card"><h2>الحركة المالية</h2><p>المبلغ المطلوب: '+e(f"{float(x['amount'] or 0):,.2f}")+' ريال | المسدد: '+e(f"{float(x['received'] or 0):,.2f}")+' ريال | المتبقي: '+e(f"{remaining:,.2f}")+' ريال</p></div>'
 history_ids=[i];history_titles={i:x['title']}
 if x['section']=='cases':
  linked_for_history=[z for z in rows(u) if z['id']!=i and (z['parent_id']==i or (z['case_no'] and z['case_no']==x['case_no'])) and z['section'] in ('judgments','hearings','memos','execution','deadlines')]
  history_ids.extend(z['id'] for z in linked_for_history);history_titles.update({z['id']:z['title'] for z in linked_for_history})
 with db() as c:
  marks=','.join('?' for _ in history_ids)
  history=c.execute('SELECT record_id,actor,action,note,stamp,recipient FROM approval_history WHERE record_id IN ('+marks+') ORDER BY id',history_ids).fetchall()
  name_rows=c.execute('SELECT username,full_name,email FROM users').fetchall()
  contact_name_rows=c.execute('SELECT name,email FROM department_contacts').fetchall()
 names={z['username']:(z['full_name'] or z['username']) for z in name_rows}
 names.update({z['email']:z['full_name'] or z['username'] for z in name_rows if z['email']})
 names.update({z['email']:z['name'] for z in contact_name_rows if z['email']})
 if history:
  body_rows=''.join(f'<tr><td>{e(a["stamp"])}</td><td>{e(names.get(a["actor"],a["actor"]))}</td><td>{e(a["action"])}</td><td>{e(names.get(a["recipient"],a["recipient"]) if a["recipient"] else "—")}</td><td>{e(a["note"] or "")}</td>'+ (f'<td><a href="/record/{a["record_id"]}">{e(history_titles.get(a["record_id"],"فتح السجل"))}</a></td>' if x['section']=='cases' else '')+'</tr>' for a in history)
  b+='<div class="card"><h2>سير الطلب والاعتمادات</h2><div class="scroll"><table><thead><tr><th>التاريخ</th><th>المستخدم</th><th>الإجراء</th><th>المحال إليه</th><th>الملاحظات</th>'+('<th>السجل المرتبط</th>' if x['section']=='cases' else '')+'</tr></thead><tbody>'+body_rows+'</tbody></table></div></div>'
 if x['section']=='cases':
  pending_judgment=next((z for z in linked_for_history if z['section']=='judgments' and z['status'] not in ('معتمد','مرفوض','مكتمل')),None)
  with db() as c:
   manager_users=[dict(z) for z in c.execute("SELECT username,full_name FROM users WHERE role='manager' AND active=1 ORDER BY username")]
   director_users=[dict(z) for z in c.execute("SELECT username,full_name FROM users WHERE role='director' AND active=1 ORDER BY username")]
  manager_names='، '.join(names.get(z['username'],z['full_name'] or z['username']) for z in manager_users) or 'مدير قسم القضايا'
  director_names='، '.join(names.get(z['username'],z['full_name'] or z['username']) for z in director_users) or 'مدير إدارة الشؤون القانونية'
  stages=[('مدير قسم القضايا','اعتماد التكليف',manager_names),('الموظف المختص','إجراء القضية وتسجيل الحكم',names.get(x['owner'],x['owner']) if x['owner'] else 'بانتظار التكليف'),('مدير قسم القضايا','مراجعة الحكم',manager_names),('مدير إدارة الشؤون القانونية','اعتماد الحكم',director_names),('الإدارة المعنية','العلم بعد اعتماد الحكم النهائي',x['department'] or 'الإدارة المختصة')]
  if x['status']=='بانتظار الإدارة المختصة':
   stages=[('الإدارة المختصة','تزويد المستندات الأولية',x['department'] or 'الإدارة المختصة')]+stages
   current_stage=0
  elif pending_judgment and pending_judgment['status']=='بانتظار مدير الإدارة':current_stage=3
  elif pending_judgment and pending_judgment['status']=='بانتظار مدير القسم':current_stage=2
  elif x['status'] in ('جديد','بانتظار مدير القسم') and not x['owner']:current_stage=0
  elif x['status']=='مرفوض':current_stage=0
  elif x['status'] in ('تم صدور حكم نهائي','بانتظار استلام الإدارة','مكتمل','مغلق'):current_stage=4
  else:current_stage=1
  finished=x['status'] in ('تم صدور حكم نهائي','بانتظار استلام الإدارة','مكتمل','مغلق')
  step_html=''.join('<div class="approval-step '+('done' if finished or idx<current_stage else ('current' if idx==current_stage else 'upcoming'))+'"><b>'+e(label)+'</b><small>'+e(person+' — '+detail)+'</small><span>'+('مكتمل' if finished or idx<current_stage else ('تم رفض القضية' if x['status']=='مرفوض' and idx==0 else ('متوقف بسبب الرفض' if x['status']=='مرفوض' else ('معلق حاليًا' if idx==current_stage else 'لاحق في المسار'))))+'</span></div>' for idx,(label,detail,person) in enumerate(stages))
  latest_recipient=next((a['recipient'] for a in reversed(history) if a['recipient']),None) if history else None
  current_person=(contact_display or x['department'] or 'الإدارة المختصة') if x['status']=='بانتظار الإدارة المختصة' else (director_names if x['status']=='بانتظار مدير الإدارة' else (manager_names if x['status']=='بانتظار مدير القسم' else (names.get(x['owner'],x['owner']) if x['owner'] else manager_names)))
  next_person=((names.get(x['owner'],x['owner'])+' بعد استكمال المستندات') if x['owner'] else manager_names) if x['status']=='بانتظار الإدارة المختصة' else ('مدير إدارة الشؤون القانونية' if pending_judgment and x['status']=='بانتظار مدير القسم' else (names.get(x['owner'],x['owner']) if x['status']=='بانتظار مدير القسم' and x['owner'] else ('الموظف المختص بعد التكليف' if x['status']=='بانتظار مدير القسم' else x['department'] or 'الإدارة المعنية')))
  b+='<div class="card"><h2>مراحل الاعتماد والمسؤول الحالي</h2><p><b>المسؤول الحالي:</b> '+e(current_person)+' — <span class="status amber">معلق لديه</span></p><p><b>المرحلة التالية:</b> '+e(next_person)+'</p><div class="approval-chain">'+step_html+'</div><style>.approval-chain{display:grid;grid-template-columns:repeat(auto-fit,minmax(175px,1fr));gap:9px}.approval-step{border:1px solid #dfe9e5;border-radius:10px;padding:11px;background:#fafcfb}.approval-step b,.approval-step small,.approval-step span{display:block}.approval-step b{font-size:12px}.approval-step small{color:#6f817c;font-size:10px;margin-top:5px}.approval-step span{font-size:10px;font-weight:800;margin-top:8px;color:#6f817c}.approval-step.current{border-color:#e4a535;background:#fff8e9}.approval-step.current span{color:#9a5c0a}.approval-step.done{border-color:#bddfcc;background:#eff8f2}.approval-step.done span{color:#087653}</style></div>'
  if not history:b+='<div class="card"><h2>سجل الإجراءات</h2><div class="empty-state">لم تُسجّل إجراءات اعتماد بعد</div></div>'
 if x['section']!='cases':
  s=x['section'];st=x['status'];owner_name=names.get(x['owner'],x['owner']) if x['owner'] else 'الموظف المختص'
  with db() as c:
   mgrs=[dict(z) for z in c.execute("SELECT username,full_name FROM users WHERE role='manager' AND active=1")]
   dirs=[dict(z) for z in c.execute("SELECT username,full_name FROM users WHERE role='director' AND active=1")]
   dms=[dict(z) for z in c.execute("SELECT username,full_name FROM users WHERE role='dept_manager' AND active=1")]
  manager_name='، '.join(names.get(z['username'],z['full_name'] or z['username']) for z in mgrs) or 'مدير قسم القضايا'
  director_name='، '.join(names.get(z['username'],z['full_name'] or z['username']) for z in dirs) or 'مدير إدارة الشؤون القانونية'
  manager_direct=names.get(x['manager_username'],x['manager_username']) if x['manager_username'] else 'المدير المباشر غير محدد؛ يحال لمدير القسم'
  workflow={
   'requests':([('مقدم الطلب','إنشاء الطلب',names.get(x['creator'],x['creator'])),('المدير المباشر','مراجعة الطلب',manager_direct),('مدير قسم القضايا','توجيه ومراجعة',manager_name),('الموظف المختص','الدراسة والتوصية',owner_name),('مدير قسم القضايا','اعتماد التوصية',manager_name),('مقدم الطلب','استكمال الإجراء',names.get(x['creator'],x['creator']))],{'بانتظار المدير المباشر':1,'بانتظار مدير القسم':2,'جديد':2,'بانتظار الموظف المختص':3,'معاد للموظف المختص':3,'بانتظار مراجعة مدير القسم':4,'معاد لمقدم الطلب':5}),
   'execution':([('منشئ الطلب','إعداد طلب التنفيذ',names.get(x['creator'],x['creator'])),('مدير قسم القضايا','مراجعة الطلب',manager_name),('الإدارة المعنية','للعلم والاطلاع',x['department'] or 'الإدارة المعنية'),('الإدارة المالية','التنفيذ أو تسجيل السداد','الإدارة المالية')],{'جديد':1,'بانتظار مدير القسم':1,'بانتظار المالية':3,'قيد التنفيذ':3,'قيد متابعة الموظف المختص':2,'معاد لمنشئ الطلب':0}),
   'settlements':([('منشئ الطلب','إنشاء التسوية',names.get(x['creator'],x['creator'])),('مدير قسم القضايا','المراجعة',manager_name),('الموظف المختص','إعداد الإجراء',owner_name),('الإدارة المعنية','الموافقة أو الاطلاع',x['department'] or 'الإدارة المعنية'),('الإدارة المالية','التنفيذ المالي','الإدارة المالية')],{'جديد':1,'بانتظار مدير القسم':1,'بانتظار الموظف المختص':2,'بانتظار الإدارة المختصة':3,'بانتظار المالية':4}),
   'memos':([('الموظف المختص','إعداد وإيداع المذكرة',owner_name),('مدير قسم القضايا','مراجعة المذكرة',manager_name),('مدير إدارة الشؤون القانونية','اعتماد المذكرة',director_name),('الموظف المختص','الإيداع لدى الجهة القضائية',owner_name)],{'جديد':1,'بانتظار مدير القسم':1,'بانتظار مدير الإدارة':2,'معاد للتعديل':0,'معتمد':3}),
   'judgments':([('الموظف المختص','تسجيل الحكم',owner_name),('مدير قسم القضايا','مراجعة الحكم',manager_name),('مدير إدارة الشؤون القانونية','اعتماد الحكم',director_name),('الإدارة المعنية','العلم والاطلاع',x['department'] or 'الإدارة المعنية')],{'جديد':1,'بانتظار مدير القسم':1,'بانتظار مدير الإدارة':2,'معتمد':3}),
   'hearings':([('الموظف المختص','إضافة الجلسة وتحديث نتيجتها',owner_name),('مدير قسم القضايا','متابعة الجلسة',manager_name)],{'جديد':0,'قيد العمل':0}),
   'deadlines':([('الموظف المختص','متابعة الموعد النظامي',owner_name),('مدير قسم القضايا','الإشراف على المتابعة',manager_name)],{'جديد':0,'قيد الإجراء':0})
  }
  stages,status_map=workflow.get(s,([('مقدم الطلب','إنشاء الطلب',names.get(x['creator'],x['creator'])),('مدير قسم القضايا','المراجعة',manager_name)],{}))
  if s=='requests' and not x['manager_username']:
   stages=[stage for stage in stages if stage[0]!='المدير المباشر']
   status_map={key:(value-1 if value>1 else value) for key,value in status_map.items()}
  idx=status_map.get(st,0);terminal=st in ('معتمد','مكتمل','مرفوض','مغلق','تم تزويد المتطلبات')
  steps=''.join('<div class="approval-step '+('done' if terminal or n<idx or (s=="cases" and st=="بانتظار الإدارة المختصة" and n==1 and bool(x["owner"])) else ("current" if n==idx else "upcoming"))+'"><b>'+e(label)+'</b><small>'+e(person+' — '+detail)+'</small><span>'+('انتهى المسار' if terminal else ('تم التكليف؛ بانتظار المستندات' if s=="cases" and st=="بانتظار الإدارة المختصة" and n==1 and bool(x["owner"]) else ('معلق حاليًا' if n==idx else ('تمت المرحلة' if n<idx else 'مرحلة لاحقة')) ) )+'</span></div>' for n,(label,detail,person) in enumerate(stages))
  current_row=next((a for a in reversed(history) if a['recipient']),None) if history else None
  current=stages[idx][2] if stages and idx<len(stages) else (names.get(current_row['recipient'],current_row['recipient']) if current_row else 'لا يوجد مسؤول حالي')
  next_step=stages[idx+1][2] if idx+1<len(stages) and not terminal else 'لا توجد مرحلة لاحقة'
  b+='<div class="card"><h2>مراحل الاعتماد والمسؤول الحالي</h2><p><b>المسؤول الحالي:</b> '+e(current)+' — <span class="status amber">'+('معلق لديه' if not terminal else e(st))+'</span></p><p><b>المرحلة التالية:</b> '+e(next_step)+'</p><div class="approval-chain">'+steps+'</div><style>.approval-chain{display:grid;grid-template-columns:repeat(auto-fit,minmax(175px,1fr));gap:9px}.approval-step{border:1px solid #dfe9e5;border-radius:10px;padding:11px;background:#fafcfb}.approval-step b,.approval-step small,.approval-step span{display:block}.approval-step small{color:#6f817c;font-size:10px;margin-top:5px}.approval-step span{font-size:10px;font-weight:800;margin-top:8px}.approval-step.current{border-color:#e4a535;background:#fff8e9}.approval-step.done{border-color:#bddfcc;background:#eff8f2}</style></div>'
 action_form=''
 if actions:
  assignment_stage=x['section']=='cases' and u['role'] in ('manager','admin') and x['status'] in ('جديد','بانتظار مدير القسم','بانتظار الإدارة المختصة') and 'اعتماد التكليف' in actions
  contact_case_stage=x['section']=='cases' and u['role'] in ('department','dept_manager') and x['status']=='بانتظار الإدارة المختصة' and 'تم تزويد المستندات' in actions
  procedural_case_stage=x['section']=='cases' and u['role'] in ('specialist','admin') and bool(actions)
  approval_button_stage=x['section'] in ('requests','memos','settlements','judgments','hearings','deadlines') or (x['section']=='cases' and u['role'] not in ('specialist','department','dept_manager') and not procedural_case_stage)
  action_form=f'<form method="post" enctype="multipart/form-data" class="panel">{token(r)}'+('' if assignment_stage or contact_case_stage or x['section']=='execution' or (approval_button_stage and not procedural_case_stage) else select("action","التحديث" if procedural_case_stage else "الإجراء",{a:a for a in actions}))
  if x['section']=='requests' and u['role'] in ('specialist','admin') and x['status'] in ('بانتظار الموظف المختص','معاد للموظف المختص'):
   action_form+='<h3>دراسة الطلب</h3>'+f'<label>المتطلبات اللازمة لبدء الإجراءات</label><textarea name="requirements" required>{e(x["requirements"] or "")}</textarea><label>الرأي القانوني</label><textarea name="legal_opinion" required>{e(x["legal_opinion"] or "")}</textarea><label>التوصية القانونية</label><textarea name="recommendation" required>{e(x["recommendation"] or "")}</textarea><small class="muted">يمكن إضافة أي عدد من المرفقات من قسم المرفقات أدناه.</small>'
  if x['section']=='requests' and u['role'] in ('manager','admin') and x['status'] in ('جديد','بانتظار مدير القسم'):
   with db() as c:specs=[z[0] for z in c.execute("SELECT username FROM users WHERE role='specialist' AND active=1 ORDER BY username")]
   action_form+=select('assigned_owner','تكليف الموظف المختص',{z:z for z in specs})
  if x['section']=='settlements' and u['role'] in ('manager','admin') and x['status'] in ('جديد','بانتظار مدير القسم'):
   with db() as c:specs=[z[0] for z in c.execute("SELECT username FROM users WHERE role='specialist' AND active=1 ORDER BY username")]
   action_form+=select('assigned_owner','تكليف عضو من فريق القضايا',{z:z for z in specs})
  if x['section']=='cases' and u['role'] in ('manager','admin') and x['status'] in ('جديد','بانتظار مدير القسم','بانتظار الإدارة المختصة'):
   with db() as c:spec_rows=[dict(z) for z in c.execute("SELECT username,full_name FROM users WHERE role='specialist' AND active=1 ORDER BY full_name,username")]
   if u['role']=='manager' and not any(z['username']==u['username'] for z in spec_rows):spec_rows.append({'username':u['username'],'full_name':u['full_name']})
   action_form+=select('assigned_owner','الموظف المختص',{'':'اختر الموظف المختص',**{z['username']:(z['full_name'] or z['username']) for z in spec_rows}})
  if x['section']=='cases' and u['role'] in ('department','dept_manager') and x['status']=='بانتظار الإدارة المختصة':
   action_form+='<label>التفاصيل</label><textarea name="action_details" rows="4" required>'+e(x['action_details'] or '')+'</textarea><label>المرفقات (اختياري)</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg">'
   if (x['category'] or '') in ('عمالية','قضايا عمالية') or 'عمال' in (x['court'] or ''):
    action_form+='<label>الرقم الوظيفي</label><input name="employee_no" required value="'+e(x['employee_no'] or '')+'">'
  if x['section']=='cases' and u['role'] in ('specialist','admin') and x['status'] in ('قيد العمل','قضية قيد المداولة','قفل باب المرافعة','مطلوب إعداد مذكرة الاستئناف','تم صدور حكم ابتدائي'):
   claim_display=f'<div class="field"><label>مبلغ المطالبة (مسحوب من القضية)</label><input value="{e(format_money(x["claim"]))}" readonly></div>'
   initial_fields='<div class="field"><label>منطوق الحكم</label><textarea name="judgment_text"></textarea></div>'+field('judgment_date','تاريخ صدور الحكم','','date')+field('objection_deadline','تاريخ آخر موعد للاعتراض','','date')+claim_display+field('award','مبلغ الحكم (ريال)','0','number')+'<div class="field"><label>الفرق بين المطالبة والحكم (يحسب تلقائيًا)</label><input name="saving_preview" readonly></div>'+field('legal_opinion','الرأي القانوني')+'<div class="field"><label>التوصية للاعتراض / الاستئناف</label><textarea name="recommendation"></textarea></div><label>المرفقات (اختياري)</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg">'
   final_fields=select('finality_reason','سبب النهائية',{'':'اختر سبب النهائية','حكم نهائي صادر في الاستئناف':'حكم نهائي صادر في الاستئناف','اكتسب القطعية بانتهاء المدة دون استئناف':'اكتسب القطعية بانتهاء المدة دون استئناف','القضية غير خاضعة للاستئناف':'القضية غير خاضعة للاستئناف'})+'<div class="field"><label>منطوق الحكم</label><textarea name="judgment_text_final"></textarea></div>'+field('judgment_date_final','تاريخ صدور الحكم','','date')+claim_display+field('award_final','مبلغ الحكم النهائي (ريال)','0','number')+'<div class="field"><label>الفرق بين المطالبة والحكم (يحسب تلقائيًا)</label><input name="saving_preview_final" readonly></div><label>المرفقات (اختياري)</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg">'
   action_form+='<div class="proceeding-fields" style="display:none"><label>التفاصيل</label><textarea name="action_details" rows="4">'+e(x['action_details'] or '')+'</textarea>'+field('next_hearing_due','تاريخ الجلسة القادمة',x['due'] or '', 'date')+'<label>المرفقات (اختياري)</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"></div><div class="judgment-fields" style="display:none">'+initial_fields+'</div><div class="final-judgment-fields" style="display:none">'+final_fields+'</div><script>(()=>{const a=document.querySelector("[name=action]"),i=document.querySelector(".judgment-fields"),f=document.querySelector(".final-judgment-fields"),p=document.querySelector(".proceeding-fields"),claim='+str(numeric_amount(x['claim'] or x['amount'] or 0))+';function calc(box,input,out){const src=box.querySelector("[name="+input+"]"),dst=box.querySelector("[name="+out+"]");if(src&&dst){const run=()=>dst.value=(claim-(parseFloat(src.value)||0)).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});src.addEventListener("input",run);run()}}if(!a||!i||!f||!p)return;function sync(){const initial=a.value==="صدور حكم ابتدائي",final=["تسجيل حكم نهائي","صدور حكم نهائي"].includes(a.value),proceed=["قضية قيد المداولة","قفل باب المرافعة"].includes(a.value);i.style.display=initial?"":"none";f.style.display=final?"":"none";p.style.display=proceed?"":"none";[...i.querySelectorAll("input,textarea")].forEach(x=>x.required=initial&&["judgment_text","judgment_date","objection_deadline","award"].includes(x.name));[...f.querySelectorAll("input,select,textarea")].forEach(x=>x.required=final&&["finality_reason","judgment_date_final","award_final","judgment_text_final"].includes(x.name));calc(i,"award","saving_preview");calc(f,"award_final","saving_preview_final")}a.addEventListener("change",sync);sync()})()</script>'
  note_required=' required' if x['section']=='requests' and ((u['role']=='specialist' and x['status'] in ('بانتظار الموظف المختص','معاد للموظف المختص')) or (u['role']=='dept_manager' and x['status']=='بانتظار المدير المباشر')) else ''
  action_label='إرسال' if x['section']=='cases' and x['status'] in ('قيد العمل','تم صدور حكم ابتدائي') else 'اعتماد'
  if assignment_stage:
   action_form+=f'<label>ملاحظات</label><textarea name="notes"></textarea><div class="case-assignment-actions"><button name="action" value="اعتماد التكليف">اعتماد</button><button name="action" value="مرفوض" class="danger">رفض</button></div><style>.case-assignment-actions{{display:flex;justify-content:center;gap:12px;margin-top:18px}}.case-assignment-actions button{{min-width:130px}}.case-assignment-actions .danger{{background:#b42318;color:#fff}}</style></form>'
  elif contact_case_stage:
   action_form+='<label>ملاحظات</label><textarea name="notes"></textarea><div class="case-assignment-actions"><button name="action" value="تم تزويد المستندات">اعتماد</button></div><style>.case-assignment-actions{display:flex;justify-content:flex-end;margin-top:18px}.case-assignment-actions button{min-width:130px}</style></form>'
  elif x['section']=='execution':
   action_map={'بانتظار المالية':'اعتماد','مرفوض':'رفض','معاد لمنشئ الطلب':'إعادة الطلب لمنشئ الطلب','إعادة الإرسال إلى مدير القسم':'إرسال الطلب','مكتمل':'اعتماد'}
   action_form+='<label>ملاحظات</label><textarea name="notes"></textarea><div class="execution-actions">'+''.join(f'<button name="action" value="{e(a)}" class="{("danger" if a=="مرفوض" else "secondary" if a=="معاد لمنشئ الطلب" else "")}">{action_map.get(a,a)}</button>' for a in actions)+'</div><style>.execution-actions{display:flex;justify-content:center;gap:10px;flex-wrap:wrap;margin-top:16px}.execution-actions button{min-width:145px}.execution-actions .danger{background:#b42318;color:white}</style></form>'
  elif approval_button_stage:
   button_labels={'بانتظار المدير المباشر':'إرسال للمدير المباشر','بانتظار مدير القسم':'اعتماد','بانتظار مدير الإدارة':'اعتماد','بانتظار الإدارة المختصة':'إحالة للإدارة المعنية','بانتظار المالية':'اعتماد','بانتظار الموظف المختص':'اعتماد وتكليف','بانتظار مراجعة مدير القسم':'اعتماد','معتمد':'اعتماد','مكتمل':'اعتماد','مرفوض':'رفض','معاد للتعديل':'إعادة الطلب','معاد لمقدم الطلب':'إعادة الطلب','معاد للموظف المختص':'إعادة الطلب','معاد للاستكمال':'إعادة الطلب','إعادة الحكم للمراجعة':'إعادة الطلب','إعادة مذكرة الاستئناف للموظف المختص':'إعادة الطلب','إعادة الإرسال إلى المدير المباشر':'إعادة الإرسال','اعتماد الحكم':'اعتماد','اعتماد الحكم النهائي':'اعتماد','اعتماد مذكرة الاستئناف':'اعتماد','الاستمرار في رفع قضية':'الاستمرار في رفع دعوى','الاستمرار في رفع دعوى':'الاستمرار في رفع دعوى','مغلق':'إغلاق القضية','استئناف القضية':'استئناف القضية','تم الإيداع لدى الجهة القضائية':'تم الإيداع لدى الجهة القضائية','قيد العمل':'اعتماد','قيد الإجراء':'اعتماد'}
   if x['section'] in ('requests','memos','settlements','judgments'):action_form+='<label>المرفقات (اختياري)</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg">'
   action_form+='<label>ملاحظات</label><textarea name="notes"'+note_required+'></textarea><div class="approval-actions">'+''.join(f'<button name="action" value="{e(a)}" class="{("danger" if a in ("مرفوض","مغلق") else "secondary" if a.startswith("معاد") or a.startswith("إعادة") else "")}">{button_labels.get(a,a)}</button>' for a in actions)+'</div><style>.approval-actions{display:flex;justify-content:flex-end;gap:9px;flex-wrap:wrap;margin-top:16px}.approval-actions .danger{background:#b42318;color:#fff}.approval-actions .secondary{background:#edf5f1;color:#225444;border:1px solid #d5e5dc}</style></form>'
  elif procedural_case_stage:
   action_form+=f'<label>ملاحظات</label><textarea name="notes"{note_required}></textarea><br><br><button>{action_label}</button></form>'
  else:action_form+=f'<label>ملاحظات</label><textarea name="notes"{note_required}></textarea><div class="approval-actions">'+''.join(f'<button name="action" value="{e(a)}">{("اعتماد" if a not in ("مرفوض","معاد للتعديل") else ("رفض" if a=="مرفوض" else "إعادة الطلب"))}</button>' for a in actions)+'</div></form>'
 with db() as c: aa=c.execute('SELECT * FROM attachments WHERE record_id=?',(i,)).fetchall()
 b+='<div class="card"><h2>المرفقات</h2>'+''.join(f'<p><a href="/download/{a["id"]}">{e(a["filename"])}</a></p>' for a in aa)+(f'<form method="post" enctype="multipart/form-data" action="/attachment/{i}">{token(r)}<input type="file" name="files" multiple required><br><br><button>رفع المرفقات</button></form>' if can_add_attachments(u,x) else '')+'</div>'
 b+=action_form
 return page(r,x['title'],b,u)

@app.get('/record/{i}/edit')
def edit_record(r:Request,i:int):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 x=next((a for a in rows(u) if a['id']==i),None)
 if not x or not permitted(u,x['section'],'update') or x['status'] in ('معتمد','مغلق','مكتمل'):raise HTTPException(403)
 due_label='التاريخ'
 owner_edit='' if x['section']=='execution' else field('owner','الموظف المختص',x['owner'])
 amount_edit='' if x['section'] in ('execution','cases') else field('amount','المبلغ بالريال',x['amount'] or 0,'number')
 body='<form method="post" class="panel"><div class="grid">'+field('title','الموضوع',x['title'])+('' if x['section']=='cases' else field('due',due_label,x['due'],'date'))+amount_edit+owner_edit+field('department','الإدارة المختصة',x['department'])+select('category','التصنيف',{v:v for v in [x['category'] or 'أخرى','عمالية','تجارية','عقارية','إدارية','تنفيذ','مخالفات تنظيمية','مطالبات مالية','أخرى']})
 if x['section']=='cases':
  options=lambda name,label,values,current:'<div class="field"><label>'+label+'</label><select name="'+name+'">'+''.join(f'<option value="{e(v)}" {"selected" if v==current else ""}>{e(v or "اختر")}</option>' for v in values)+'</select></div>'
  body+=options('party_role','الصفة',['مدعي','مدعى عليه','مراجعة','أخرى'],x['party_role'] or 'أخرى')+options('court','الجهة القضائية',list(courts),x['court'] or '')+options('subcourt','الدائرة',['']+courts.get(x['court'] or '',[]),x['subcourt'] or '')+f'<script>const courtMap={json.dumps(courts,ensure_ascii=False)},courtInput=document.querySelector("[name=court]"),subInput=document.querySelector("[name=subcourt]");courtInput.onchange=()=>subInput.replaceChildren(new Option("اختر",""),...(courtMap[courtInput.value]||[]).map(v=>new Option(v,v)));</script>'+field('circuit','رقم الدائرة',x['circuit'] or '')+field('claim','مبلغ المطالبة',x['claim'] or 0,'number')
 if x['section']=='hearings':body+=field('hearing_time','وقت الجلسة (الساعة والدقيقة مع ص أو م)',x['hearing_time'] or '')+select('hearing_mode','طريقة الحضور',{'حضوري':'حضوري','عن بعد':'عن بعد'})+field('hearing_place','مكان الجلسة',x['hearing_place'] or '')+field('hearing_link','رابط الجلسة (اختياري)',x['hearing_link'] or '')+'<script>(()=>{const m=document.querySelector("[name=hearing_mode]"),p=document.querySelector("[name=hearing_place]").closest(".field"),l=document.querySelector("[name=hearing_link]").closest(".field");m.value='+json.dumps(x['hearing_mode'] or 'حضوري',ensure_ascii=False)+';function f(){p.style.display=m.value==="حضوري"?"":"none";l.style.display=m.value==="عن بعد"?"":"none"}m.addEventListener("change",f);f()})()</script>'
 if x['section']=='judgments':body+=field('claim','مبلغ المطالبة',x['claim'] or 0,'number')+field('award','مبلغ الحكم',x['award'] or 0,'number')+f'<div class="field"><label>درجة الحكم</label><select name="finality"><option value="ابتدائي" {"selected" if x["finality"]!="نهائي" else ""}>ابتدائي</option><option value="نهائي" {"selected" if x["finality"]=="نهائي" else ""}>نهائي</option></select></div>'
 body+=f'</div><label>ملاحظة</label><textarea name="notes" rows="6">{e(x["notes"])}</textarea><br><br>{token(r)}<button>حفظ التعديلات</button></form>'
 return page(r,'تعديل الطلب',body,u)

@app.post('/record/{i}/edit')
async def edit_record_post(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 x=next((a for a in rows(u) if a['id']==i),None) if u else None
 if not x or not permitted(u,x['section'],'update') or x['status'] in ('معتمد','مغلق','مكتمل'):raise HTTPException(403)
 title=str(f.get('title','')).strip(); category=str(f.get('category','')).strip()
 if not title or category=='أحوال شخصية':raise HTTPException(400,'الموضوع والتصنيف مطلوبان')
 try:amount=float(f.get('amount') or 0)
 except ValueError:raise HTTPException(400,'مبلغ غير صحيح')
 if amount<0 or not __import__('math').isfinite(amount):raise HTTPException(400,'مبلغ غير صحيح')
 with db() as c:
  edit_owner=x['owner'] if x['section']=='execution' else str(f.get('owner',''))[:120]
  c.execute('UPDATE records SET title=?,due=?,amount=?,owner=?,department=?,category=?,notes=? WHERE id=?',(title,f.get('due',''),(x['amount'] if x['section'] in ('execution','cases') else amount),edit_owner,str(f.get('department',''))[:120],category,str(f.get('notes',''))[:10000],i))
  if (f.get('due') or '')!=(x['due'] or ''):c.execute("UPDATE records SET due=? WHERE section='deadlines' AND title LIKE ? AND status!='مكتمل'",(f.get('due',''),'% — سجل '+str(i)))
  if x['section']=='cases':
   court=str(f.get('court',''));sub=str(f.get('subcourt',''))
   if court=='أخرى':court=str(f.get('court_other','')).strip();sub=''
   if not court or (court!='أخرى' and (court not in courts or sub not in courts[court])):raise HTTPException(400,'اختر الجهة القضائية والدائرة التابعة لها')
   c.execute('UPDATE records SET circuit=?,claim=?,court=?,subcourt=?,party_role=? WHERE id=?',(f.get('circuit',''),float(f.get('claim') or 0),court,sub,f.get('party_role',''),i))
  if x['section']=='hearings':
   c.execute('UPDATE records SET hearing_time=?,hearing_link=?,hearing_mode=?,hearing_place=?,hearing_type=? WHERE id=?',(f.get('hearing_time',''),str(f.get('hearing_link',''))[:500],f.get('hearing_mode'),str(f.get('hearing_place',''))[:250],f.get('hearing_type'),i))
   if x['parent_id']:c.execute('UPDATE records SET due=? WHERE id=?',(str(f.get('due','')),x['parent_id']))
  if x['section']=='judgments':
   try:claim=float(f.get('claim') or 0);award=float(f.get('award') or 0)
   except ValueError:raise HTTPException(400,'المبالغ غير صحيحة')
   if claim<0 or award<0:raise HTTPException(400,'المبالغ غير صحيحة')
   c.execute('UPDATE records SET claim=?,award=?,saving=?,finality=? WHERE id=?',(claim,award,claim-award,f.get('finality'),i))
  audit(c,u['username'],'تعديل سجل '+str(i))
 return RedirectResponse('/record/'+str(i),303)

@app.post('/record/{i}/delete')
async def soft_delete_record(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin':raise HTTPException(403)
 x=next((a for a in rows(u) if a['id']==i),None)
 if not x:raise HTTPException(404)
 with db() as c:
  c.execute('UPDATE records SET deleted=1 WHERE id=?',(i,))
  audit(c,u['username'],f'حذف منطقي للسجل {i} ({x["section"]}: {x["title"]})')
 return RedirectResponse('/s/'+x['section'],303)
def allowed(u,x):
 role=u['role']; st=x['status']
 if x['section']=='requests':
  if role in ('dept_manager','admin') and st=='بانتظار المدير المباشر':return ['بانتظار مدير القسم','معاد لمقدم الطلب','مرفوض']
  if role in ('manager','admin') and st in ('جديد','بانتظار مدير القسم'):return ['بانتظار الموظف المختص','مرفوض']
  if role in ('specialist','admin') and st in ('بانتظار الموظف المختص','معاد للموظف المختص'):return ['بانتظار مراجعة مدير القسم']
  if role in ('manager','admin') and st=='بانتظار مراجعة مدير القسم':return ['معتمد','معاد للموظف المختص','مرفوض']
  if role=='department' and u['username']==x['creator'] and st=='معاد لمقدم الطلب':return ['إعادة الإرسال إلى المدير المباشر','مغلق']
  if role=='department' and u['username']==x['creator'] and st=='معتمد':return ['الاستمرار في رفع دعوى','مغلق']
  return []
 if x['section']=='judgments':
  if role in ('specialist','admin') and st in ('جديد','معاد للتعديل'):return ['بانتظار مدير القسم']
  if role in ('manager','admin') and st=='بانتظار مدير القسم':return ['بانتظار مدير الإدارة','معاد للتعديل']
  if role in ('director','admin') and st=='بانتظار مدير الإدارة':return ['معتمد','معاد للتعديل']
  return []
 if x['section']=='deadlines' and 'آخر موعد للاعتراض على الحكم الابتدائي' in str(x['title'] or '') and st not in ('مكتمل','مغلق','معتمد'):
  with db() as c:
   approved=c.execute("SELECT 1 FROM records j JOIN records p ON p.id=j.parent_id WHERE j.section='judgments' AND j.finality='ابتدائي' AND j.status='معتمد' AND j.parent_id=? AND p.section='cases' LIMIT 1",(x['parent_id'],)).fetchone()
  if approved and role in ('specialist','admin') and (role=='admin' or x['owner']==u['username']):return ['استئناف القضية','إغلاق القضية']
  return []
 if x['section']=='cases':
  if st=='بانتظار الإدارة المختصة' and role in ('department','dept_manager','admin') and u['department']==x['department']:return ['تم تزويد المستندات']
  if st in ('جديد','بانتظار مدير القسم','بانتظار الإدارة المختصة') and role in ('manager','admin'):return ['اعتماد التكليف','مرفوض']
  if role in ('specialist','admin') and st in ('قيد العمل','قضية قيد المداولة','قفل باب المرافعة','مطلوب إعداد مذكرة الاستئناف'):
   actions=['قضية قيد المداولة','قفل باب المرافعة','صدور حكم ابتدائي','صدور حكم نهائي']+(['تم إيداع مذكرة الاستئناف'] if st=='مطلوب إعداد مذكرة الاستئناف' else [])
   with db() as c:has_initial=bool(c.execute("SELECT 1 FROM records WHERE parent_id=? AND section='judgments' AND finality='ابتدائي' AND status='معتمد'",(x['id'],)).fetchone())
   if has_initial:actions.append('تسجيل حكم نهائي')
   return actions
  if role in ('specialist','admin') and st=='تم صدور حكم ابتدائي':return ['تسجيل حكم نهائي']
  if role in ('manager','admin') and st=='تم صدور حكم ابتدائي':return ['إحالة للاستئناف']
  if role in ('manager','admin') and st=='تم صدور حكم نهائي':return ['اعتماد الحكم النهائي']
  if role in ('manager','admin') and st=='تم إيداع مذكرة الاستئناف':return ['اعتماد مذكرة الاستئناف','إعادة مذكرة الاستئناف للموظف المختص']
  if role in ('director','admin') and st=='بانتظار مدير الإدارة':
   # Judgments are approved on their linked judgment record; avoid a second,
   # conflicting approval action on the parent case.
   with db() as c:
    pending_judgment=c.execute("SELECT 1 FROM records WHERE section='judgments' AND parent_id=? AND status='بانتظار مدير الإدارة' LIMIT 1",(x['id'],)).fetchone()
   return [] if pending_judgment else ['اعتماد الحكم','إعادة الحكم للمراجعة']
  return []
 if x['section']=='archive':return []
 if x['section']=='settlements':
  if st in ('جديد','بانتظار مدير القسم') and role in ('admin','manager'):return ['بانتظار الإدارة المختصة','مرفوض']
  if st=='بانتظار الإدارة المختصة' and (role=='admin' or (role=='department' and u['department']==x['department'])):return (['بانتظار المالية','مرفوض'] if x['financial_obligation'] else ['مكتمل','مرفوض'])
  if st=='بانتظار المالية' and (role=='admin' or finance_actor(u)):return ['مكتمل','مرفوض']
  return []
 if x['section']=='execution' and x['exec_kind']=='collection':
  if st=='معاد لمنشئ الطلب' and x['creator']==u['username']:return ['إعادة الإرسال إلى مدير القسم']
  if st in ('جديد','بانتظار مدير القسم') and role in ('manager','admin'):return ['بانتظار المالية','مرفوض','معاد لمنشئ الطلب']
  if st in ('جديد','بانتظار مدير القسم') and role=='director':return ['معاد لمنشئ الطلب']
  if st=='بانتظار المالية' and (role=='admin' or finance_actor(u)):return ['مرفوض']
  return []
 elif x['section']=='execution':
  if st=='معاد لمنشئ الطلب' and x['creator']==u['username']:return ['إعادة الإرسال إلى مدير القسم']
  if st in ('جديد','بانتظار مدير القسم') and role in ('manager','admin'):return ['بانتظار المالية','مرفوض','معاد لمنشئ الطلب']
  if st in ('جديد','بانتظار مدير القسم') and role=='director':return ['معاد لمنشئ الطلب']
  if st in ('قيد متابعة الموظف المختص','قيد التنفيذ') and role in ('specialist','admin'):return ['بانتظار المالية']
  if st=='بانتظار المالية' and (role=='admin' or finance_actor(u)):return ['مرفوض']
  if st=='قيد متابعة الموظف المختص' and role in ('specialist','admin') and float(x['amount'] or 0)<=float(x['received'] or 0):return ['مكتمل']
  return []
 if x['section']=='memos':
  if st=='معتمد' and role in ('specialist','admin') and u['username']==x['owner']:return ['تم الإيداع لدى الجهة القضائية']
  if st in ('مسودة','معاد للتعديل') and role in ('specialist','admin') and u['username']==x['owner']:return ['بانتظار مدير القسم']
  if st in ('مسودة','معاد للتعديل','بانتظار مدير القسم') and role in ('manager','admin'):return ['بانتظار مدير الإدارة','معاد للتعديل','مرفوض']
  if st=='بانتظار مدير القسم' and role in ('manager','admin'):return ['بانتظار مدير الإدارة','معاد للتعديل','مرفوض']
  if st=='بانتظار مدير الإدارة' and role in ('director','admin'):return ['معتمد','معاد للتعديل','مرفوض']
  return []
 return ['قيد العمل','مكتمل'] if role=='department' else ['قيد العمل','مكتمل','مغلق']
@app.post('/record/{i}')
async def update(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 if not u:raise HTTPException(403)
 x=next((x for x in rows(u) if x['id']==i),None)
 if not x or (not permitted(u,x['section'],'update') and not (x['section']=='cases' and u['role'] in ('department','dept_manager') and x['status']=='بانتظار الإدارة المختصة' and f.get('action')=='تم تزويد المستندات')) or f.get('action') not in allowed(u,x):raise HTTPException(403)
 action=str(f.get('action',''));note=str(f.get('notes','')).strip()
 if x['section']=='settlements' and action=='بانتظار الإدارة المختصة' and not str(f.get('assigned_owner','')).strip():raise HTTPException(400,'اختر عضو فريق القضايا المكلف')
 if x['section']=='requests' and action in ('مرفوض','معاد لمقدم الطلب') and u['role']=='dept_manager' and not str(f.get('notes','')).strip():raise HTTPException(400,'دوّن سبب الرفض أو الإعادة')
 if x['section']=='requests' and action in ('مرفوض','معاد للموظف المختص') and u['role']=='manager' and not str(f.get('manager_notes','') or f.get('notes','')).strip():raise HTTPException(400,'دوّن سبب الرفض أو الإعادة للموظف المختص')
 if x['section']=='requests' and action=='بانتظار الموظف المختص' and not str(f.get('assigned_owner','')).strip():raise HTTPException(400,'اختر الموظف المختص المكلف')
 if x['section']=='requests' and action=='بانتظار مراجعة مدير القسم' and not all(str(f.get(k,'')).strip() for k in ('requirements','legal_opinion','recommendation','notes')):raise HTTPException(400,'أكمل التفاصيل والمتطلبات والرأي القانوني والتوصية قبل الإحالة')
 if x['section']=='requests' and action=='معاد للموظف المختص' and not str(f.get('notes','')).strip():raise HTTPException(400,'اكتب ملاحظات الإعادة للموظف المختص')
 if x['section']=='cases' and action=='اعتماد التكليف' and not str(f.get('assigned_owner','')).strip():raise HTTPException(400,'اختر الموظف أو الموظف المختص المكلف')
 if x['section']=='cases' and u['role'] in ('department','dept_manager') and x['status']=='بانتظار الإدارة المختصة' and action=='تم تزويد المستندات':
  if not str(f.get('action_details','')).strip():raise HTTPException(400,'أدخل تفاصيل المستندات أو المعلومات المرسلة')
  if ((x['category'] or '') in ('عمالية','قضايا عمالية') or 'عمال' in (x['court'] or '')) and not str(f.get('employee_no','')).strip():raise HTTPException(400,'أدخل الرقم الوظيفي للقضية العمالية')
 if x['section']=='cases' and action=='صدور حكم ابتدائي':
  if not str(f.get('judgment_text','')).strip() or not str(f.get('judgment_date','')).strip() or not str(f.get('objection_deadline','')).strip() or not str(f.get('legal_opinion','')).strip() or not str(f.get('recommendation','')).strip():raise HTTPException(400,'أدخل منطوق الحكم وتاريخه وآخر موعد للاعتراض والرأي والتوصية')
 if x['section']=='cases' and action in ('تسجيل حكم نهائي','صدور حكم نهائي'):
  if not all(str(f.get(k,'')).strip() for k in ('finality_reason','judgment_date_final','award_final','judgment_text_final')):raise HTTPException(400,'أكمل سبب النهائية وتاريخ الحكم ومبلغه ومنطوقه')
  if f.get('finality_reason')=='اكتسب القطعية بانتهاء المدة دون استئناف':
   with db() as check_db:
    first=check_db.execute("SELECT objection_deadline FROM records WHERE section='judgments' AND parent_id=? AND finality='ابتدائي' AND status='معتمد' ORDER BY id DESC LIMIT 1",(i,)).fetchone()
   try:expired=bool(first and first['objection_deadline'] and datetime.date.fromisoformat(str(first['objection_deadline']))<=datetime.date.today())
   except (ValueError,TypeError):expired=False
   if not expired:raise HTTPException(400,'لا يمكن تسجيل القطعية قبل انتهاء مدة الاعتراض المسجلة')
 if x['section']=='requests' and action=='إعادة الإرسال إلى المدير المباشر':action='بانتظار المدير المباشر'
 if x['section']=='execution' and action=='إعادة الإرسال إلى مدير القسم':action='بانتظار مدير القسم'
 if x['section']=='cases' and action=='تم إيداع مذكرة الاستئناف':action='قضية قيد المداولة'
 if x['section']=='cases' and action=='إحالة للاستئناف':action='مطلوب إعداد مذكرة الاستئناف'
 with db() as c:
  c.execute("UPDATE records SET status=?,notes=?,due=COALESCE(NULLIF(?,''),due),action_details=COALESCE(NULLIF(?,''),action_details) WHERE id=?",(action,((x['notes'] or '')+'\n'+note).strip(),str(f.get('next_hearing_due','')).strip() if x['section']=='cases' else '',str(f.get('action_details','')).strip() if x['section']=='cases' else '',i))
  if x['section']=='cases' and action in ('قضية قيد المداولة','قفل باب المرافعة') and str(f.get('next_hearing_due','')).strip():
   h=c.execute("SELECT id FROM records WHERE section='hearings' AND (parent_id=? OR case_no=?) AND status NOT IN ('مكتمل','مغلق') ORDER BY due DESC,id DESC LIMIT 1",(i,x['case_no'])).fetchone()
   if h:c.execute('UPDATE records SET due=?,department=?,owner=? WHERE id=?',(f['next_hearing_due'],x['department'],x['owner'],h['id']))
   else:c.execute("INSERT INTO records(section,title,case_no,category,status,due,owner,department,notes,created,creator,parent_id,court,subcourt,circuit) VALUES('hearings',?,?,?,'جديد',?,?,?,?,?,?,?,?,?,?)",('جلسة متابعة — '+str(x['case_no']),x['case_no'],x['category'],f['next_hearing_due'],x['owner'],x['department'],'',datetime.date.today().isoformat(),u['username'],i,x['court'],x['subcourt'],x['circuit']))
  save_attachments(c,i,f,u)
  if x['section']=='requests':
   c.execute('UPDATE records SET requirements=COALESCE(NULLIF(?,\'\'),requirements),legal_opinion=COALESCE(NULLIF(?,\'\'),legal_opinion),recommendation=COALESCE(NULLIF(?,\'\'),recommendation),manager_notes=COALESCE(NULLIF(?,\'\'),manager_notes) WHERE id=?',(str(f.get('requirements','')).strip(),str(f.get('legal_opinion','')).strip(),str(f.get('recommendation','')).strip(),str(f.get('manager_notes','')).strip(),i))
  if x['section']=='cases':
   c.execute('UPDATE records SET manager_notes=COALESCE(NULLIF(?,\'\'),manager_notes) WHERE id=?',(str(f.get('manager_notes','')).strip(),i))
   if u['role'] in ('department','dept_manager') and x['status']=='بانتظار الإدارة المختصة':
    emp=str(f.get('employee_no','')).strip() if ((x['category'] or '') in ('عمالية','قضايا عمالية') or 'عمال' in (x['court'] or '')) else x['employee_no']
    c.execute('UPDATE records SET employee_no=?,action_details=? WHERE id=?',(emp,str(f.get('action_details','')).strip(),i))
  transition(c,x,f,u);audit(c,u['username'],f'{i}: {action}',f'{x["section"]}:{i}',{'status':x['status']},{'status':action},note)
 return RedirectResponse('/record/'+str(i),303)
@app.get('/reports')
def reports(r:Request):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 return page(r,'التقارير والإحصائيات','<a class="btn" href="/export?'+e(str(r.url.query))+'">تصدير Excel</a><br><br>'+filters(r,None)+report_summary(filtered(r,u,None))+table(filtered(r,u,None)),u)
@app.get('/reports/detail')
def report_detail(r:Request,metric:str=''):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 if metric not in ('claims','awards','differences'):raise HTTPException(400,'المؤشر غير معروف')
 all_rows=filtered(r,u,None)
 if metric=='claims':selected=[x for x in all_rows if x['section']=='cases' and numeric_amount(x['claim'] if x['claim'] not in (None,'') else x['amount'])!=0];label='تفاصيل إجمالي المطالبات'
 else:
  judgments=[x for x in all_rows if x['section']=='judgments']
  selected=[x for x in judgments if numeric_amount(x['award'] if metric=='awards' else x['saving'])!=0];label='تفاصيل مبالغ الأحكام القضائية' if metric=='awards' else 'تفاصيل الفرق بين المطالبة والحكم'
 total=sum(numeric_amount(x['claim'] if x['claim'] not in (None,'') else x['amount']) if metric=='claims' else numeric_amount(x['award'] if metric=='awards' else x['saving']) for x in selected)
 return page(r,label,f'<div class="card"><b>الإجمالي: {format_money(total)}</b></div><div class="card">{table(selected)}</div>',u)

@app.get('/export')
def export(r:Request):
 u=user(r)
 if not u:raise HTTPException(403)
 with db() as c:audit(c,u['username'],'تصدير تقرير Excel')
 w=Workbook();s=w.active;s.title='التقرير';s.sheet_view.rightToLeft=True;s.append(['القسم','رقم القضية','الموضوع','الصفة','الحالة','تاريخ القيد','التاريخ','المبلغ','الإدارة المختصة','الجهة القضائية','الدائرة','رقم الدائرة','المطالبة','الحكم','الفرق','المحصل','ضابط الاتصال']);
 for x in filtered(r,u,r.query_params.get('section') or None):s.append([sections[x['section']],*[(' '+str(x[k]) if str(x[k]).startswith(('=','+','-','@')) else x[k]) for k in ['case_no','title','party_role','status','created','due','amount','department','court','subcourt','circuit','claim','award','saving','received','contact']]])
 for c in s[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='087653')
 for col in 'ABCDEF':s.column_dimensions[col].width=24
 s.freeze_panes='A2';s.auto_filter.ref=s.dimensions;b=io.BytesIO();w.save(b);b.seek(0);return StreamingResponse(b,media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',headers={'Content-Disposition':'attachment; filename=legal-report.xlsx'})
@app.get('/users')
def users(r:Request):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 with db() as c:
  rr=c.execute('SELECT id,username,full_name,job_title,role,department,email,active FROM users ORDER BY id').fetchall()
  departments=[z[0] for z in c.execute('SELECT name FROM departments WHERE active=1 ORDER BY name')]
 dept_managers=[dict(z) for z in c.execute("SELECT username,full_name,department,role FROM users WHERE role IN ('dept_manager','manager','director') AND active=1 ORDER BY department,username")]
 listing='<div class="scroll"><table><thead><tr><th>اسم الموظف</th><th>اسم المستخدم</th><th>الدور</th><th>الإدارة</th><th>البريد الإلكتروني</th><th>الحالة</th><th></th></tr></thead><tbody>'
 for x in rr:
  listing+=f'<tr><td>{e(x["full_name"] or x["username"])}</td><td>{e(x["username"])}</td><td>{e(x["job_title"] or roles.get(x["role"],x["role"]))}</td><td>{e(x["department"])}</td><td>{e(x["email"])}</td><td>{"نشط" if x["active"] else "موقوف"}</td><td><a href="/users/{x["id"]}/edit">تعديل</a> <form method="post" action="/users/{x["id"]}/toggle" style="display:inline">{token(r)}<button class="btn secondary">{"إيقاف" if x["active"] else "تفعيل"}</button></form></td></tr>'
 listing+='</tbody></table></div>'
 manager_options={x['username']:x['full_name'] or x['username'] for x in dept_managers}
 manager_select=select('manager_username','المدير الثاني (لموظف الإدارة)',{'':'اختر المدير الثاني',**manager_options})
 return page(r,'المستخدمون','<div class="card"><h2>المستخدمون والأدوار والإدارات والبريد الإلكتروني</h2>'+listing+'</div>'+f'<form method="post" class="panel">{token(r)}<h2>إضافة مستخدم</h2>{field("full_name","اسم الموظف")}{field("job_title","المسمى الوظيفي")}{field("username","اسم المستخدم")}{field("employee_no","الرقم الوظيفي للدخول")}{field("password","كلمة المرور (٣ أحرف على الأقل)",typ="password")}{select("role","الدور",roles)}{select("department","الإدارة",{"":"بدون إدارة",**{d:d for d in departments}})}{manager_select}{field("email","البريد الإلكتروني",typ="email")}<br><button>إضافة مستخدم</button></form><script>const dmList={json.dumps(dept_managers,ensure_ascii=False)},depSel=document.querySelector("form.panel select[name=department]"),dmSel=document.querySelector("form.panel select[name=manager_username]");function fillDm(){{const v=dmSel.value;dmSel.replaceChildren(new Option("اختر المدير الثاني",""),...dmList.filter(x=>x.department===depSel.value&&(x.role===\"dept_manager\"||x.role===\"manager\"||x.role===\"director\")).map(x=>new Option(x.full_name||x.username,x.username)));if([...dmSel.options].some(o=>o.value===v))dmSel.value=v}}depSel.addEventListener("change",fillDm);fillDm();</script>',u)
@app.post('/users')
async def adduser(r:Request):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin' or f.get('role') not in roles or len(str(f.get('password','')))<3 or not str(f.get('email','')).strip():raise HTTPException(400,'أدخل بريداً إلكترونياً وكلمة مرور لا تقل عن 3 أحرف')
 if not str(f.get('username','')).strip():raise HTTPException(400,'اسم المستخدم مطلوب')
 with db() as c:
  if c.execute('SELECT 1 FROM users WHERE username=?',(str(f.get('username','')).strip(),)).fetchone():raise HTTPException(400,'اسم المستخدم مستخدم مسبقًا')
 if f.get('role')=='department':
  with db() as c:
   if not c.execute("SELECT 1 FROM users WHERE username=? AND role IN ('dept_manager','manager','director') AND department=? AND active=1",(str(f.get('manager_username','')).strip(),str(f.get('department','')).strip())).fetchone():raise HTTPException(400,'المدير الثاني يجب أن يكون نشطًا في الإدارة نفسها')
 with db() as c:c.execute('INSERT INTO users(username,password,role,department,email,full_name,manager_username,job_title,employee_no) VALUES(?,?,?,?,?,?,?,?,?)',(str(f['username']).strip(),hashpw(f['password']),f['role'],f.get('department',''),str(f.get('email','')).strip(),str(f.get('full_name','')).strip() or str(f['username']).strip(),str(f.get('manager_username','')).strip(),str(f.get('job_title','')).strip(),str(f.get('employee_no','')).strip()));audit(c,u['username'],'إضافة مستخدم')
 return RedirectResponse('/users',303)
@app.get('/users/{i}/edit')
def edit_user(r:Request,i:int):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 with db() as c:
  x=c.execute('SELECT * FROM users WHERE id=?',(i,)).fetchone()
  departments=[z[0] for z in c.execute('SELECT name FROM departments WHERE active=1 ORDER BY name')]
  dept_managers=[dict(z) for z in c.execute("SELECT username,full_name,department,role FROM users WHERE role IN ('dept_manager','manager','director') AND active=1 ORDER BY department,username")]
 if not x:raise HTTPException(404)
 role_select='<div class="field"><label>الدور</label><select name="role">'+''.join(f'<option value="{e(k)}" {"selected" if k==x["role"] else ""}>{e(v)}</option>' for k,v in roles.items())+'</select></div>'
 department_select='<div class="field"><label>الإدارة</label><select name="department">'+''.join(f'<option value="{e(d)}" {"selected" if d==x["department"] else ""}>{e(d)}</option>' for d in ['']+departments)+'</select></div>'
 manager_select='<div class="field"><label>المدير الثاني</label><select name="manager_username">'+''.join(f'<option value="{e(k)}" {"selected" if k==x["manager_username"] else ""}>{e(v)}</option>' for k,v in [("","غير محدد")]+[(z['username'],(z['full_name'] or z['username'])+' — '+(z['department'] or '')) for z in dept_managers])+'</select></div>'
 body=f'<form method="post" class="panel">{token(r)}{field("full_name","اسم الموظف",x["full_name"] or x["username"])}{field("job_title","المسمى الوظيفي",x["job_title"] or roles.get(x["role"],x["role"]))}{field("username","اسم المستخدم",x["username"])}{field("email","البريد الإلكتروني",x["email"],"email")}{field("employee_no","الرقم الوظيفي للدخول",x["employee_no"])}{department_select}{manager_select}{role_select}<p class="muted">اترك كلمة المرور فارغة للإبقاء عليها.</p>{field("password","كلمة مرور جديدة (اختياري)",typ="password")}<br><button>حفظ التعديلات</button></form>'
 return page(r,'تعديل المستخدم',body,u)
@app.post('/users/{i}/edit')
async def edit_user_post(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin' or f.get('role') not in roles:raise HTTPException(403)
 with db() as c:
  old=c.execute('SELECT * FROM users WHERE id=?',(i,)).fetchone()
  if not old:raise HTTPException(404)
  pw=str(f.get('password',''))
  if pw and len(pw)<3:raise HTTPException(400,'كلمة المرور 3 أحرف على الأقل')
  if old['username']=='admin' and f.get('role')!='admin':raise HTTPException(400,'لا يمكن تغيير دور مسؤول النظام الأساسي')
  new_username=str(f.get('username','')).strip()
  if not new_username:raise HTTPException(400,'اسم المستخدم مطلوب')
  if c.execute('SELECT 1 FROM users WHERE username=? AND id!=?',(new_username,i)).fetchone():raise HTTPException(400,'اسم المستخدم مستخدم مسبقًا')
  if f.get('role')=='department' and not c.execute("SELECT 1 FROM users WHERE username=? AND role IN ('dept_manager','manager','director') AND department=? AND active=1",(str(f.get('manager_username','')).strip(),str(f.get('department','')).strip())).fetchone():raise HTTPException(400,'المدير الثاني يجب أن يكون نشطًا في الإدارة نفسها')
  manager_username=str(f.get('manager_username','')).strip()
  args=[str(f.get(k,'')).strip() for k in ('username','email','department','role')]
  full_name=str(f.get('full_name','')).strip() or args[0]
  if pw:args.append(hashpw(pw))
  args.append(i)
  job_title=str(f.get('job_title','')).strip() or roles.get(f.get('role'),f.get('role',''))
  c.execute('UPDATE users SET username=?,email=?,department=?,role=?,full_name=?,manager_username=?,job_title=?,employee_no=?'+(',password=?' if pw else '')+' WHERE id=?',args[:4]+[full_name,manager_username,job_title,str(f.get('employee_no','')).strip()]+(args[4:] if pw else [i]))
  audit(c,u['username'],'تعديل المستخدم '+old['username'])
 return RedirectResponse('/users',303)
@app.post('/users/{i}/toggle')
async def toggle_user(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin':raise HTTPException(403)
 with db() as c:
  x=c.execute('SELECT username,active FROM users WHERE id=?',(i,)).fetchone()
  if not x or x['username']=='admin':raise HTTPException(400,'لا يمكن إيقاف مسؤول النظام الأساسي')
  c.execute('UPDATE users SET active=? WHERE id=?',(0 if x['active'] else 1,i));audit(c,u['username'],('إيقاف' if x['active'] else 'تفعيل')+' المستخدم '+x['username'])
 return RedirectResponse('/users',303)
@app.get('/audit')
def logs(r:Request):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 q=str(r.query_params.get('q','')).strip()
 with db() as c:rr=c.execute('SELECT * FROM audit WHERE ?=\'\' OR actor LIKE ? OR action LIKE ? OR entity LIKE ? ORDER BY id DESC',(q,'%'+q+'%','%'+q+'%','%'+q+'%')).fetchall()
 body=f'<form class="card" method="get">{field("q","بحث بالمستخدم أو الإجراء أو السجل",q)}<br><button>بحث</button></form><div class="scroll"><table><thead><tr><th>التاريخ والوقت</th><th>المستخدم</th><th>الإجراء</th><th>السجل</th><th>قبل</th><th>بعد</th><th>المبرر</th></tr></thead><tbody>'+''.join(f'<tr><td>{e(x["stamp"])}</td><td>{e(x["actor"])}</td><td>{e(x["action"])}</td><td>{e(x["entity"] or "—")}</td><td>{e(x["before_value"] or "—")}</td><td>{e(x["after_value"] or "—")}</td><td>{e(x["reason"] or "—")}</td></tr>' for x in rr)+'</tbody></table></div>'
 return page(r,'سجل التدقيق',body,u)

@app.get('/data-management')
def data_management(r:Request):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 backups=sorted((DATA/'backups').glob('legal-system-*.zip'),key=lambda x:x.stat().st_mtime,reverse=True) if (DATA/'backups').exists() else []
 backup_rows=''.join(f'<p><a href="/backup/file/{e(x.name)}">تنزيل {e(x.name)}</a> — {x.stat().st_size//1024} ك.ب</p>' for x in backups[:30]) or '<p class="muted">ستظهر النسخ التلقائية هنا بعد بدء التشغيل.</p>'
 body=f'<div class="card"><h2>النسخة الاحتياطية التلقائية</h2><p>ينشئ النظام نسخة كل ١٢ ساعة تشمل قاعدة البيانات والمرفقات، ويحتفظ بآخر ٣٠ نسخة.</p><a class="btn" href="/backup/full">تنزيل نسخة كاملة يدوياً</a>{backup_rows}</div><div class="card"><h2>استعادة قاعدة بيانات</h2><p>الاستعادة تستبدل قاعدة البيانات الحالية. تُنشأ نسخة من الحالة الحالية تلقائياً قبل الاستبدال.</p><form method="post" action="/restore" enctype="multipart/form-data">{token(r)}<label>ملف النسخة الاحتياطية</label><input type="file" name="file" accept=".db,.sqlite,.sqlite3,.zip" required><br><br><label><input style="width:auto" type="checkbox" name="confirm" value="yes" required> أؤكد استبدال قاعدة البيانات الحالية بالنسخة المرفوعة</label><br><br><button>التحقق والاستعادة</button></form></div>'
 return page(r,'النسخ الاحتياطي واستعادة البيانات',body,u)

@app.get('/backup')
def backup(r:Request):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 fd,temp_name=tempfile.mkstemp(prefix='legal-backup-',suffix='.sqlite3',dir=DATA)
 os.close(fd);target_path=Path(temp_name)
 try:
  target=sqlite3.connect(str(target_path))
  with db() as source:
   audit(source,u['username'],'تنزيل نسخة احتياطية')
   source.commit()
   source.backup(target)
  target.close()
  data=target_path.read_bytes()
 finally:
  target_path.unlink(missing_ok=True)
 stamp=datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
 return StreamingResponse(io.BytesIO(data),media_type='application/vnd.sqlite3',headers={'Content-Disposition':f'attachment; filename="legal-system-{stamp}.sqlite3"','Content-Length':str(len(data))})

@app.get('/backup/file/{filename}')
def download_backup(r:Request,filename:str):
 u=user(r)
 if not u or u['role']!='admin' or Path(filename).name!=filename:raise HTTPException(404)
 path=DATA/'backups'/filename
 if not path.is_file():raise HTTPException(404)
 return FileResponse(path,filename=filename,media_type='application/zip')

@app.get('/backup/full')
def full_backup(r:Request):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 folder=DATA/'backups';folder.mkdir(parents=True,exist_ok=True)
 stamp=datetime.datetime.now().strftime('%Y%m%d-%H%M%S');target_path=DATA/('snapshot-'+secrets.token_hex(6)+'.sqlite3');out=folder/f'legal-system-manual-{stamp}.zip'
 try:
  with db() as source:
   audit(source,u['username'],'تنزيل نسخة كاملة يدوية');source.commit()
   target=sqlite3.connect(str(target_path));source.backup(target);target.close()
  with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
   z.write(target_path,'legal.db')
   attachment_dir=DATA/'attachments'
   if attachment_dir.exists():
    for item in attachment_dir.iterdir():
     if item.is_file():z.write(item,'attachments/'+item.name)
  return FileResponse(out,filename=out.name,media_type='application/zip')
 finally:target_path.unlink(missing_ok=True)

@app.post('/restore')
async def restore(r:Request):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin' or f.get('confirm')!='yes':raise HTTPException(403)
 file=f.get('file')
 if not file or not getattr(file,'filename',''):raise HTTPException(400,'اختر ملف قاعدة بيانات')
 payload=await file.read(100*1024*1024+1)
 if len(payload)>100*1024*1024:raise HTTPException(413,'حجم الملف يتجاوز 100 ميغابايت')
 candidate=DATABASE_PATH.parent/('restore-'+secrets.token_hex(8)+'.sqlite3')
 backup_path=DATA/('before-restore-'+datetime.datetime.now().strftime('%Y%m%d-%H%M%S')+'.sqlite3')
 attach_payload=[]
 try:
  if str(getattr(file,'filename','')).lower().endswith('.zip'):
   with zipfile.ZipFile(io.BytesIO(payload)) as archive:
    names=archive.namelist()
    if 'legal.db' not in names or any(Path(n).is_absolute() or '..' in Path(n).parts for n in names):raise HTTPException(400,'الملف المضغوط غير صالح')
    if sum(x.file_size for x in archive.infolist())>100*1024*1024:raise HTTPException(413,'حجم محتوى النسخة يتجاوز 100 ميغابايت')
    candidate.write_bytes(archive.read('legal.db'))
    attach_payload=[(Path(n).name,archive.read(n)) for n in names if n.startswith('attachments/') and len(Path(n).parts)==2 and not n.endswith('/')]
  else:candidate.write_bytes(payload)
  checkdb=sqlite3.connect(candidate)
  ok=checkdb.execute('PRAGMA integrity_check').fetchone()[0]=='ok'
  tables={x[0] for x in checkdb.execute("SELECT name FROM sqlite_master WHERE type='table'")}
  checkdb.close()
  if not ok or not {'users','records','audit'}.issubset(tables):raise HTTPException(400,'الملف غير صالح أو لا يحتوي جداول النظام المطلوبة')
  automatic_backup()
  with db() as current:
   dest=sqlite3.connect(backup_path);current.backup(dest);dest.close()
  os.replace(candidate,DATABASE_PATH)
  if str(getattr(file,'filename','')).lower().endswith('.zip'):
   stage=DATA/('attachments-restore-'+secrets.token_hex(6));stage.mkdir()
   for name,data in attach_payload:(stage/name).write_bytes(data)
   olddir=DATA/'attachments';
   if olddir.exists():shutil.rmtree(olddir)
   os.replace(stage,olddir)
  with db() as restored:audit(restored,u['username'],'استعادة قاعدة بيانات من نسخة احتياطية')
 except HTTPException:
  raise
 except Exception as ex:
  raise HTTPException(500,'تعذرت استعادة النسخة؛ بقيت قاعدة البيانات الأصلية دون تغيير') from ex
 finally:
  if candidate.exists():candidate.unlink()
 return RedirectResponse('/data-management',303)

with db() as c:
 c.executescript('''CREATE TABLE IF NOT EXISTS feedback(id INTEGER PRIMARY KEY, actor TEXT, section TEXT, kind TEXT, note TEXT, rating INTEGER, status TEXT DEFAULT 'جديدة'); CREATE TABLE IF NOT EXISTS attachments(id INTEGER PRIMARY KEY, record_id INTEGER, filename TEXT, stored TEXT);''')
from fastapi.responses import FileResponse
@app.get('/feedback')
def feedback(r:Request):
 u=user(r)
 if not u:return RedirectResponse('/login',303)
 b=f'<form class="panel" method="post">{token(r)}{select("section","القسم",sections)}{select("kind","نوع الملاحظة",{x:x for x in ["تطوير مقترح","مشكلة تقنية","تحسين التصميم","إضافة خاصية"]})}<label>الملاحظة</label><textarea required name="note" rows="5"></textarea>{field("subject","عنوان الملاحظة")}{select("priority","الأولوية",{a:a for a in ["عادية","متوسطة","عالية","حرجة"]})}{select("rating","التقييم",{"0":"اختياري",**{str(i):"★"*i for i in range(1,6)}})}<br><br><button>إرسال الملاحظة</button></form>'
 with db() as c: rr=c.execute('SELECT * FROM feedback WHERE actor=? OR ?=\'admin\' ORDER BY id DESC',(u['username'],u['role'])).fetchall()
 for x in rr:
  b+=f'<div class="card"><b>{e(x["kind"])} — {e(sections.get(x["section"]))}</b><p><b>FB-{x["id"]:05} | {e(x["subject"])}</b> | {e(x["priority"])} | {e(x["stamp"])}</p><p>{e(x["note"])}</p><p>{e(x["reply"])}</p><p>{e(x["actor"])} | {e(x["rating"])}/5 | {e(x["status"])}</p>'
  if u['role']=='admin':b+=f'<form method="post" action="/feedback/{x["id"]}">{token(r)}{select("status","الحالة",{a:a for a in ["جديدة","قيد الدراسة","قيد التطوير","تم التنفيذ","مرفوض","طلب معلومات"]})}<label>الرد على الملاحظة</label><textarea name="reply"></textarea><button>تحديث</button></form>'
  b+='</div>'
 return page(r,'الملاحظات والمقترحات',b,u)
@app.post('/feedback')
async def feedbackpost(r:Request):
 u=user(r);f=await r.form();check(r,f)
 if not u or f.get('section') not in sections or f.get('rating') not in list('012345') or not str(f.get('note','')).strip():raise HTTPException(400)
 with db() as c:c.execute('INSERT INTO feedback(actor,section,kind,note,rating,subject,priority,stamp) VALUES(?,?,?,?,?,?,?,?)',(u['username'],f['section'],str(f.get('kind',''))[:100],str(f['note'])[:4000],int(f['rating']),str(f.get('subject',''))[:200],str(f.get('priority','عادية'))[:30],datetime.date.today().isoformat()));audit(c,u['username'],'إرسال ملاحظة / مقترح')
 return RedirectResponse('/feedback',303)
@app.post('/feedback/{i}')
async def feedbackstatus(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin' or f.get('status') not in ['جديدة','قيد الدراسة','قيد التطوير','تم التنفيذ','مرفوض','طلب معلومات']:raise HTTPException(403)
 with db() as c:c.execute('UPDATE feedback SET status=?,reply=? WHERE id=?',(f['status'],str(f.get('reply',''))[:4000],i));audit(c,u['username'],'تحديث الملاحظة '+str(i))
 return RedirectResponse('/feedback',303)
def can_add_attachments(u,x):
 if not u or x['status'] in ('معتمد','مرفوض','مكتمل','مغلق','أرشيف'):return False
 role=u['role'];st=x['status']
 if x['section']=='requests':
  if role=='department' and u['username']==x['creator'] and st in ('معاد لمقدم الطلب','معاد للتعديل'):return True
  if role=='dept_manager' and st=='بانتظار المدير المباشر':
   with db() as c:return bool(c.execute('SELECT 1 FROM users WHERE username=? AND manager_username=?',(x['creator'],u['username'])).fetchone())
  if role=='manager' and st in ('بانتظار مدير القسم','بانتظار مراجعة مدير القسم'):return True
  if role=='specialist' and u['username']==x['owner'] and st in ('بانتظار الموظف المختص','معاد للموظف المختص'):return True
  return False
 current={'بانتظار المدير المباشر':'dept_manager','بانتظار مدير القسم':'manager','بانتظار مدير الإدارة':'director','بانتظار الإدارة المختصة':'department','بانتظار المالية':'finance','قيد التنفيذ':'finance','معاد للتعديل':'specialist','مسودة':'specialist'}
 if st in ('قيد العمل','قضية قيد المداولة','قفل باب المرافعة','تم صدور حكم ابتدائي','مطلوب إعداد مذكرة الاستئناف') and role=='specialist':return u['username']==x['owner']
 if st in ('جديد','بانتظار مدير القسم') and role=='manager':return True
 if role in ('department','dept_manager') and x['section']=='cases' and st=='بانتظار الإدارة المختصة':
  if u['department']!=x['department'] or not u['email']:return False
  if str(x['contact'] or '').isdigit():
   with db() as c:return bool(c.execute('SELECT 1 FROM department_contacts WHERE id=? AND department=? AND email=? AND active=1',(str(x['contact']),x['department'],u['email'])).fetchone())
  return u['email'] in str(x['contact_snapshot'] or '')
 if role=='specialist' and u['username']==x['owner'] and st in ('قيد متابعة الموظف المختص','قيد التنفيذ'):return True
 target=current.get(st)
 if target==role:
  if role=='department':
   if u['department']!=x['department'] or not u['email']:return False
   if str(x['contact'] or '').isdigit():
    with db() as c:return bool(c.execute('SELECT 1 FROM department_contacts WHERE id=? AND department=? AND email=? AND active=1',(str(x['contact']),x['department'],u['email'])).fetchone())
   return u['email'] in str(x['contact_snapshot'] or '')
  if role=='finance':return True
  if role=='specialist':return u['username']==x['owner']
  return True
 return False

@app.post('/attachment/{i}')
async def upload(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 contact_case=any(x['id']==i and x['section']=='cases' and u['role'] in ('department','dept_manager') and x['department']==u['department'] and (u['email'] and u['email'] in str(x['contact_snapshot'] or '')) for x in rows(u)) if u else False
 target=next((x for x in rows(u) if x['id']==i),None) if u else None
 if not target or (not permitted(u,target['section'],'update') and not (target['section']=='cases' and can_add_attachments(u,target))) or not can_add_attachments(u,target):raise HTTPException(403)
 files=f.getlist('files') or ([f.get('file')] if f.get('file') else [])
 with db() as c:
  for file in files:
   name=Path(getattr(file,'filename','')).name
   if Path(name).suffix.lower() not in ('.pdf','.doc','.docx','.xls','.xlsx','.png','.jpg','.jpeg'):raise HTTPException(400,'نوع الملف غير مسموح')
   data=await file.read(10*1024*1024+1)
   if len(data)>10*1024*1024:raise HTTPException(413)
   folder=DATA/'attachments';folder.mkdir(exist_ok=True); stored=secrets.token_hex(24);(folder/stored).write_bytes(data)
   c.execute('INSERT INTO attachments(record_id,filename,stored) VALUES(?,?,?)',(i,name,stored));audit(c,u['username'],f'إرفاق مستند للقيد {i}')
 return RedirectResponse('/record/'+str(i),303)
@app.get('/download/{i}')
def download(r:Request,i:int):
 u=user(r)
 with db() as c:x=c.execute('SELECT * FROM attachments WHERE id=?',(i,)).fetchone()
 if not u or not x or not any(a['id']==x['record_id'] for a in rows(u)):raise HTTPException(404)
 return FileResponse(DATA/'attachments'/x['stored'],filename=x['filename'],media_type='application/octet-stream',headers={'X-Content-Type-Options':'nosniff'})

import json
labels={'cases':'إضافة قضية','hearings':'إضافة جلسة','judgments':'إضافة حكم','requests':'إرسال طلب خدمة تقاضي','memos':'إيداع مذكرة','settlements':'إضافة تسوية / صلح','execution':'إضافة طلب تنفيذ'}
regions=['الرياض','القصيم','مكة المكرمة','المدينة المنورة','الشرقية','عسير','تبوك','حائل','الحدود الشمالية','جازان','نجران','الباحة','الجوف']
courts={'المحكمة العامة':['الدائرة الحقوقية','الدائرة العقارية','الدائرة المرورية'],
'المحكمة العمالية':['الدائرة العمالية العامة','دائرة العمالة المنزلية','دائرة التأمينات الاجتماعية'],
'المحكمة التجارية':['دائرة المنازعات التجارية','دائرة منازعات الشركات','دائرة الإفلاس','دائرة الملكية الفكرية','التحكيم التجاري'],
'وزارة التجارة':['لجنة النظر في مخالفات نظام مكافحة الغش التجاري','لجنة النظر في مخالفات نظام العلامات التجارية','لجنة النظر في مخالفات نظام البيانات التجارية','لجنة النظر في مخالفات نظام التجارة الإلكترونية','لجنة النظر في مخالفات نظام المعادن الثمينة والأحجار الكريمة','لجنة النظر في مخالفات نظام مكافحة التستر','لجنة النظر في مخالفات نظام البيع بالتقسيط','لجنة النظر في مخالفات نظام السجل التجاري والأسماء التجارية'],
'أخرى':[],
'المحكمة الجزائية':['دائرة القصاص والحدود','الدائرة التعزيرية','دائرة قضايا الأحداث'],
'محكمة التنفيذ':['دائرة التنفيذ','دائرة منازعات التنفيذ'],
'محكمة الاستئناف':['الدائرة الحقوقية','الدائرة الجزائية','الدائرة التجارية','الدائرة العمالية'],
'المحكمة العليا':['الدائرة الحقوقية','الدائرة الجزائية','الدائرة التجارية','الدائرة العمالية'],
'المحكمة الإدارية (ديوان المظالم)':['دائرة الدعاوى الإدارية','دائرة دعاوى إلغاء القرارات الإدارية','دائرة دعاوى التعويض','دائرة منازعات العقود الإدارية','دائرة الدعاوى التأديبية'],
'محكمة الاستئناف الإدارية':['دائرة الاستئناف الإدارية'],'المحكمة الإدارية العليا':['دائرة المحكمة الإدارية العليا'],'محكمة التنفيذ الإدارية':['دائرة التنفيذ الإدارية'],
'لجنة المنازعات المصرفية':['لجنة الفصل في المنازعات المصرفية','اللجنة الاستئنافية للمنازعات المصرفية'],
'لجنة المنازعات التمويلية':['لجنة الفصل في المخالفات والمنازعات التمويلية','اللجنة الاستئنافية للمخالفات والمنازعات التمويلية'],
'لجان المنازعات التأمينية':['لجان الفصل في المنازعات والمخالفات التأمينية','اللجنة الاستئنافية للمنازعات والمخالفات التأمينية'],
'لجان منازعات الأوراق المالية':['لجنة الفصل في منازعات الأوراق المالية','لجنة الاستئناف في منازعات الأوراق المالية'],
'اللجان الزكوية والضريبية والجمركية':['دوائر الفصل في المنازعات الزكوية','دوائر الفصل في منازعات ضريبة الدخل','دوائر الفصل في منازعات ضريبة القيمة المضافة','دوائر الفصل في منازعات الضريبة الانتقائية','دوائر الفصل في المنازعات الجمركية','الدوائر الاستئنافية'],
'اللجان الأخرى':['لجنة النظر في مخالفات نظام المنافسة','لجنة النظر في مخالفات نظام حماية حقوق المؤلف','لجنة النظر في مخالفات نظام المطبوعات والنشر','لجنة النظر في مخالفات نظام مزاولة المهن الصحية','لجنة النظر في مخالفات نظام المؤسسات الصحية الخاصة','لجنة النظر في مخالفات نظام الغذاء','لجنة النظر في مخالفات نظام الأعلاف','لجنة النظر في مخالفات نظام البيئة','لجنة النظر في مخالفات نظام العمل','لجنة النظر في مخالفات نظام السياحة','لجنة النظر في مخالفات نظام الوساطة العقارية','لجنة النظر في مخالفات نظام المساهمات العقارية','لجنة النظر في مخالفات نظام الشركات','لجنة النظر في مخالفات نظام المحاماة','لجنة النظر في مخالفات نظام التوثيق','لجنة النظر في مخالفات نظام النقل','لجنة النظر في مخالفات نظام الاتصالات وتقنية المعلومات','لجنة النظر في مخالفات نظام الكهرباء','لجنة النظر في مخالفات نظام الدفاع المدني','لجان النظر في التظلمات من المخالفات البلدية','لجنة النظر في تظلمات المتنافسين والمتعاقدين مع الجهات الحكومية','لجنة النظر في مخالفات المتنافسين والمتعاقدين مع الجهات الحكومية'],
'الشرطة':['شرطة منطقة '+x for x in regions]+['شرطة المحافظة','مركز الشرطة','إدارة التحريات والبحث الجنائي','إدارة الأدلة الجنائية','إدارة دوريات الأمن','إدارة المرور','إدارة مكافحة المخدرات','إدارة أمن الطرق','إدارة أمن وحماية المنشآت','القوات الخاصة للأمن البيئي','إدارة التوقيف'],
'النيابة العامة':['نيابة منطقة '+x for x in regions]+['نيابة المحافظة','دائرة الاعتداء على النفس','دائرة الاعتداء على المال','دائرة جرائم العرض والأخلاق','دائرة جرائم المخدرات والمؤثرات العقلية','دائرة الجرائم المعلوماتية','دائرة الجرائم الاقتصادية','دائرة جرائم الاحتيال المالي','دائرة جرائم غسل الأموال','دائرة جرائم الوظيفة العامة','دائرة قضايا الأحداث','دائرة قضايا الأسرة والأحداث','دائرة الادعاء العام','دائرة الرقابة على السجون ودور التوقيف'],
'الدفاع المدني':['مديرية الدفاع المدني بمنطقة '+x for x in regions]+['إدارة الدفاع المدني بالمحافظة','مركز الدفاع المدني','إدارة السلامة','قسم التراخيص','قسم التفتيش والرقابة','قسم التحقيق في الحوادث','لجنة النظر في المخالفات']}
with db() as c:
 for k,t in [('court','TEXT'),('subcourt','TEXT'),('circuit','TEXT'),('claim','REAL'),('award','REAL'),('saving','REAL'),('finality','TEXT'),('parent_id','INTEGER'),('deleted','INTEGER DEFAULT 0'),('party_role','TEXT'),('hearing_mode','TEXT'),('hearing_place','TEXT')]:
  if k not in [x[1] for x in c.execute('PRAGMA table_info(records)')]:c.execute(f'ALTER TABLE records ADD COLUMN {k} {t}')
 for k,t in [('serial_no','INTEGER'),('collection_reason_other','TEXT'),('region','TEXT'),('city','TEXT'),('contact_snapshot','TEXT'),('department_snapshot','TEXT'),('requirements','TEXT'),('legal_opinion','TEXT'),('recommendation','TEXT'),('manager_notes','TEXT'),('requirements_due','TEXT'),('amount_unknown','INTEGER DEFAULT 0'),('financial_obligation','INTEGER DEFAULT 0'),('exec_direction','TEXT'),('exec_source','TEXT'),('exec_reference','TEXT'),('instrument_type','TEXT'),('judgment_text','TEXT'),('judgment_date','TEXT'),('objection_deadline','TEXT'),('execution_court','TEXT'),('full_name','TEXT'),('manager_username','TEXT')]:
  if k not in [x[1] for x in c.execute('PRAGMA table_info(records)')]:c.execute(f'ALTER TABLE records ADD COLUMN {k} {t}')
 for k,t in [('full_name','TEXT'),('manager_username','TEXT')]:
  if k not in [x[1] for x in c.execute('PRAGMA table_info(users)')]:c.execute(f'ALTER TABLE users ADD COLUMN {k} {t}')
 c.execute('CREATE TABLE IF NOT EXISTS departments(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, active INTEGER NOT NULL DEFAULT 1)')
 c.execute('CREATE TABLE IF NOT EXISTS approval_history(id INTEGER PRIMARY KEY, record_id INTEGER NOT NULL, actor TEXT NOT NULL, action TEXT NOT NULL, note TEXT, stamp TEXT NOT NULL)')
 c.execute('CREATE TABLE IF NOT EXISTS hearing_alerts(record_id INTEGER NOT NULL, alert_date TEXT NOT NULL, PRIMARY KEY(record_id,alert_date))')
 for row in c.execute("SELECT DISTINCT department FROM users WHERE department!='' UNION SELECT DISTINCT department FROM department_contacts WHERE department!=''").fetchall():
  c.execute('INSERT OR IGNORE INTO departments(name) VALUES(?)',(row[0],))
 c.execute('CREATE TABLE IF NOT EXISTS permissions(username TEXT, section TEXT, action TEXT, enabled INTEGER, PRIMARY KEY(username,section,action))')
try:
 saved_courts=json.loads(setting('courts_json',''))
 if isinstance(saved_courts,dict) and saved_courts:courts=saved_courts
except Exception:pass
def permitted(u,s,a):
 if s not in sections:return False
 if s=='judgments' and a=='create':return False
 if u['role']=='admin':return True
 if u['role']=='dept_manager' and s=='requests' and a=='create':return True
 if u['role']=='department' and s=='cases':return a=='view' or (a=='create' and u['department']=='الموارد البشرية')
 if u['role']=='dept_manager' and s not in ('requests','cases'):return False
 if u['role']=='dept_manager' and s=='cases':return a=='view'
 if u['role']=='department' and s not in ('requests','settlements','execution'):return False
 defaults={
  'dept_manager':{'requests':{'view','create','update'}},
  'director':{'cases':{'view','create','update'},'hearings':{'view','create','update'},'judgments':{'view','create','update'},'deadlines':{'view','update'},'requests':{'view','update'},'memos':{'view','update'},'settlements':{'view','update'},'execution':{'view','update'},'archive':{'view'}},
  'manager':{'cases':{'view','create','update'},'hearings':{'view','update'},'judgments':{'view','update'},'deadlines':{'view','update'},'requests':{'view','update'},'memos':{'view','update'},'settlements':{'view','update'},'execution':{'view','update'},'archive':{'view'}},
  'specialist':{k:{'view','create','update'} for k in ('cases','hearings','judgments','deadlines','requests','memos','settlements','execution','archive')},
  'department':{'requests':{'view','create','update'},'settlements':{'view','create','update'},'execution':{'view','create','update'}},'dept_manager':{'requests':{'view','create','update'}},
  'finance':{'execution':{'view','update'},'settlements':{'view','update'}}}
 if u['role']=='finance' and s not in ('execution','settlements'):return False
 with db() as c:x=c.execute('SELECT enabled FROM permissions WHERE username=? AND section=? AND action=?',(u['username'],s,a)).fetchone()
 return bool(x[0]) if x else a in defaults.get(u['role'],{}).get(s,set())
@app.get('/permissions')
def permissions(r:Request,q:str=''):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 defaults={
  'dept_manager':{'requests':{'view','create','update'}},
  'director':{'cases':{'view','create','update'},'hearings':{'view','create','update'},'judgments':{'view','create','update'},'deadlines':{'view','update'},'requests':{'view','update'},'memos':{'view','update'},'settlements':{'view','update'},'execution':{'view','update'},'archive':{'view'}},
  'manager':{'cases':{'view','create','update'},'hearings':{'view','update'},'judgments':{'view','update'},'deadlines':{'view','update'},'requests':{'view','update'},'memos':{'view','update'},'settlements':{'view','update'},'execution':{'view','update'},'archive':{'view'}},
  'specialist':{k:{'view','create','update'} for k in ('cases','hearings','judgments','deadlines','requests','memos','settlements','execution','archive')},
  'department':{'requests':{'view','create','update'},'settlements':{'view','create','update'},'execution':{'view','create','update'}},'dept_manager':{'requests':{'view','create','update'}},
  'finance':{'execution':{'view','update'},'settlements':{'view','update'}}}
 action_labels={'view':'عرض','create':'إنشاء','update':'تعديل / إجراء'}
 with db() as c:
  people=c.execute("SELECT username,role,department,email,active FROM users WHERE role!='admin' AND (username LIKE ? OR role LIKE ? OR department LIKE ? OR email LIKE ?) ORDER BY department,role,username",tuple('%'+q+'%' for _ in range(4))).fetchall()
  overrides={(x['username'],x['section'],x['action']):x['enabled'] for x in c.execute('SELECT * FROM permissions')}
 body='<div class="card"><h2>مصفوفة الصلاحيات حسب الموظف</h2><p class="muted">اعرض صلاحيات كل مستخدم حسب الوحدة، وامنح أو أوقف صلاحية العرض أو الإنشاء أو التعديل. نطاق البيانات يظل مرتبطًا بدور الموظف وإدارته وتكليفه.</p><form method="get" class="toolbar">'+field('q','بحث باسم المستخدم أو الدور أو الإدارة',q)+'<button>بحث</button><a class="btn secondary" href="/permissions">مسح</a></form>'
 if not people:body+='<div class="empty-state">لا يوجد مستخدمون مطابقون</div>'
 for person in people:
  effective={}
  for sec in sections:
   for act in action_labels:
    val=overrides.get((person['username'],sec,act))
    effective[(sec,act)]=(bool(val) if val is not None else act in defaults.get(person['role'],{}).get(sec,set()))
  count=sum(effective.values())
  body+=f'<details class="card" open><summary><b>{e(person["username"])}</b> — {e(roles.get(person["role"],person["role"]))} | {e(person["department"] or "بدون إدارة")} | {count} صلاحية فعالة | {"نشط" if person["active"] else "موقوف"}</summary><div class="scroll"><table><thead><tr><th>الوحدة</th>'+''.join(f'<th>{label}</th>' for label in action_labels.values())+'</tr></thead><tbody>'
  for sec,label in sections.items():
   body+=f'<tr><td>{e(label)}</td>'
   for act,act_label in action_labels.items():
    enabled=effective[(sec,act)];overridden=(person['username'],sec,act) in overrides
    label_state=('مسموح' if enabled else 'موقوف')+(' • مخصص' if overridden else ' • حسب الدور')
    body+=f'<td><form method="post" action="/permissions" class="toolbar">{token(r)}<input type="hidden" name="username" value="{e(person["username"])}"><input type="hidden" name="section" value="{e(sec)}"><input type="hidden" name="action" value="{e(act)}"><input type="hidden" name="enabled" value="{"0" if enabled else "1"}"><button class="btn {"secondary" if enabled else "danger"}">{label_state}</button></form></td>'
   body+='</tr>'
  body+='</tbody></table></div></details>'
 body+='</div>'
 return page(r,'إدارة الصلاحيات',body,u)
@app.post('/permissions')
async def permissions_save(r:Request):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin' or f.get('section') not in sections or f.get('action') not in ('view','create','update') or f.get('enabled') not in ('0','1','default'):raise HTTPException(403)
 with db() as c:
  username=str(f.get('username',''))
  if not c.execute("SELECT 1 FROM users WHERE username=? AND role!='admin'",(username,)).fetchone():raise HTTPException(400,'المستخدم غير موجود أو لا يمكن تعديل صلاحياته')
  if f['enabled']=='default':c.execute('DELETE FROM permissions WHERE username=? AND section=? AND action=?',(username,f['section'],f['action']))
  else:c.execute('INSERT OR REPLACE INTO permissions VALUES(?,?,?,?)',(username,f['section'],f['action'],int(f['enabled'])))
  audit(c,u['username'],'تعديل صلاحية '+username+' — '+sections[f['section']]+' — '+f['action'])
 return RedirectResponse('/permissions',303)
def extra(s,u=None):
 if s=='cases':
  hr=''
  if u and u['role']=='department' and u['department']=='الموارد البشرية':
   hr=field('employee_no','الرقم الوظيفي')+select('employee_status','حالة الموظف',{'':'اختر الحالة','على رأس العمل':'على رأس العمل','استقالة':'استقالة','انتهاء العقد':'انتهاء العقد','مسائل قانونية':'مسائل قانونية','انقطاع عن العمل':'انقطاع عن العمل','أخرى':'أخرى'})+field('eos_amount','المبلغ المستحق لمكافأة نهاية الخدمة (ريال)',typ='number')
  return select('party_role','الصفة',{'مدعي':'مدعي','مدعى عليه':'مدعى عليه','مراجعة':'مراجعة','أخرى':'أخرى'})+field('other_party','الطرف الآخر')+field('city','المدينة')+field('category_other','تحديد التصنيف عند اختيار أخرى')+select('court','الجهة القضائية',{'':'اختر الجهة',**{x:x for x in courts}})+field('court_other','تحديد الجهة القضائية الأخرى')+select('subcourt','الدائرة / اللجنة',{'':'اختر الجهة القضائية أولاً'})+field('circuit','رقم الدائرة')+field('claim','مبلغ المطالبة (ريال)',typ='number')+hr+f'<script>const m={json.dumps(courts,ensure_ascii=False)};const a=document.querySelector("[name=court]"),b=document.querySelector("[name=subcourt]"),o=document.querySelector("[name=court_other]");function syncCourt(){{const other=a.value==="أخرى";o.closest(".field").style.display=other?"":"none";o.required=other;b.closest(".field").style.display=other?"none":"";b.required=!other;b.replaceChildren(new Option("اختر الدائرة / اللجنة",""),...(m[a.value]||[]).map(x=>new Option(x,x)));if(other)b.value=""}}a.onchange=syncCourt;syncCourt();</script>'
 if s=='settlements':return contact_fields()
 if s=='requests':
  return select('region','المنطقة',{'':'اختر المنطقة',**{x:x for x in regions}})+field('city','المدينة')+field('opponent_name','اسم المدعى عليه')+field('identity_no','رقم السجل التجاري / رقم الهوية')+select('relationship','طبيعة العلاقة',{'':'اختر طبيعة العلاقة','مورد':'مورد','متعهد خدمة':'متعهد خدمة','موظف':'موظف','مستأجر':'مستأجر','موجر':'موجر','أخرى':'أخرى'})+field('relationship_other','تحديد طبيعة العلاقة عند اختيار أخرى')
 if s=='hearings':return field('hearing_time','وقت الجلسة',typ='time')+select('hearing_mode','طريقة الحضور',{'حضوري':'حضوري','عن بعد':'عن بعد'})+field('hearing_place','مكان الجلسة')+field('hearing_link','رابط الجلسة')+f'<script>const mode=document.querySelector("[name=hearing_mode]");mode.onchange=()=>{{document.querySelector("[name=hearing_place]").closest(".field").style.display=mode.value==="حضوري"?"":"none";document.querySelector("[name=hearing_link]").closest(".field").style.display=mode.value==="عن بعد"?"":"none"}};mode.onchange()</script>'
 if s=='execution':return ''
 if s=='judgments':return field('claim','مبلغ المطالبة',typ='number')+field('award','مبلغ الحكم',typ='number')+select('finality','درجة الحكم',{'ابتدائي':'ابتدائي','نهائي':'نهائي'})
 return ''
def save_extra(c,i,s,f,u):
 save_v5(c,i,s,f,u)
 if s=='cases':
  if f.get('category')=='أخرى' and not str(f.get('category_other','')).strip():raise HTTPException(400,'أدخل التصنيف عند اختيار أخرى')
  if f.get('category')=='أخرى':c.execute('UPDATE records SET category=?,category_other=? WHERE id=?',(str(f.get('category_other','')).strip(),str(f.get('category_other','')).strip(),i))
  court_choice=f.get('court','');court=str(f.get('court_other','')).strip() if court_choice=='أخرى' else court_choice;sub='' if court_choice=='أخرى' else f.get('subcourt','')
  if not court or (court_choice!='أخرى' and (court_choice not in courts or sub not in courts[court_choice])):raise HTTPException(400,'اختر الجهة والدائرة / اللجنة')
  department=u['department'] if u['role']=='department' else str(f.get('department','')).strip()
  con=c.execute('SELECT name,email FROM department_contacts WHERE id=? AND department=? AND active=1',(str(f.get('contact','')),department)).fetchone()
  if not department or not con:raise HTTPException(400,'اختر الإدارة المختصة وضابط اتصال نشطاً تابعاً لها')
  requirements_due=str(f.get('requirements_due','')).strip()
  if not department or not con:raise HTTPException(400,'اختر الإدارة المختصة وضابط اتصال نشطاً تابعاً لها')
  c.execute('UPDATE records SET court=?,subcourt=?,circuit=?,party_role=?,claim=?,contact=?,contact_snapshot=?,department=?,department_snapshot=?,requirements_due=?,employee_no=?,employee_status=?,eos_amount=?,other_party=?,city=? WHERE id=?',(court,sub,f.get('circuit',''),f.get('party_role',''),float(f.get('claim') or 0),str(f.get('contact')),con['name']+' | '+con['email'],department,department,requirements_due,f.get('employee_no','') if u['department']=='الموارد البشرية' else None,f.get('employee_status','') if u['department']=='الموارد البشرية' else None,float(f.get('eos_amount') or 0) if u['department']=='الموارد البشرية' else None,str(f.get('other_party','')).strip(),str(f.get('city','')).strip(),i))
 if s=='requests':
  department=u['department']
  creator=c.execute('SELECT manager_username FROM users WHERE username=?',(u['username'],)).fetchone()
  direct=creator['manager_username'] if creator else ''
  if not department:raise HTTPException(400,'إدارة مقدم الطلب غير محددة؛ راجع مسؤول النظام')
  region=str(f.get('region','')).strip();city=str(f.get('city','')).strip()

  relation=str(f.get('relationship','')).strip()
  if relation and relation not in ('مورد','متعهد خدمة','موظف','مستأجر','موجر','أخرى'):raise HTTPException(400,'حدد طبيعة العلاقة')
  if relation=='أخرى' and not str(f.get('relationship_other','')).strip():raise HTTPException(400,'حدد طبيعة العلاقة عند اختيار أخرى')
  c.execute('UPDATE records SET region=?,city=?,department_snapshot=?,manager_username=?,other_requests=?,opponent_name=?,identity_no=?,relationship=?,relationship_other=? WHERE id=?',(region,city,department,direct,str(f.get('other_requests','')).strip(),str(f.get('opponent_name','')).strip(),str(f.get('identity_no','')).strip(),relation,str(f.get('relationship_other','')).strip(),i))
 if s=='settlements':
  department=str(f.get('department','')).strip();con=c.execute('SELECT name,email FROM department_contacts WHERE id=? AND department=? AND active=1',(str(f.get('contact','')),department)).fetchone()
  if not department or not con:raise HTTPException(400,'اختر الإدارة وضابط الاتصال التابع لها')
  c.execute('UPDATE records SET contact=?,contact_snapshot=?,department_snapshot=?,amount_unknown=?,financial_obligation=? WHERE id=?',(str(f.get('contact')),con['name']+' | '+con['email'],department,1 if f.get('amount_unknown') else 0,1 if f.get('financial_obligation') else 0,i))
 if s=='execution' and f.get('exec_kind')=='collection':
  direction='للشركة';source='تحصيل ودي';department=str(f.get('department','')).strip();contact_id=str(f.get('contact','')).strip()
  con=c.execute('SELECT name,email FROM department_contacts WHERE id=? AND department=? AND active=1',(contact_id,department)).fetchone()
  if not department or not con:raise HTTPException(400,'اختر الإدارة المعنية وضابط اتصال نشطاً تابعاً لها')
  amount=float(f.get('amount') or 0);received=float(f.get('received') or 0)
  if amount<=0:raise HTTPException(400,'المبلغ المستحق يجب أن يكون أكبر من صفر')
  c.execute('UPDATE records SET exec_kind=?,exec_direction=?,exec_source=?,debtor=?,debtor_type=?,debtor_identifier=?,collection_reason=?,received=?,remaining_due=?,contact=?,contact_snapshot=?,department_snapshot=?,department=?,owner=? WHERE id=?',('collection',direction,source,str(f.get('debtor','')).strip(),(str(f.get('debtor_type_other','')).strip() if f.get('debtor_type')=='أخرى' else str(f.get('debtor_type',''))),str(f.get('debtor_identifier','')).strip(),(str(f.get('collection_reason_other','')).strip() if f.get('collection_reason')=='أخرى' else str(f.get('collection_reason',''))),received,str(f.get('remaining_due','')),contact_id,con['name']+' | '+con['email'],department,department,u['username'],i))
 elif s=='execution':
  direction=str(f.get('exec_direction',''));source=str(f.get('exec_source',''))
  if direction not in ('للشركة','ضد الشركة') or source not in ('حكم قضائي نهائي','عقد إيجار موحد','سند لأمر','شيك','عقد موثق','محضر صلح','أخرى'):raise HTTPException(400,'حدد اتجاه التنفيذ ومصدره')
  parent=None;reference=str(f.get('exec_reference','')).strip();amount=float(f.get('amount') or 0);judgment_date=str(f.get('judgment_date',''));execution_court=str(f.get('execution_court',''))[:250];department=str(f.get('department',''))[:120]
  if source=='أخرى':source=str(f.get('exec_source_other','')).strip()
  if source=='حكم قضائي نهائي':
   parent=c.execute("SELECT c.*,j.id AS judgment_id,j.award AS judgment_award,j.finality AS judgment_finality,j.status AS judgment_status,j.title AS judgment_title,j.due AS judgment_due,j.judgment_date AS judgment_date FROM records c JOIN records j ON j.parent_id=c.id WHERE c.section='cases' AND j.section='judgments' AND c.case_no=? AND j.finality='نهائي' AND j.status='معتمد' ORDER BY j.id DESC LIMIT 1",(str(f.get('case_no','')).strip(),)).fetchone()
   if not parent:raise HTTPException(400,'لا توجد قضية مرتبطة بحكم نهائي معتمد بهذا الرقم')
   amount=float(parent['judgment_award'] or 0);reference=parent['judgment_title'] or '';judgment_date=parent['judgment_date'] or '';execution_court=parent['execution_court'] or '';department=parent['department'] or ''
  else:
   if direction=='ضد الشركة' and str(f.get('case_no','')).strip():
    parent=c.execute("SELECT * FROM records WHERE section='cases' AND case_no=? AND COALESCE(deleted,0)=0",(str(f.get('case_no','')).strip(),)).fetchone()
    if not parent:raise HTTPException(400,'رقم القضية غير موجود')
    amount=float(parent['claim'] or 0)
   if not reference:raise HTTPException(400,'رقم الحكم أو السند مطلوب')
   if amount<=0:raise HTTPException(400,'أدخل مبلغ السند التنفيذي')
  if amount<=0:raise HTTPException(400,'مبلغ الحكم النهائي غير مسجل أو يساوي صفراً')
  received=float(f.get('received') or 0) if direction=='للشركة' else 0
  if received<0 or received>amount:raise HTTPException(400,'المبلغ المحصل يجب أن يكون بين صفر والمبلغ المستحق')
  if direction=='ضد الشركة' and parent and source!='حكم قضائي نهائي':department=parent['department'] or department
  c.execute('UPDATE records SET exec_direction=?,exec_source=?,exec_reference=?,instrument_type=?,judgment_date=?,execution_court=?,amount=?,received=?,parent_id=?,department=?,owner=? WHERE id=?',(direction,source,reference,str(f.get('instrument_type','')),judgment_date,execution_court,amount,received,parent['id'] if parent else None,department,u['username'],i))
 if s=='judgments':
  claim=float(f.get('claim') or 0);award=float(f.get('award') or 0)
  if min(claim,award)<0:raise HTTPException(400)
  c.execute('UPDATE records SET claim=?,award=?,saving=?,finality=? WHERE id=?',(claim,award,claim-award,f.get('finality'),i))
 if s not in ('cases','requests','execution','settlements'):
  parent=c.execute("SELECT * FROM records WHERE section='cases' AND case_no=?",(f.get('case_no'),)).fetchone()
  if not parent or not permitted(u,'cases','view'):raise HTTPException(400,'رقم القضية غير موجود أو غير متاح')
  if s=='memos':c.execute('UPDATE records SET parent_id=?,department=? WHERE id=?',(parent['id'],parent['department'],i))
  elif s=='memos':c.execute('UPDATE records SET parent_id=?,due=? WHERE id=?',(parent['id'],parent['due'],i))
  else:c.execute('UPDATE records SET parent_id=? WHERE id=?',(parent['id'],i))
def transition(c,x,f,u):
 raw_action=str(f.get('action',''));status=raw_action;department=x['department'];title=x['title']
 deadline_judgment_action=(x['section']=='deadlines' and 'آخر موعد للاعتراض على الحكم الابتدائي' in str(x['title'] or '') and raw_action in ('استئناف القضية','إغلاق القضية'))
 if deadline_judgment_action:
  status='مكتمل' if raw_action=='استئناف القضية' else 'مغلق'
  c.execute('UPDATE records SET status=? WHERE id=?',(status,x['id']))
  parent=c.execute("SELECT * FROM records WHERE id=? AND section='cases'",(x['parent_id'],)).fetchone()
  if parent:
   judgment=c.execute("SELECT * FROM records WHERE section='judgments' AND finality='ابتدائي' AND status='معتمد' AND parent_id=? ORDER BY id DESC LIMIT 1",(parent['id'],)).fetchone()
   if raw_action=='استئناف القضية':
    c.execute("UPDATE records SET status='قضية قيد المداولة' WHERE id=?",(parent['id'],))
    c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],'استئناف القضية — إعادة القضية للمداولة',str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'),parent['owner']))
    if parent['owner']:
     body=f'تم اختيار استئناف القضية {parent["case_no"]}. أُعيدت إلى حالة قيد المداولة. أنشئ مذكرة الاستئناف من قسم المذكرات والاعتمادات واربطها برقم القضية.'
     c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(parent['owner'],'استئناف القضية وإعداد المذكرة',body,'/new/memos',datetime.datetime.now().isoformat(timespec='seconds')))
     specialist=c.execute('SELECT email FROM users WHERE username=?',(parent['owner'],)).fetchone()
     if specialist and specialist['email']:send_email(specialist['email'],'استئناف القضية وإعداد المذكرة',body)
   else:
    c.execute("UPDATE records SET status='مغلق' WHERE id=?",(parent['id'],))
    c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],'إغلاق القضية',str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'),parent['creator']))
    ensure_closed_case_archive(c,parent,u['username'],judgment)
    if judgment:
     result=f'منطوق الحكم: {judgment["judgment_text"] or "غير مدون"}؛ تاريخ الحكم: {judgment["judgment_date"] or "غير محدد"}؛ مبلغ الحكم: {format_money(judgment["award"])}.'
    else:result='تم إغلاق القضية بعد متابعة موعد الاعتراض.'
    outcome=f'القضية {parent["case_no"]} — {parent["title"]}. {result} النتيجة للعلم والاطلاع فقط.'
    recipients=c.execute("SELECT username,email FROM users WHERE role='department' AND department=? AND active=1",(parent['department'],)).fetchall()
    contacts=c.execute("SELECT email FROM department_contacts WHERE department=? AND active=1",(parent['department'],)).fetchall()
    sent=set()
    for recipient_row in recipients:
     if recipient_row['username']:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(recipient_row['username'],'نتيجة الحكم — للعلم والاطلاع',outcome,'/record/'+str(parent['id']),datetime.datetime.now().isoformat(timespec='seconds')))
     if recipient_row['email'] and recipient_row['email'] not in sent:
      send_email(recipient_row['email'],'نتيجة الحكم — للعلم والاطلاع',outcome);sent.add(recipient_row['email'])
    for contact_row in contacts:
     if contact_row['email'] and contact_row['email'] not in sent:
      send_email(contact_row['email'],'نتيجة الحكم — للعلم والاطلاع',outcome);sent.add(contact_row['email'])
 if x['section']=='requests':
  note=str(f.get('notes','')).strip();manager_note=str(f.get('manager_notes','') or f.get('notes','')).strip()
  recipient=''
  if status=='بانتظار المدير المباشر':recipient=x['manager_username'] or ''
  elif status=='بانتظار مدير القسم' or status=='بانتظار مراجعة مدير القسم':recipient='مدير قسم القضايا'
  elif status=='بانتظار الموظف المختص':recipient=str(f.get('assigned_owner','')).strip()
  elif status in ('معتمد','مرفوض','معاد لمقدم الطلب','الاستمرار في رفع قضية','الاستمرار في رفع دعوى','مغلق'):recipient=x['creator']
  elif status=='معاد للموظف المختص':recipient=x['owner']
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],status,manager_note or note,datetime.datetime.now().isoformat(timespec='seconds'),recipient))
  if status=='معاد لمقدم الطلب':
   creator=c.execute('SELECT email FROM users WHERE username=?',(x['creator'],)).fetchone()
   if creator and creator['email']:send_email(creator['email'],'أعيد طلبك للتعديل',f'أعيد الطلب {title}. السبب: {manager_note or note}')
  elif status=='بانتظار المدير المباشر':
   manager=c.execute('SELECT email FROM users WHERE username=?',(x['manager_username'],)).fetchone()
   if manager and manager['email']:send_email(manager['email'],'طلب خدمة تقاضي بانتظار موافقتك',f'أعيد إرسال الطلب {title} للمراجعة.')
  elif status=='مرفوض' and x['status']=='بانتظار المدير المباشر':
   creator=c.execute('SELECT email FROM users WHERE username=?',(x['creator'],)).fetchone()
   reason=manager_note or note
   if creator and creator['email']:send_email(creator['email'],'رفض طلب خدمة تقاضي',f'رُفض الطلب {title}. السبب: {reason}')
  elif status=='بانتظار الموظف المختص':
   assigned=str(f.get('assigned_owner','')).strip()
   if not c.execute("SELECT 1 FROM users WHERE username=? AND role='specialist' AND active=1",(assigned,)).fetchone():raise HTTPException(400,'الموظف المختص غير نشط أو غير متاح')
   c.execute('UPDATE records SET owner=? WHERE id=?',(assigned,x['id']))
   specialist=c.execute('SELECT email FROM users WHERE username=?',(assigned,)).fetchone()
   if specialist and specialist['email']:send_email(specialist['email'],'تم تكليفك بدراسة طلب خدمة تقاضي',f'تم تكليفك بالطلب: {title}.')
   contact=c.execute('SELECT email FROM department_contacts WHERE id=? AND active=1',(str(x['contact']),)).fetchone() if str(x['contact'] or '').isdigit() else None
   if contact and contact['email']:send_email(contact['email'],'طلب مستندات لقضية',f'بدأت دراسة الطلب {title}. يرجى تزويد فريق القضايا بالمستندات والتفاصيل المطلوبة.')
  elif status=='بانتظار مراجعة مدير القسم':notify_role(c,'manager',department,title)
  elif status=='معاد للموظف المختص':
   assigned=c.execute('SELECT email FROM users WHERE username=?',(x['owner'],)).fetchone()
   if assigned and assigned['email']:send_email(assigned['email'],'أعيد طلب خدمة التقاضي لاستكماله',f'الطلب {title} أعيد إليك. ملاحظات المدير: {manager_note}')
  elif status=='معتمد':
   creator=c.execute('SELECT email FROM users WHERE username=?',(x['creator'],)).fetchone()
   if creator and creator['email']:send_email(creator['email'],'اعتماد التوصية القانونية',f'اعتمد مدير القسم التوصية بشأن الطلب: {title}.')
   c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(x['creator'],'اعتماد التوصية القانونية',f'اعتمد مدير القسم التوصية بشأن الطلب: {title}. اختر الإجراء التالي.','/record/'+str(x['id']),datetime.datetime.now().isoformat(timespec='seconds')))
  elif status in ('الاستمرار في رفع قضية','الاستمرار في رفع دعوى','مغلق'):
   decision='اختار مقدم الطلب الاستمرار في رفع دعوى' if status in ('الاستمرار في رفع قضية','الاستمرار في رفع دعوى') else 'أغلق مقدم الطلب القضية'
   specialist=c.execute('SELECT email FROM users WHERE username=?',(x['owner'],)).fetchone() if x['owner'] else None
   if x['owner']:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(x['owner'],'قرار مقدم طلب خدمة التقاضي',f'{decision}: {title}.','/record/'+str(x['id']),datetime.datetime.now().isoformat(timespec='seconds')))
   if specialist and specialist['email']:send_email(specialist['email'],'قرار مقدم طلب خدمة التقاضي',f'{decision}: {title}.')
 if x['section']=='settlements':
  note=str(f.get('notes','')).strip();manager_note=str(f.get('manager_notes','') or f.get('notes','')).strip()
  recipient=''
  if status=='بانتظار المدير المباشر':recipient=x['manager_username'] or ''
  elif status=='بانتظار مدير القسم' or status=='بانتظار مراجعة مدير القسم':recipient='مدير قسم القضايا'
  elif status=='بانتظار الموظف المختص':recipient=str(f.get('assigned_owner','')).strip()
  elif status in ('معتمد','مرفوض','معاد لمقدم الطلب','الاستمرار في رفع قضية','مغلق'):recipient=x['creator']
  elif status=='معاد للموظف المختص':recipient=x['owner']
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],status,manager_note or note,datetime.datetime.now().isoformat(timespec='seconds'),recipient))
  if status=='بانتظار الإدارة المختصة':
   assigned=str(f.get('assigned_owner','')).strip()
   if not c.execute("SELECT 1 FROM users WHERE username=? AND role='specialist' AND active=1",(assigned,)).fetchone():raise HTTPException(400,'عضو فريق القضايا المختار غير نشط أو غير متاح')
   c.execute('UPDATE records SET owner=? WHERE id=?',(assigned,x['id']))
   specialist=c.execute('SELECT email FROM users WHERE username=?',(assigned,)).fetchone()
   if specialist and specialist['email']:send_email(specialist['email'],'تكليف بمتابعة تسوية / صلح',f'تم تكليفك بمتابعة الطلب: {title}.')
  elif status=='بانتظار المالية':pass
  elif status=='مكتمل':
   if x['financial_obligation'] and u['role'] not in ('finance','admin') and u['department']!='المالية':raise HTTPException(400,'يتطلب الطلب اعتماد المالية قبل إقفاله')
   notify_role(c,'specialist',department,title+' — اكتمل مسار التسوية')
  elif status=='مرفوض':notify_role(c,'specialist',department,title+' — رُفض طلب التسوية: '+(manager_note or note))
 if x['section']=='cases':
  department_return=None
  if status=='تم تزويد المستندات':
   assigned=c.execute("SELECT username,role FROM users WHERE username=? AND active=1",(x['owner'],)).fetchone() if x['owner'] else None
   department_return=x['owner'] if assigned and assigned['role']=='specialist' else 'مدير قسم القضايا'
  recipient={'اعتماد التكليف':str(f.get('assigned_owner','')).strip(),'مرفوض':x['creator'],'تم تزويد المستندات':department_return or '','بانتظار مدير القسم':'مدير قسم القضايا','صدور حكم ابتدائي':'مدير قسم القضايا','تسجيل حكم نهائي':'مدير قسم القضايا','بانتظار مدير الإدارة':'مدير إدارة الشؤون القانونية','مطلوب إعداد مذكرة الاستئناف':x['owner'],'معتمد':'الإدارة المعنية'}.get(status,'')
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],status,str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'),recipient))
  if status=='تم تزويد المستندات':
   assigned=c.execute("SELECT username,role,email FROM users WHERE username=? AND active=1",(x['owner'],)).fetchone() if x['owner'] else None
   if assigned and assigned['role']=='specialist':
    c.execute("UPDATE records SET status='قيد العمل' WHERE id=?",(x['id'],))
    if assigned['email']:send_email(assigned['email'],'اكتملت مستندات القضية',f'أرفقت الإدارة المختصة المستندات المطلوبة للقضية {x["case_no"]} — {title}.')
    notify_role(c,'specialist',department,title+' — اكتملت المستندات الأولية')
   else:
    c.execute("UPDATE records SET status='بانتظار مدير القسم' WHERE id=?",(x['id'],));notify_role(c,'manager',department,title+' — اكتملت المستندات الأولية')
  elif status=='اعتماد التكليف':
   assigned=str(f.get('assigned_owner','')).strip()
   if not c.execute("SELECT 1 FROM users WHERE username=? AND active=1 AND (role='specialist' OR (role='manager' AND username=?))",(assigned,u['username'])).fetchone():raise HTTPException(400,'الموظف المختص غير نشط أو غير متاح')
   if x['status']=='بانتظار الإدارة المختصة':
    c.execute("UPDATE records SET owner=?,status='بانتظار الإدارة المختصة' WHERE id=?",(assigned,x['id']))
   else:
    c.execute("UPDATE records SET owner=?,status='قيد العمل' WHERE id=?",(assigned,x['id']))
   c.execute("UPDATE approval_history SET action=? WHERE id=last_insert_rowid()",('تحويل القضية إلى الموظف المختص: '+assigned,))
   specialist=c.execute('SELECT email FROM users WHERE username=?',(assigned,)).fetchone()
   if specialist:
    extra=' وتبقى بانتظار استكمال مستندات الإدارة المعنية.' if x['status']=='بانتظار الإدارة المختصة' else ''
    if specialist['email']:send_email(specialist['email'],'تم تكليفك بقضية',f'تم تكليفك بالقضية {x["case_no"]} — {title}.{extra}')
    c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(assigned,'تم تكليفك بقضية',f'تم تكليفك بالقضية {x["case_no"]} — {title}.{extra}','/record/'+str(x['id']),datetime.datetime.now().isoformat(timespec='seconds')))
  elif status=='مرفوض':
   creator=c.execute('SELECT email FROM users WHERE username=?',(x['creator'],)).fetchone()
   if creator and creator['email']:send_email(creator['email'],'رُفضت القضية',f'رُفضت القضية {x["case_no"]} — {title}. ملاحظات: {str(f.get("notes","")).strip()}')
  elif status in ('صدور حكم ابتدائي','تسجيل حكم نهائي','صدور حكم نهائي','تم صدور حكم ابتدائي','تم صدور حكم نهائي'):
   finality='ابتدائي' if status in ('صدور حكم ابتدائي','تم صدور حكم ابتدائي') else 'نهائي'
   try:award=float(f.get('award') or 0)
   except ValueError:raise HTTPException(400,'مبلغ الحكم غير صحيح')
   if award<0:raise HTTPException(400,'مبلغ الحكم غير صحيح')
   # Keep the case pending while its linked judgment moves through approvals.
   c.execute("UPDATE records SET status='بانتظار مدير القسم' WHERE id=?",(x['id'],))
   judgment_title='حكم '+finality+' — '+str(x['case_no'])
   final=finality=='نهائي';judgment_text=str(f.get('judgment_text_final' if final else 'judgment_text','')).strip();judgment_date=str(f.get('judgment_date_final' if final else 'judgment_date','')).strip();objection=str(f.get('objection_deadline','')) if not final else ''
   try:award=float(f.get('award_final' if final else 'award') or 0)
   except ValueError:raise HTTPException(400,'مبلغ الحكم غير صحيح')
   if award<0:raise HTTPException(400,'مبلغ الحكم غير صحيح')
   reason=str(f.get('finality_reason','')) if final else ''
   cur=c.execute("INSERT INTO records(section,title,case_no,category,status,due,amount,owner,department,notes,created,creator,parent_id,claim,award,saving,finality,finality_reason,judgment_text,judgment_date,objection_deadline,court,subcourt,legal_opinion,recommendation) VALUES('judgments',?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",(judgment_title,x['case_no'],x['category'],'بانتظار مدير القسم',objection,award,x['owner'],x['department'],str(f.get('notes','')).strip(),datetime.date.today().isoformat(),u['username'],x['id'],float(x['claim'] or 0),award,float(x['claim'] or 0)-award,finality,reason,judgment_text,judgment_date,objection,x['court'],x['subcourt'],str(f.get('legal_opinion','')).strip(),str(f.get('recommendation','')).strip()))
   if finality=='ابتدائي' and f.get('objection_deadline'):
    c.execute("INSERT INTO records(section,title,case_no,category,status,due,owner,department,notes,created,creator,parent_id) VALUES('deadlines',?,?,?,'جديد',?,?,?,?,?,?,?)",('آخر موعد للاعتراض على الحكم الابتدائي — '+str(x['case_no']),x['case_no'],x['category'],f.get('objection_deadline'),x['owner'],x['department'],'تاريخ الاعتراض المحدد من الموظف المختص',datetime.date.today().isoformat(),u['username'],x['id']))
   notify_role(c,'manager',department,title+' — صدر حكم '+finality)
  elif status in ('اعتراض / استئناف','إحالة للاستئناف'):
   c.execute("UPDATE records SET status='مطلوب إعداد مذكرة الاستئناف' WHERE id=?",(x['id'],));c.execute("UPDATE records SET status='مكتمل' WHERE section='deadlines' AND parent_id=? AND title LIKE 'آخر موعد للاعتراض على الحكم الابتدائي%'",(x['id'],));specialist=c.execute('SELECT email FROM users WHERE username=?',(x['owner'],)).fetchone()
   if specialist and specialist['email']:send_email(specialist['email'],'مطلوب إعداد مذكرة استئناف',f'يرجى إعداد مذكرة الاستئناف للقضية {x["case_no"]}. ملاحظات المدير: {f.get("manager_notes","")}')
  elif status in ('اعتماد الحكم بدون استئناف','اعتماد الحكم النهائي'):
   c.execute("UPDATE records SET status='بانتظار مدير الإدارة' WHERE id=?",(x['id'],))
   c.execute("UPDATE records SET status='بانتظار مدير الإدارة' WHERE section='judgments' AND parent_id=? AND status='جديد'",(x['id'],));notify_role(c,'director',department,title)
  elif status=='تم إيداع مذكرة الاستئناف':notify_role(c,'manager',department,title+' — مذكرة الاستئناف جاهزة للمراجعة')
  elif status=='اعتماد مذكرة الاستئناف':c.execute("UPDATE records SET status='قضية قيد المداولة' WHERE id=?",(x['id'],))
  elif status=='اعتماد الحكم':
   c.execute("UPDATE records SET status='بانتظار استلام الإدارة' WHERE id=?",(x['id'],))
   c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp) VALUES(?,?,?,?,?)',(x['id'],u['username'],'تحويل القضية إلى الإدارة المعنية لإرفاق المستندات',str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'))) 
   c.execute("UPDATE records SET status='معتمد' WHERE section='judgments' AND parent_id=? AND status='بانتظار مدير الإدارة'",(x['id'],));notify_role(c,'department',department,title+' — للاطلاع واستلام نسخة الحكم')
  elif status=='إعادة الحكم للمراجعة':c.execute("UPDATE records SET status='تم صدور حكم ابتدائي' WHERE id=?",(x['id'],))
  elif status=='إعادة مذكرة الاستئناف للموظف المختص':
   c.execute("UPDATE records SET status='مطلوب إعداد مذكرة الاستئناف' WHERE id=?",(x['id'],));notify_role(c,'specialist',department,title+' — أُعيدت مذكرة الاستئناف')
  return
 if x['section']=='judgments':
  recipient={'بانتظار مدير القسم':'مدير قسم القضايا','بانتظار مدير الإدارة':'مدير إدارة الشؤون القانونية','معتمد':'الإدارة المعنية','معاد للتعديل':x['owner']}.get(status,'')
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],status,str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'),recipient))
  if status in ('بانتظار مدير الإدارة','معتمد','إعادة الحكم للمراجعة') and x['parent_id']:
   parent=c.execute('SELECT * FROM records WHERE id=?',(x['parent_id'],)).fetchone()
   if status=='بانتظار مدير الإدارة' and parent:
    c.execute("UPDATE records SET status='بانتظار مدير الإدارة' WHERE id=?",(parent['id'],))
   elif status=='معتمد' and parent:
    new_case_status='تم صدور حكم ابتدائي' if x['finality']=='ابتدائي' else 'تم صدور حكم نهائي'
    c.execute('UPDATE records SET status=? WHERE id=?',(new_case_status,parent['id']))
    if x['finality']=='نهائي':c.execute("UPDATE records SET status='مكتمل' WHERE section='deadlines' AND parent_id=? AND title LIKE 'آخر موعد للاعتراض على الحكم الابتدائي%'",(parent['id'],))
    if x['finality']=='نهائي':notify_role(c,'department',parent['department'],parent['title']+' — صدر حكم نهائي، للعلم والاطلاع')
   elif parent:
    restored='تم صدور حكم ابتدائي' if x['finality']=='نهائي' else 'قضية قيد المداولة'
    c.execute('UPDATE records SET status=? WHERE id=?',(restored,parent['id']))
  elif status=='معاد للتعديل' and x['owner']:
   notify_role(c,'specialist',department,title+' — أُعيد الحكم للتعديل')
 if x['section']=='execution':
  original_action=str(f.get('action',''))
  recipient=''
  if original_action=='معاد لمنشئ الطلب':recipient=x['creator']
  elif original_action in ('بانتظار المالية','إعادة الإرسال إلى مدير القسم'):recipient='مدير قسم القضايا' if original_action=='إعادة الإرسال إلى مدير القسم' else 'الإدارة المالية'
  elif original_action in ('مرفوض','مكتمل'):recipient=x['creator']
  elif original_action=='قيد العمل':recipient=x['owner']
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],original_action,str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'),recipient))
  if original_action=='معاد لمنشئ الطلب':
   c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(x['creator'],'أعيد طلب التنفيذ للتعديل',f'أعيد الطلب {title} إليك لاستكماله.',f'/record/{x["id"]}',datetime.datetime.now().isoformat(timespec='seconds')))
   creator=c.execute('SELECT email FROM users WHERE username=?',(x['creator'],)).fetchone()
   if creator and creator['email']:send_email(creator['email'],'أعيد طلب التنفيذ للتعديل',f'أعيد الطلب {title} إليك. ملاحظات المراجع: {str(f.get("notes","")).strip()}')
  elif original_action=='إعادة الإرسال إلى مدير القسم':notify_role(c,'manager',department,title+' — أعيد إرساله بعد التعديل')
 if x['section'] in ('memos','hearings','deadlines') and not deadline_judgment_action:
  next_recipient={'بانتظار مدير القسم':'مدير قسم القضايا','بانتظار مدير الإدارة':'مدير إدارة الشؤون القانونية','معاد للتعديل':x['owner'],'معاد للاستكمال':x['creator'],'معتمد':x['owner'],'قيد العمل':x['owner'],'تم الإيداع لدى الجهة القضائية':x['owner']}.get(status,'')
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(x['id'],u['username'],status,str(f.get('notes','')).strip(),datetime.datetime.now().isoformat(timespec='seconds'),next_recipient))
 next_role={'بانتظار مدير القسم':'manager','بانتظار الإدارة المختصة':'department','بانتظار المالية':'finance','بانتظار مدير الإدارة':'director','بانتظار الموظف المختص':'specialist'}.get(status)
 if next_role:notify_role(c,next_role,department,title)
 if status in ('معتمد','مرفوض','مكتمل','معاد للاستكمال','معاد للتعديل'):
  owner=c.execute('SELECT email FROM users WHERE username=?',(x['creator'],)).fetchone()
  if owner and owner['email']:send_email(owner['email'],'تحديث على طلبك',f'تم تحديث الطلب {title} إلى الحالة: {status}.')
 if status in ('مرفوض','مكتمل','مغلق') and x['creator'] and x['creator']!=u['username']:
  c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(x['creator'],'تحديث نهائي على الطلب',f'انتهى الطلب {title} بالحالة: {status}.','/record/'+str(x['id']),datetime.datetime.now().isoformat(timespec='seconds')))
 if x['section']=='execution' and status=='بانتظار المالية':notify_role(c,'department',department,title+' — للعلم والاطلاع فقط')
 terminal_status=status in ('مكتمل','مغلق','مرفوض','الاستمرار في رفع دعوى','الاستمرار في رفع قضية','تم الإيداع لدى الجهة القضائية')
 if (terminal_status or (x['section']=='judgments' and status=='معتمد')) and x['section']!='archive' and not c.execute("SELECT 1 FROM records WHERE section='archive' AND parent_id=?",(x['id'],)).fetchone():
  cur=c.execute("INSERT INTO records(section,title,case_no,category,status,due,amount,owner,department,notes,created,creator,parent_id) VALUES('archive',?,?,?,?,?,?,?,?,?,?,?,?)",('أرشفة — '+title,x['case_no'],x['category'],status,x['due'],x['amount'],x['owner'],x['department'],x['notes'],datetime.date.today().isoformat(),u['username'],x['id']))
  archive_id=cur.lastrowid
  c.execute('INSERT INTO attachments(record_id,filename,stored) SELECT ?,a.filename,a.stored FROM attachments a JOIN records linked ON linked.id=a.record_id WHERE (linked.id=? OR linked.parent_id=? OR (?=\'cases\' AND linked.case_no=?)) AND NOT EXISTS (SELECT 1 FROM attachments saved WHERE saved.record_id=? AND saved.filename=a.filename AND saved.stored=a.stored)',(archive_id,x['id'],x['id'],x['section'],x['case_no'],archive_id))
  if x['section']=='execution':c.execute('INSERT INTO payments(record_id,amount,reference,stamp,actor) SELECT ?,amount,reference,stamp,actor FROM payments WHERE record_id=?',(archive_id,x['id']))
 if x['section']=='hearings' and f['action']=='مكتمل':c.execute("UPDATE records SET status='مكتمل' WHERE section='deadlines' AND title LIKE ?",('% — سجل '+str(x['id']),))
 if x['section']=='judgments' and f['action']=='معتمد' and x['finality']=='نهائي' and x['parent_id']:
  parent=c.execute('SELECT * FROM records WHERE id=?',(x['parent_id'],)).fetchone()
  if parent:
   archive_id=ensure_case_archive(c,parent,x,u['username'])
   c.execute("UPDATE records SET status='تم صدور حكم نهائي' WHERE id=?",(parent['id'],))
   # Keep the case file's documents and the approved final judgment together
   # in the archive copy so opening it does not lose the approval evidence.
   c.execute('INSERT INTO attachments(record_id,filename,stored) SELECT ?,a.filename,a.stored FROM attachments a WHERE a.record_id IN (?,?) AND NOT EXISTS (SELECT 1 FROM attachments z WHERE z.record_id=? AND z.filename=a.filename AND z.stored=a.stored)',(archive_id,parent['id'],x['id'],archive_id))

def ensure_case_archive(c,parent,judgment,actor):
 """Create or refresh the archive entry for a finally approved case."""
 archived=c.execute("SELECT id FROM records WHERE section='archive' AND parent_id=? ORDER BY id LIMIT 1",(parent['id'],)).fetchone()
 if archived:
  archive_id=archived['id']
  c.execute("UPDATE records SET title=?,case_no=?,category=?,status='مكتمل',owner=?,department=?,notes=?,amount=?,claim=?,award=?,saving=?,finality='نهائي',finality_reason=?,judgment_text=?,judgment_date=? WHERE id=?",(parent['title'],parent['case_no'],parent['category'],parent['owner'],parent['department'],'أُرشفت القضية بعد اعتماد الحكم النهائي',parent['amount'],judgment['claim'],judgment['award'],judgment['saving'],judgment['finality_reason'],judgment['judgment_text'],judgment['judgment_date'],archive_id))
 else:
  cur=c.execute("INSERT INTO records(section,title,case_no,category,status,amount,owner,department,notes,created,creator,parent_id,claim,award,saving,finality,finality_reason,judgment_text,judgment_date) VALUES('archive',?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",(parent['title'],parent['case_no'],parent['category'],'مكتمل',parent['amount'],parent['owner'],parent['department'],'أُرشفت القضية بعد اعتماد الحكم النهائي',datetime.date.today().isoformat(),actor,parent['id'],judgment['claim'],judgment['award'],judgment['saving'],'نهائي',judgment['finality_reason'],judgment['judgment_text'],judgment['judgment_date']))
  archive_id=cur.lastrowid
 c.execute('INSERT INTO attachments(record_id,filename,stored) SELECT ?,a.filename,a.stored FROM attachments a JOIN records linked ON linked.id=a.record_id WHERE (linked.id=? OR linked.parent_id=? OR linked.case_no=?) AND NOT EXISTS (SELECT 1 FROM attachments z WHERE z.record_id=? AND z.filename=a.filename AND z.stored=a.stored)',(archive_id,parent['id'],parent['id'],parent['case_no'],archive_id))
 c.execute('INSERT INTO payments(record_id,amount,reference,stamp,actor) SELECT ?,p.amount,p.reference,p.stamp,p.actor FROM payments p JOIN records linked ON linked.id=p.record_id WHERE (linked.id=? OR linked.parent_id=? OR linked.case_no=?) AND NOT EXISTS (SELECT 1 FROM payments saved WHERE saved.record_id=? AND saved.amount=p.amount AND saved.reference=p.reference AND saved.stamp=p.stamp AND saved.actor=p.actor)',(archive_id,parent['id'],parent['id'],parent['case_no'],archive_id))
 return archive_id

def ensure_closed_case_archive(c,parent,actor,judgment=None):
 """Archive a case explicitly closed from its approved objection follow-up."""
 archived=c.execute("SELECT id FROM records WHERE section='archive' AND parent_id=? ORDER BY id LIMIT 1",(parent['id'],)).fetchone()
 if archived:
  archive_id=archived['id']
  c.execute("UPDATE records SET title=?,case_no=?,category=?,status='مغلق',amount=?,claim=?,owner=?,department=?,notes=?,created=?,award=?,saving=?,finality=?,finality_reason=?,judgment_text=?,judgment_date=?,objection_deadline=? WHERE id=?",(parent['title'],parent['case_no'],parent['category'],parent['amount'],parent['claim'],parent['owner'],parent['department'],'أُغلقت القضية من متابعة موعد الاعتراض',datetime.date.today().isoformat(),judgment['award'] if judgment else None,judgment['saving'] if judgment else None,judgment['finality'] if judgment else None,judgment['finality_reason'] if judgment else None,judgment['judgment_text'] if judgment else None,judgment['judgment_date'] if judgment else None,judgment['objection_deadline'] if judgment else None,archive_id))
 else:
  cur=c.execute("INSERT INTO records(section,title,case_no,category,status,amount,owner,department,notes,created,creator,parent_id,claim,award,saving,finality,finality_reason,judgment_text,judgment_date,objection_deadline) VALUES('archive',?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",(parent['title'],parent['case_no'],parent['category'],'مغلق',parent['amount'],parent['owner'],parent['department'],'أُغلقت القضية من متابعة موعد الاعتراض',datetime.date.today().isoformat(),actor,parent['id'],parent['claim'],judgment['award'] if judgment else None,judgment['saving'] if judgment else None,judgment['finality'] if judgment else None,judgment['finality_reason'] if judgment else None,judgment['judgment_text'] if judgment else None,judgment['judgment_date'] if judgment else None,judgment['objection_deadline'] if judgment else None))
  archive_id=cur.lastrowid
 c.execute('INSERT INTO attachments(record_id,filename,stored) SELECT ?,a.filename,a.stored FROM attachments a JOIN records linked ON linked.id=a.record_id WHERE (linked.id=? OR linked.parent_id=? OR linked.case_no=?) AND NOT EXISTS (SELECT 1 FROM attachments z WHERE z.record_id=? AND z.filename=a.filename AND z.stored=a.stored)',(archive_id,parent['id'],parent['id'],parent['case_no'],archive_id))
 return archive_id

# Backfill cases whose final judgments were approved before this archive flow
# was corrected. This is idempotent and does not create duplicate archive rows.
with db() as c:
 for judgment in c.execute("SELECT * FROM records WHERE section='judgments' AND finality='نهائي' AND status='معتمد' AND parent_id IS NOT NULL").fetchall():
  parent=c.execute('SELECT * FROM records WHERE id=? AND section=\'cases\'',(judgment['parent_id'],)).fetchone()
  if parent:
   ensure_case_archive(c,parent,judgment,'system')
   c.execute("UPDATE records SET status='تم صدور حكم نهائي' WHERE id=?",(parent['id'],))
def filtered(r,u,s):
 p=r.query_params;rr=rows(u,s);out=[]
 appeal_case_ids=set()
 if s=='deadlines' and p.get('appeal'):
  with db() as c:appeal_case_ids={z['parent_id'] for z in c.execute("SELECT parent_id FROM records WHERE section='judgments' AND finality='ابتدائي' AND status='معتمد' AND parent_id IS NOT NULL").fetchall()}
 for x in rr:
  if s=='cases' and p.get('docs_due') and x['status']!='بانتظار الإدارة المختصة':continue
  if s=='cases' and p.get('req_due') and (x['status']!='بانتظار الإدارة المختصة' or not x['requirements_due']):continue
  if s=='deadlines' and p.get('appeal') and not (x['parent_id'] in appeal_case_ids and 'آخر موعد للاعتراض على الحكم الابتدائي' in str(x['title'] or '') and x['due'] and x['status'] not in ('مكتمل','مغلق','معتمد')):continue
  if p.get('unassigned') and not (s=='cases' and x['status'] in ('جديد','بانتظار مدير القسم') and not str(x['owner'] or '').strip()):continue
  if p.get('q') and p['q'].lower() not in (str(x['serial_no'] or '') if s=='requests' else ' '.join(str(x[k] or '') for k in ('title','case_no','debtor','notes','owner','creator','department','contact'))).lower():continue
  if any(p.get(k) and p[k]!=x[k] for k in ('court','subcourt','department','category','party_role')):continue
  if p.get('status'):
   if s=='requests':
    shown='معتمد' if x['status'] in ('معتمد','مكتمل','الاستمرار في رفع قضية') else ('مرفوض' if x['status'] in ('مرفوض','مغلق') else 'معلق')
    if p['status']!=shown:continue
   elif s=='judgments' and p['status']!=('حكم نهائي' if x['finality']=='نهائي' else 'حكم ابتدائي'):continue
   elif s=='cases' and p['status']!=case_status(x['status']):continue
   elif s not in ('judgments','requests','cases') and p['status']!=x['status']:continue
  if p.get('start') and (x['created'] or '')<p['start']:continue
  if p.get('end') and (x['created'] or '')>p['end']:continue
  if p.get('month') and (x['created'] or '')[:7]!=p['month']:continue
  if s=='cases' and p.get('active') and (x['status'] in ('تم صدور حكم ابتدائي','تم صدور حكم نهائي','مغلق','مكتمل')):continue
  if s=='cases' and p.get('ended') and x['status'] not in ('تم صدور حكم نهائي','مغلق','مكتمل'):continue
  if s=='cases' and p.get('partial') and x['status']!='تم صدور حكم ابتدائي':continue
  if s=='hearings' and p.get('future') and not (x['due'] and x['due']>=datetime.date.today().isoformat() and x['status'] not in ('مكتمل','مغلق')):continue
  if s=='hearings' and p.get('past') and not (x['due'] and x['due']<datetime.date.today().isoformat()):continue
  if s not in ('cases','hearings') and p.get('active') and x['status'] in ('مكتمل','مغلق','مرفوض','معتمد'):continue
  if s not in ('cases','hearings') and p.get('ended') and x['status'] not in ('مكتمل','مغلق','مرفوض','معتمد'):continue
  if p.get('financial') and not numeric_amount(x['claim'] if x['claim'] not in (None,'') else x['amount'])>0:continue
  if p.get('section') and x['section']!=p['section']:continue
  if s=='archive' and p.get('archive_type'):
   with db() as c: parent=c.execute('SELECT section FROM records WHERE id=?',(x['parent_id'],)).fetchone()
   src=parent['section'] if parent else ''
   archive_map={'قضية':'cases','طلب إدارة (خدمة تقاضي)':'requests','تسوية أو صلح':'settlements'}
   if src!=archive_map.get(p['archive_type']):continue
  if s is None and p.get('party_role'):
   if x['section']=='cases': role=x['party_role']
   elif x['section'] in ('judgments','hearings','memos','deadlines') and x['parent_id']:
    with db() as c: parent=c.execute('SELECT party_role FROM records WHERE id=?',(x['parent_id'],)).fetchone()
    role=parent['party_role'] if parent else ''
   else: role=x['party_role']
   if role!=p['party_role']:continue
  out.append(x)
 return out
def filters(r,s):
 p=r.query_params
 def opt(n,label,options):
  current=p.get(n,'')
  return f'<div class="field"><label>{label}</label><select name="{n}" id="filter-{n}"><option value="">الكل</option>'+''.join(f'<option value="{e(v)}" {"selected" if current==v else ""}>{e(v)}</option>' for v in options)+'</select></div>'
 departments=[]
 with db() as c:departments=[x[0] for x in c.execute("SELECT DISTINCT department FROM users WHERE department!='' ORDER BY department")]
 categories=['عمالية','تجارية','عقارية','إدارية','تنفيذ','استدعاء','أخرى']
 status=['معلق','معتمد','مرفوض'] if s=='requests' else (['حكم ابتدائي','حكم نهائي'] if s=='judgments' else (['قضية جديدة','القضية قيد المداولة','تم قفل باب المرافعة','تم صدور حكم ابتدائي','تم صدور حكم نهائي','معلق لدى مدير القسم','معلق لدى مدير إدارة الشؤون القانونية','معلق لدى الإدارة المختصة','معاد لاستكمال الإجراءات'] if s=='cases' else ['جديد','قيد الإجراء','مسودة','بانتظار مدير القسم','بانتظار مدير الإدارة','بانتظار الإدارة المختصة','بانتظار المالية','معتمد','مكتمل','مرفوض','معاد للاستكمال','معاد للتعديل','متأخر']))
 court_opts=list(courts.keys()); sub_opts=sorted({v for vals in courts.values() for v in vals})
 extras=opt('party_role','الصفة',['مدعي','مدعى عليه']) if s is None else ''
 
 extras+=opt('archive_type','نوع الأرشفة',['قضية','طلب إدارة (خدمة تقاضي)','تسوية أو صلح']) if s=='archive' else ''
 status_filter='' if s in (None,'archive') else opt('status','الحالة',status)
 qlabel='الرقم التسلسلي' if s=='requests' else 'بحث (رقم، موضوع، موظف)'
 request_filters=opt('department','الإدارة',departments)+opt('category','التصنيف',categories)+status_filter if s=='requests' else field('start','تاريخ من',p.get('start',''),'date')+field('end','إلى',p.get('end',''),'date')+opt('court','الجهة القضائية / اللجنة',court_opts)+opt('subcourt','الدائرة / اللجنة الفرعية',sub_opts)+opt('department','الإدارة المختصة',departments)+opt('category','التصنيف',categories)+status_filter
 script=f'<script>(()=>{{const m={json.dumps(courts,ensure_ascii=False)},a=document.getElementById("filter-court"),b=document.getElementById("filter-subcourt");if(!a||!b)return;function sync(){{const v=b.value;b.replaceChildren(new Option("الكل",""),...(m[a.value]||[]).map(x=>new Option(x,x)));if([...b.options].some(x=>x.value===v))b.value=v}}a.addEventListener("change",sync);sync()}})()</script>' if s in ('cases',None) else ''
 return '<form class="card filter-panel" method="get"><div class="grid">'+field('q',qlabel,p.get('q',''))+request_filters+extras+'</div><br><button>تطبيق الفلاتر</button> <a class="btn secondary" href="'+e(r.url.path)+'">مسح الفلاتر</a></form>'+script
def report_summary(rr):
 cases=[x for x in rr if x['section']=='cases'];judgments=[x for x in rr if x['section']=='judgments'];settlements=[x for x in rr if x['section']=='settlements']
 claim_total=sum(numeric_amount(x['claim'] if x['claim'] not in (None,'') else x['amount']) for x in cases)
 award_total=sum(numeric_amount(x['award']) for x in judgments)
 difference=sum(numeric_amount(x['saving']) for x in judgments)
 active=[x for x in cases if x['status'] not in ('تم صدور حكم ابتدائي','تم صدور حكم نهائي','مغلق','مكتمل')]
 ended=[x for x in cases if x['status'] in ('تم صدور حكم نهائي','مغلق','مكتمل')]
 partial=[x for x in cases if x['status']=='تم صدور حكم ابتدائي']
 case_card=f'<div class="card"><b>إجمالي عدد القضايا</b><div class="num">{len(cases)}</div><p><a href="/s/cases?active=1">القضايا القائمة: {len(active)}</a></p><p><a href="/s/cases?ended=1">القضايا المنتهية: {len(ended)}</a></p><p><a href="/s/cases?partial=1">منتهية جزئياً: {len(partial)}</a></p></div>'
 first=sum(x['finality']=='ابتدائي' for x in judgments);final=sum(x['finality']=='نهائي' for x in judgments)
 judgment_card=f'<div class="card"><b>إجمالي الأحكام القضائية</b><div class="num">{len(judgments)}</div><p><a href="/s/judgments?status=حكم ابتدائي">الأحكام الابتدائية: {first}</a></p><p><a href="/s/judgments?status=حكم نهائي">الأحكام النهائية: {final}</a></p></div>'
 settlement_card=f'<a class="card" href="/s/settlements" style="text-decoration:none;color:inherit"><b>إجمالي عدد طلبات التسويات والصلح</b><div class="num">{len(settlements)}</div><small>اضغط لاستعراض الطلبات</small></a>'
 cards=[case_card,judgment_card,settlement_card]+[f'<a class="card" href="/reports/detail?metric={metric}" style="text-decoration:none;color:inherit"><b>{label}</b><div class="num">{value:,.0f}<small> ريال سعودي</small></div><small>اضغط لعرض السجلات والمبالغ</small></a>' for label,value,metric in [('إجمالي قيمة المطالبات',claim_total,'claims'),('إجمالي مبالغ الأحكام القضائية',award_total,'awards'),('إجمالي الفرق بين المطالبات والأحكام',difference,'differences')]]
 return '<div class="cards">'+''.join(cards)+'</div>'



# V5: additive migration, preserving V4 records.
with db() as c:
 for k,t in [('contact','TEXT'),('requirements','TEXT'),('received','REAL DEFAULT 0'),('debtor','TEXT'),('hearing_time','TEXT'),('hearing_link','TEXT')]:
  if k not in [x[1] for x in c.execute('PRAGMA table_info(records)')]:c.execute(f'ALTER TABLE records ADD COLUMN {k} {t}')
 c.execute('CREATE TABLE IF NOT EXISTS payments(id INTEGER PRIMARY KEY,record_id INTEGER,amount REAL,reference TEXT,stamp TEXT,actor TEXT)')
 c.execute('CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT NOT NULL)')
 c.execute('CREATE TABLE IF NOT EXISTS department_contacts(id INTEGER PRIMARY KEY,department TEXT NOT NULL,name TEXT NOT NULL,email TEXT NOT NULL,active INTEGER NOT NULL DEFAULT 1)')
 c.execute("INSERT OR IGNORE INTO settings(key,value) VALUES('backup_interval_hours','12'),('backup_retention','30')")
 for row in c.execute("SELECT username,department,email FROM users WHERE department!='' AND email IS NOT NULL AND email!='' ORDER BY id").fetchall():
  count=c.execute('SELECT COUNT(*) FROM department_contacts WHERE department=? AND active=1',(row['department'],)).fetchone()[0]
  if not c.execute('SELECT 1 FROM department_contacts WHERE department=? AND email=?',(row['department'],row['email'])).fetchone():c.execute('INSERT INTO department_contacts(department,name,email,active) VALUES(?,?,?,1)',(row['department'],row['username'],row['email']))
 # Preserve former amicable collection records while consolidating the module.
 c.execute("UPDATE records SET section='execution' WHERE section='collections'")
 c.execute("UPDATE records SET title=REPLACE(title,'موعد استحقاق المذكرة','إرفاق المذكرة لدى الجهة القضائية') WHERE section='deadlines' AND title LIKE 'موعد استحقاق المذكرة%'")
 for k,t in [('before_value','TEXT'),('after_value','TEXT'),('entity','TEXT'),('reason','TEXT')]:
  if k not in [x[1] for x in c.execute('PRAGMA table_info(audit)')]:c.execute(f'ALTER TABLE audit ADD COLUMN {k} {t}')

def department_field(u,s):
 if u['role']=='department':return f'<input type="hidden" name="department" value="{e(u["department"])}"><div class="field"><label>الإدارة المختصة</label><input value="{e(u["department"])}" readonly></div>'
 with db() as c: ds=[x[0] for x in c.execute("SELECT name FROM departments WHERE active=1 ORDER BY name")]
 return select('department','الإدارة المختصة',{'':'اختر الإدارة',**{x:x for x in ds}})
def owner_field(u):
 with db() as c: names=[x[0] for x in c.execute("SELECT username FROM users WHERE role IN ('admin','director','manager','specialist')")]
 return select('owner','الموظف المختص',{x:x for x in [u['username']]+[n for n in names if n!=u['username']]})
def case_field(u,s):
 if s=='cases':return field('case_no','رقم القضية')
 if s=='requests':return ''
 if s=='execution':return select('case_no','القضية المرتبطة',{'':'اختر القضية إن وجدت',**{x['case_no']:x['case_no']+' — '+x['title'] for x in rows(u,'cases')}})
 if s=='settlements':return field('case_no','رقم الدعوى')
 return select('case_no','القضية المرتبطة',{'':'اختر القضية',**{x['case_no']:x['case_no']+' — '+x['title'] for x in rows(u,'cases')}})
def execution_form(r,u,kind=''):
 if kind=='collection':
  with db() as c: departments=[x[0] for x in c.execute("SELECT name FROM departments WHERE active=1 ORDER BY name")]
  form=select('debtor_type','نوع المدين',{'':'اختر النوع','موظف':'موظف','عميل':'عميل','مورد':'مورد','أخرى':'أخرى'})+field('debtor_type_other','تحديد نوع المدين (عند اختيار أخرى)')+field('debtor','اسم المدين')+field('debtor_identifier','الرقم الوظيفي / رقم الحساب / السجل التجاري')+select('collection_reason','سبب التحصيل',{'':'اختر السبب','مسروقات':'مسروقات','عهدة / نقص':'عهدة / نقص','تلف':'تلف','غرامة':'غرامة','سلفة':'سلفة','أخرى':'أخرى'})+field('collection_reason_other','تحديد سبب التحصيل عند اختيار أخرى')+field('amount','المبلغ المستحق (ريال)',typ='number')+field('received','المبلغ المحصل (ريال)','0','number')+'<div class="field"><label>المتبقي (يُحسب تلقائياً)</label><input id="remaining-display" value="0" readonly></div>'+field('remaining_due','تاريخ استحقاق المبلغ المتبقي','','date')+select('department','الإدارة المعنية',{'':'اختر الإدارة',**{d:d for d in departments}})+contact_fields()
  return '<div class="card"><h2>التحصيل الودي</h2><form class="panel" method="post" enctype="multipart/form-data">'+token(r)+'<input type="hidden" name="exec_kind" value="collection"><div class="grid">'+form+'</div><label>التفاصيل</label><textarea name="notes" rows="5" required></textarea><label>المرفقات</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"><br><br><button>إرسال الطلب</button></form></div><script>(()=>{const a=document.querySelector("[name=amount]"),b=document.querySelector("[name=received]"),o=document.getElementById("remaining-display"),t=document.querySelector("[name=debtor_type]"),x=document.querySelector("[name=debtor_type_other]"),cause=document.querySelector("[name=collection_reason]"),causeOther=document.querySelector("[name=collection_reason_other]");function calc(){o.value=Math.max(0,(parseFloat(a.value)||0)-(parseFloat(b.value)||0)).toFixed(2)+" ريال"}function sync(){x.closest(".field").style.display=t.value==="أخرى"?"":"none";x.required=t.value==="أخرى"}a.addEventListener("input",calc);b.addEventListener("input",calc);t.addEventListener("change",sync);cause.addEventListener("change",()=>{causeOther.closest(".field").style.display=cause.value==="أخرى"?"":"none";causeOther.required=cause.value==="أخرى"});cause.dispatchEvent(new Event("change"));calc();sync()})()</script>'
 if not kind:return '<div class="card"><h2>إضافة طلب تنفيذ أو تحصيل</h2><div class="toolbar"><a class="btn" href="/new/execution?kind=order">＋ طلب تنفيذ</a><a class="btn secondary" href="/new/execution?kind=collection">＋ التحصيل الودي</a></div></div>'
 with db() as c:
  cases=c.execute("SELECT c.id,c.case_no,c.title,c.court,c.department,(SELECT j.execution_court FROM records j WHERE j.parent_id=c.id AND j.section='judgments' AND j.status='معتمد' AND j.finality='نهائي' ORDER BY j.id DESC LIMIT 1) AS execution_court,(SELECT j.award FROM records j WHERE j.parent_id=c.id AND j.section='judgments' AND j.status='معتمد' AND j.finality='نهائي' ORDER BY j.id DESC LIMIT 1) AS award,(SELECT j.title FROM records j WHERE j.parent_id=c.id AND j.section='judgments' AND j.status='معتمد' AND j.finality='نهائي' ORDER BY j.id DESC LIMIT 1) AS judgment_title,(SELECT j.judgment_date FROM records j WHERE j.parent_id=c.id AND j.section='judgments' AND j.status='معتمد' AND j.finality='نهائي' ORDER BY j.id DESC LIMIT 1) AS judgment_date FROM records c WHERE c.section='cases' AND COALESCE(c.deleted,0)=0 ORDER BY c.id DESC").fetchall()
  departments=[x[0] for x in c.execute("SELECT name FROM departments WHERE active=1 ORDER BY name")]
 data=json.dumps([dict(x) for x in cases],ensure_ascii=False).replace('<','\\u003c')
 fields='<input type="hidden" name="exec_kind" value="order">'+select('exec_direction','نوع طلب التنفيذ',{'':'حدد نوع طلب التنفيذ','للشركة':'تنفيذ لصالح الشركة','ضد الشركة':'تنفيذ ضد الشركة'})
 fields+=select('exec_source','مصدر طلب التنفيذ',{'':'حدد المصدر','حكم قضائي نهائي':'حكم قضائي نهائي','عقد إيجار موحد':'عقد إيجار موحد','سند لأمر':'سند لأمر','شيك':'شيك','عقد موثق':'عقد موثق','محضر صلح':'محضر صلح','أخرى':'أخرى'})
 fields+=f'<div class="field" data-case><label>ابحث برقم القضية</label><input name="case_no" list="final-cases" autocomplete="off"><datalist id="final-cases">'+''.join(f'<option value="{e(x["case_no"])}">{e(x["title"])}</option>' for x in cases)+'</datalist><small class="muted">أدخل رقم القضية لاسترجاع بيانات الحكم النهائي.</small></div>'
 fields+=field('exec_source_other','تحديد مصدر طلب التنفيذ عند اختيار أخرى')+field('exec_reference','رقم الحكم أو السند')+field('judgment_date','تاريخ الحكم / السند','','date')+field('execution_court','محكمة التنفيذ / جهة التنفيذ')+field('amount','قيمة المبلغ محل التنفيذ',typ='number')+field('received','المبلغ المحصل (لصالح الشركة)','0','number')+'<div class="field" data-remain><label>المبلغ المتبقي للتحصيل</label><input name="remaining_display" value="0" readonly></div>'
 fields+=select('department','الإدارة المعنية',{'':'اختر الإدارة',**{d:d for d in departments}})+'<div class="field"><label>بيانات الحكم المرتبط</label><div id="linked-summary" class="detail-item muted">اختر القضية عند الاستناد إلى حكم نهائي.</div></div>'
 fields+=f"""<script>(()=>{{const cases={data},sel=document.querySelector('[name=case_no]'),src=document.querySelector('[name=exec_source]'),dir=document.querySelector('[name=exec_direction]'),other=document.querySelector('[name=exec_source_other]'),ref=document.querySelector('[name=exec_reference]'),date=document.querySelector('[name=judgment_date]'),court=document.querySelector('[name=execution_court]'),amt=document.querySelector('[name=amount]'),paid=document.querySelector('[name=received]'),remain=document.querySelector('[name=remaining_display]'),dep=document.querySelector('[name=department]'),sum=document.getElementById('linked-summary'),box=document.querySelector('[data-case]');function sync(){{const judgment=src.value==='حكم قضائي نهائي',c=cases.find(x=>x.case_no===sel.value),valid=!!(c&&c.award!==null&&c.award>0&&c.judgment_title);box.style.display=judgment?'':'none';other.closest('.field').style.display=src.value==='أخرى'?'':'none';other.required=src.value==='أخرى';sel.required=judgment;ref.required=!judgment;amt.required=true;document.querySelector('[data-remain]').style.display=dir.value==='للشركة'?'':'none';if(judgment&&c&&valid){{ref.value=c.judgment_title||'';date.value=c.judgment_date||'';court.value=c.execution_court||'';amt.value=c.award||0;dep.value=c.department||'';for(const z of [ref,date,court,amt])z.readOnly=true;dep.disabled=true;sum.textContent='القضية '+c.case_no+' — '+c.title+' | محكمة التنفيذ: '+(c.execution_court||'—')+' | مبلغ الحكم النهائي: '+(c.award||0)+' ريال';document.querySelector('button[type=submit],button:not([type])').disabled=false}}else{{for(const z of [ref,date,court,amt])z.readOnly=false;dep.disabled=false;if(judgment){{sum.textContent='لم يصدر حكم نهائي في هذه القضية بعد، ولا يمكن الاستمرار في إنشاء طلب التنفيذ';document.querySelector('button[type=submit],button:not([type])').disabled=true}}else{{sum.textContent='سيتم إدخال بيانات المصدر والسند يدويًا.';document.querySelector('button[type=submit],button:not([type])').disabled=false}}}}if(remain)remain.value=Math.max(0,(parseFloat(amt.value)||0)-(parseFloat(paid.value)||0)).toFixed(2)}}src.addEventListener('change',sync);dir.addEventListener('change',sync);sel.addEventListener('input',sync);amt.addEventListener('input',sync);paid.addEventListener('input',sync);sync()}})()</script>"""
 fields=fields.replace('name="exec_direction"','name="exec_direction" required',1).replace('name="exec_source"','name="exec_source" required',1).replace('name="department"','name="department" required',1)
 return f'<form class="panel" method="post" enctype="multipart/form-data">{token(r)}<div class="grid">{field("title","عنوان طلب التنفيذ")}{fields}</div><label>تفاصيل التنفيذ</label><textarea name="notes" rows="5" placeholder="ملخص الإجراء المطلوب وملاحظات التنفيذ"></textarea><label>المرفقات</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"><br><br><button type="submit">إرسال الطلب</button></form>'
def memo_form(r,u):
 with db() as c: cases=[dict(x) for x in c.execute("SELECT c.*,(SELECT h.due FROM records h WHERE (h.parent_id=c.id OR h.case_no=c.case_no) AND h.section='hearings' AND h.status NOT IN ('مكتمل','مغلق') AND COALESCE(h.due,'')!='' ORDER BY h.due LIMIT 1) AS upcoming_hearing FROM records c WHERE c.section='cases' AND COALESCE(c.deleted,0)=0 ORDER BY c.id DESC")]
 data=json.dumps([{k:x[k] for k in ('id','case_no','title','court','subcourt','circuit','claim','department','owner','party_role','due','upcoming_hearing')} for x in cases],ensure_ascii=False).replace('<','\\u003c')
 case_input='<div class="field"><label>ابحث واختر رقم القضية</label><input name="case_no" list="memo-cases" required autocomplete="off"><datalist id="memo-cases">'+''.join(f'<option value="{e(x["case_no"])}">{e(x["title"])}</option>' for x in cases)+'</datalist></div>'
 return f'''<div class="card"><h2>إيداع مذكرة على قضية قائمة</h2><p class="muted">أدخل رقم القضية؛ تُستكمل بياناتها تلقائيًا ويُسجل مقدم المذكرة من المستخدم الحالي. تسير المذكرة للاعتماد: الموظف المختص ← مدير القسم ← مدير إدارة الشؤون القانونية.</p><form class="panel" method="post" enctype="multipart/form-data">{token(r)}<div class="grid">{field('title','موضوع المذكرة')}{case_input}<div class="field"><label>موعد الجلسة القادمة</label><input name="due" type="date" readonly></div><div class="field"><label>الموظف المختص</label><input name="specialist_display" value="" readonly><input type="hidden" name="owner" value=""></div><div class="field"><label>بيانات القضية المسحوبة</label><div class="detail-item" id="memo-summary">اختر رقم القضية لعرض البيانات.</div><a id="memo-view" class="btn secondary" target="_blank" style="display:none;margin-top:8px">عرض ملف القضية كاملًا</a></div></div><label>نص المذكرة</label><textarea name="notes" rows="7" required></textarea><label>الملاحظات</label><textarea name="memo_notes" rows="2"></textarea><label>المرفقات (يمكن اختيار عدة ملفات)</label><input type="file" name="files" multiple accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"><br><br><button>إرسال الطلب</button></form></div><script>const cases={data},no=document.querySelector('[name=case_no]'),box=document.getElementById('memo-summary'),view=document.getElementById('memo-view'),due=document.querySelector('[name=due]');function memoSync(){{const x=cases.find(a=>a.case_no===no.value);due.value=x?(x.upcoming_hearing||''):'';if(x){{document.querySelector('[name=owner]').value=x.owner||'';document.querySelector('[name=specialist_display]').value=x.owner||'';}}view.style.display=x?'inline-flex':'none';if(x)view.href='/record/'+x.id;box.textContent=x?('القضية: '+x.case_no+' | '+x.title+' | الجهة: '+(x.court||'—')+' / '+(x.subcourt||'—')+' | الدائرة: '+(x.circuit||'—')+' | الإدارة: '+(x.department||'—')+' | الصفة: '+(x.party_role||'—')+' | المطالبة: '+(x.claim||0)+' ريال | الموظف المختص: '+(x.owner||'—')):'لا توجد قضية مطابقة. اختر رقمًا من القائمة.'}}no.addEventListener('input',memoSync);</script>'''
def contact_fields():
 with db() as c: contacts=[dict(x) for x in c.execute("SELECT id,name,email,department FROM department_contacts WHERE active=1 ORDER BY department,id")]
 data=json.dumps(contacts,ensure_ascii=False).replace('<','\\u003c')
 return select('contact','ضابط الاتصال',{'':'اختر ضابط الاتصال'})+f'''<script>const contacts={data};const d=document.querySelector('[name=department]'),co=document.querySelector('[name=contact]');function refreshContacts(){{if(!d||!co)return;co.replaceChildren(new Option('اختر ضابط الاتصال',''),...contacts.filter(x=>x.department===d.value).map(x=>new Option(x.name+' — '+x.email,x.id)))}}if(d){{d.addEventListener('change',refreshContacts);refreshContacts()}}</script>'''
def save_v5(c,i,s,f,u):
 if s=='cases':
  no=str(f.get('case_no','')).strip(); contact=''; req=''; due=''
  if not no or c.execute("SELECT 1 FROM records WHERE section='cases' AND case_no=? AND id!=?",(no,i)).fetchone():raise HTTPException(400,'رقم القضية مطلوب وغير مكرر')
 if s=='requests':
  pass
 if s=='hearings':
  if not f.get('due') or not f.get('hearing_time'):raise HTTPException(400,'تاريخ ووقت الجلسة مطلوبان')
  if f.get('hearing_mode')=='حضوري' and not str(f.get('hearing_place','')).strip():raise HTTPException(400,'مكان الجلسة مطلوب عند اختيار الحضور الحضوري')
  c.execute('UPDATE records SET hearing_time=?,hearing_link=?,hearing_mode=?,hearing_place=?,hearing_type=? WHERE id=?',(str(f['hearing_time']).strip(),f.get('hearing_link'),f.get('hearing_mode'),f.get('hearing_place'),f.get('hearing_type'),i))
  parent=c.execute("SELECT * FROM records WHERE section='cases' AND case_no=?",(f.get('case_no'),)).fetchone()
  if parent:
   if c.execute("SELECT 1 FROM records WHERE parent_id=? AND section='requests' AND contact!='' AND status NOT IN ('مكتمل','تم تزويد المتطلبات') AND due>=?",(parent['id'],f['due'])).fetchone():raise HTTPException(400,'عدل موعد المتطلبات قبل الجلسة')
   c.execute('UPDATE records SET parent_id=?,department=?,owner=?,case_no=?,court=?,subcourt=?,circuit=?,category=? WHERE id=?',(parent['id'],parent['department'],parent['owner'],parent['case_no'],parent['court'],parent['subcourt'],parent['circuit'],parent['category'],i))
   c.execute('UPDATE records SET due=? WHERE id=?',(f['due'],parent['id']))
def notify_role(c,role,department,title,href='/notifications'):
 if role=='finance': users=c.execute("SELECT username,email FROM users WHERE (role='finance' OR department LIKE '%مال%') AND active=1").fetchall()
 elif role=='manager': users=c.execute("SELECT username,email FROM users WHERE role='manager' AND active=1").fetchall()
 elif role=='department': users=c.execute("SELECT username,email FROM users WHERE role='department' AND department=? AND active=1",(department,)).fetchall()
 else: users=c.execute('SELECT username,email FROM users WHERE role=? AND active=1',(role,)).fetchall()
 stamp=datetime.datetime.now().isoformat(timespec='seconds')
 for item in users:
  if item['username']:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(item['username'],'طلب بانتظار الإجراء',f'يوجد طلب بعنوان: {title}. يرجى الدخول إلى النظام لمراجعته.',href,stamp))
  if item['email']:send_email(item['email'],'طلب بانتظار الإجراء',f'يوجد طلب بعنوان: {title}. يرجى الدخول إلى النظام لمراجعته.')
def save_attachments(c,i,f,u):
 files=f.getlist('files') if hasattr(f,'getlist') else []
 allowed_ext={'.pdf','.doc','.docx','.xls','.xlsx','.png','.jpg','.jpeg'}
 for file in files:
  name=Path(getattr(file,'filename','')).name
  if not name:continue
  if Path(name).suffix.lower() not in allowed_ext:raise HTTPException(400,'نوع الملف غير مسموح')
  data=file.file.read(10*1024*1024+1)
  if len(data)>10*1024*1024:raise HTTPException(413,'الحد الأعلى للمرفق 10 ميغابايت')
  folder=DATA/'attachments';folder.mkdir(exist_ok=True);stored=secrets.token_hex(24);(folder/stored).write_bytes(data)
  c.execute('INSERT INTO attachments(record_id,filename,stored) VALUES(?,?,?)',(i,name,stored))
  audit(c,u['username'],f'إرفاق مستند للقيد {i}')
def create_auto_deadline(c,i,s,f,u):
 """Create an in-app reminder for an entered due date; legal periods are never guessed."""
 supported={'cases':'موعد متابعة القضية','hearings':'موعد الجلسة','judgments':'موعد متابعة الحكم','memos':'إرفاق المذكرة لدى الجهة القضائية','requests':'موعد استحقاق الطلب'}
 if s not in supported:return
 source=c.execute('SELECT * FROM records WHERE id=?',(i,)).fetchone()
 if not source:return
 parent_id=source['parent_id'] or (i if s=='cases' else None)
 # For case-linked records, locate the case by its unique case number if legacy links are absent.
 if not parent_id and source['case_no']:
  p=c.execute("SELECT id FROM records WHERE section='cases' AND case_no=?",(source['case_no'],)).fetchone()
  parent_id=p['id'] if p else None
 due=f.get('due') or ''
 if s=='hearings' and due:
  try:due=(datetime.date.fromisoformat(due)-datetime.timedelta(days=1)).isoformat()
  except ValueError:pass
 title=supported[s]+' — '+(source['case_no'] or source['title'])+' — سجل '+str(i)
 if due and not c.execute("SELECT 1 FROM records WHERE section='deadlines' AND parent_id=? AND title=? AND due=?",(parent_id,title,due)).fetchone():
  c.execute("INSERT INTO records(section,title,case_no,category,status,due,owner,department,notes,created,creator,parent_id) VALUES('deadlines',?,?,?,?,?,?,?,?,?,?,?)",(title,source['case_no'],source['category'],'جديد',due,source['owner'],source['department'],'تنبيه آلي مرتبط بالسجل '+str(i),datetime.date.today().isoformat(),u['username'],parent_id))
 if s=='cases' and source['requirements_due']:
  reqtitle='موعد استلام المتطلبات — '+(source['case_no'] or source['title'])+' — سجل '+str(i)
  if not c.execute("SELECT 1 FROM records WHERE section='deadlines' AND parent_id=? AND title=? AND due=?",(i,reqtitle,source['requirements_due'])).fetchone():
   c.execute("INSERT INTO records(section,title,case_no,category,status,due,owner,department,notes,created,creator,parent_id) VALUES('deadlines',?,?,?,?,?,?,?,?,?,?,?)",(reqtitle,source['case_no'],source['category'],'جديد',source['requirements_due'],source['owner'],source['department'],'تنبيه آلي قبل الجلسة بخمسة أيام عمل لتزويد المستندات',datetime.date.today().isoformat(),u['username'],i))
def working_days_before(iso_date,count):
 try:day=datetime.date.fromisoformat(iso_date)
 except (TypeError,ValueError):return ''
 remaining=count
 while remaining:
  day-=datetime.timedelta(days=1)
  if day.weekday() not in (4,5):remaining-=1
 return day.isoformat()
def related_panel(r,u,x):
 b=''
 if x['section']=='cases':
  eligible=('judgments','hearings','memos','execution','deadlines','requests','settlements')
  all_visible=rows(u)
  children=[];seen=set()
  for a in all_visible:
   if a['section'] in eligible and (a['parent_id']==x['id'] or (str(a['case_no'] or '').strip() and str(a['case_no']).strip()==str(x['case_no'] or '').strip())) and a['id'] not in seen:
    children.append(a);seen.add(a['id'])
  children.sort(key=lambda a:(a['created'] or '',a['id']))
  b+='<div class="card"><h2>السجلات المرتبطة بالقضية</h2>'+table(children)+'</div>'
  hearings=[a for a in children if a['section']=='hearings']
  if hearings:
   b+='<div class="card"><h2>تاريخ الجلسات ومحاضر الضبط</h2><div class="scroll"><table><thead><tr><th>الجلسة</th><th>التاريخ</th><th>الملاحظة</th><th>المرفقات</th><th></th></tr></thead><tbody>'
   with db() as c:
    for hearing in hearings:
     files=c.execute('SELECT id,filename FROM attachments WHERE record_id=?',(hearing['id'],)).fetchall()
     links='، '.join(f'<a href="/download/{a["id"]}">{e(a["filename"])}</a>' for a in files) or 'لا توجد مرفقات'
     b+=f'<tr><td>{e(hearing["title"])}</td><td>{e(hearing["due"])}</td><td>{e(hearing["notes"] or "لم تُسجل النتيجة")}</td><td>{links}</td><td><a href="/record/{hearing["id"]}">فتح الجلسة</a></td></tr>'
   b+='</tbody></table></div></div>'
 if x['section']=='hearings':b+='<div class="card">وقت الجلسة: '+e(x['hearing_time'])+' | رابط الجلسة: '+e(x['hearing_link'])+'</div>'
 if x['section']=='execution':
  with db() as c: pp=c.execute('SELECT * FROM payments WHERE record_id=?',(x['id'],)).fetchall()
  paid_label='المسدّد' if x['exec_direction']=='ضد الشركة' else 'المحصّل'
  remaining=max(0,round(float(x['amount'] or 0)-float(x['received'] or 0),2))
  b+='<div class="card"><h2>الحركة المالية</h2><p>المبلغ المطلوب: '+e(f"{float(x['amount'] or 0):,.2f}")+' ريال | '+paid_label+': '+e(f"{float(x['received'] or 0):,.2f}")+' ريال | المتبقي: '+e(f"{remaining:,.2f}")+' ريال</p>'+''.join('<p>'+e(a['stamp'])+' | '+e(a['amount'])+' ريال | '+e(a['reference'])+'</p>' for a in pp)
  if (u['role']=='admin' or finance_actor(u)) and x['status']=='بانتظار المالية':b+=f'<form method="post" action="/payment/{x["id"]}">{token(r)}{field("amount","مبلغ الحركة المالية",typ="number")}{field("reference","رقم المرجع / إثبات الدفع")}<button>تسجيل المبلغ وإعادة الطلب للموظف المختص</button></form>'
  b+='</div>'
 return b
@app.post('/payment/{i}')
async def payment(r:Request,i:int):
 u=user(r);f=await r.form();check(r,f)
 if not u or not (u['role']=='admin' or finance_actor(u)) or not any(x['id']==i and x['status']=='بانتظار المالية' for x in rows(u,'execution')):raise HTTPException(403)
 from decimal import Decimal,InvalidOperation
 try: amount=Decimal(str(f.get('amount'))).quantize(Decimal('.01'))
 except InvalidOperation:raise HTTPException(400,'مبلغ غير صحيح')
 if not amount.is_finite() or amount<=0 or not str(f.get('reference','')).strip():raise HTTPException(400,'المبلغ والمرجع مطلوبان')
 with db() as c:
  c.execute('BEGIN IMMEDIATE');x=c.execute('SELECT * FROM records WHERE id=?',(i,)).fetchone(); total=Decimal(str(x['received'] or 0))+amount
  if total>Decimal(str(x['amount'])) or x['status']!='بانتظار المالية':raise HTTPException(400,'الدفعة تتجاوز المتبقي أو السجل غير متاح للمالية')
  remaining=Decimal(str(x['amount']))-total
  status='مكتمل' if remaining==0 else 'قيد متابعة الموظف المختص'
  c.execute('INSERT INTO payments(record_id,amount,reference,stamp,actor) VALUES(?,?,?,?,?)',(i,float(amount),f['reference'],datetime.date.today().isoformat(),u['username']))
  c.execute('UPDATE records SET received=?,status=? WHERE id=?',(float(total),status,i));audit(c,u['username'],f'تسجيل مبلغ {i}: {amount}',f'execution:{i}',{'received':float(x['received'] or 0),'remaining':float(Decimal(str(x['amount']))-Decimal(str(x['received'] or 0)))},{'received':float(total),'remaining':float(remaining)})
  if status=='مكتمل':
   if not c.execute("SELECT 1 FROM records WHERE section='archive' AND parent_id=?",(i,)).fetchone():
    cur=c.execute("INSERT INTO records(section,title,case_no,category,status,amount,owner,department,notes,created,creator,parent_id) VALUES('archive',?,?,?,?,?,?,?,?,?,?,?)",('أرشفة — '+x['title'],x['case_no'],x['category'],'مكتمل',x['amount'],x['owner'],x['department'],'اكتمل التنفيذ بعد سداد كامل المبلغ',datetime.date.today().isoformat(),u['username'],i))
    c.execute('INSERT INTO attachments(record_id,filename,stored) SELECT ?,filename,stored FROM attachments WHERE record_id=?',(cur.lastrowid,i))
    archive_id=cur.lastrowid
    c.execute('INSERT INTO payments(record_id,amount,reference,stamp,actor) SELECT ?,amount,reference,stamp,actor FROM payments WHERE record_id=?',(archive_id,i))
  else:
   specialist=c.execute('SELECT email FROM users WHERE username=?',(x['owner'],)).fetchone()
   if specialist and specialist['email']:send_email(specialist['email'],'تحديث طلب التنفيذ',f'تم تسجيل مبلغ {amount} ريال على الطلب {x["title"]}. المتبقي {remaining} ريال، وأعيد الطلب لمتابعتك.')
   if x['owner']:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(x['owner'],'تحديث طلب التنفيذ',f'تم تسجيل دفعة {amount} ريال. المتبقي {remaining} ريال، والطلب معاد لمتابعتك.','/record/'+str(i),datetime.datetime.now().isoformat(timespec='seconds')))
  c.execute('INSERT INTO approval_history(record_id,actor,action,note,stamp,recipient) VALUES(?,?,?,?,?,?)',(i,u['username'],'تسجيل دفعة مالية',f'المبلغ المسدد/المحصل: {amount} ريال؛ المتبقي: {remaining} ريال.',datetime.datetime.now().isoformat(timespec='seconds'),x['owner'] if status!='مكتمل' else 'الأرشيف الإلكتروني'))
  if status=='مكتمل' and x['creator']!=u['username']:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(x['creator'],'اكتمل طلب التنفيذ',f'اكتمل السداد/التحصيل للطلب {x["title"]} وتمت أرشفته.','/s/archive',datetime.datetime.now().isoformat(timespec='seconds')))
 return RedirectResponse('/record/'+str(i),303)

with db() as c:
 for k in ("subject","priority","stamp","reply"):
  if k not in [x[1] for x in c.execute("PRAGMA table_info(feedback)")]:c.execute(f"ALTER TABLE feedback ADD COLUMN {k} TEXT")

@app.get('/settings')
def settings_page(r:Request):
 u=user(r)
 if not u or u['role']!='admin':raise HTTPException(403)
 with db() as c:
  depts=c.execute('SELECT * FROM departments ORDER BY active DESC,name').fetchall()
  contacts=c.execute('SELECT * FROM department_contacts ORDER BY department,active DESC,name').fetchall()
 dept_opts={d['name']:d['name'] for d in depts if d['active']}
 body='<div class="card"><h2>الجهات القضائية والدوائر</h2><p class="muted">أضف الجهات والدوائر وعدّلها أو عطّل استخدامها. تبقى بيانات القضايا السابقة محفوظة.</p><div class="scroll"><table><thead><tr><th>الجهة القضائية</th><th>الدوائر التابعة</th><th>إجراء</th></tr></thead><tbody>'
 for court,subs in courts.items():
  body+=f'<tr><td><form method="post" action="/settings/manage" class="toolbar">{token(r)}<input type="hidden" name="op" value="rename_court"><input type="hidden" name="old" value="{e(court)}"><input name="name" value="{e(court)}"><button class="btn secondary">حفظ الاسم</button><button class="btn danger" name="op" value="delete_court">إيقاف الجهة</button></form></td><td>'
  for sub in subs:
   body+=f'<form method="post" action="/settings/manage" class="toolbar">{token(r)}<input type="hidden" name="op" value="rename_circuit"><input type="hidden" name="court" value="{e(court)}"><input type="hidden" name="old" value="{e(sub)}"><input name="name" value="{e(sub)}"><button class="btn secondary">حفظ الدائرة</button><button class="btn danger" name="op" value="delete_circuit">إيقاف</button></form>'
  body+=f'<form method="post" action="/settings/manage" class="toolbar">{token(r)}<input type="hidden" name="op" value="add_circuit"><input type="hidden" name="court" value="{e(court)}"><input name="name" placeholder="اسم دائرة جديدة"><button>＋ إضافة دائرة</button></form></td><td>تظهر التعديلات في النماذج الجديدة</td></tr>'
 body+='</tbody></table></div><form method="post" action="/settings/manage" class="toolbar">'+token(r)+'<input type="hidden" name="op" value="add_court"><input name="name" placeholder="اسم جهة قضائية جديدة"><button>＋ إضافة جهة</button></form></div>'
 body+='<div class="card"><h2>الإدارات وضباط الاتصال</h2><p class="muted">يمكن إضافة عدد غير محدود من ضباط الاتصال لكل إدارة. عدّل الاسم أو البريد، أو أوقف جهة الاتصال دون حذف تاريخها من الطلبات السابقة.</p><div class="scroll"><table><thead><tr><th>الإدارة</th><th>اسم ضابط الاتصال</th><th>البريد الإلكتروني</th><th>الحالة</th><th>إجراء</th></tr></thead><tbody>'
 for d in depts:
  body+=f'<tr><td><form method="post" action="/settings/manage" class="toolbar">{token(r)}<input type="hidden" name="op" value="rename_department"><input type="hidden" name="old" value="{e(d["name"])}"><input name="name" value="{e(d["name"])}"><button class="btn secondary">تعديل اسم الإدارة</button></form></td><td colspan="4">{"نشطة" if d["active"] else "متوقفة"}</td></tr>'
  for x in [z for z in contacts if z['department']==d['name']]:
   body+=f'<tr><td>{e(x["department"])}</td><td colspan="2"><form method="post" action="/settings/manage" class="toolbar">{token(r)}<input type="hidden" name="op" value="edit_contact"><input type="hidden" name="id" value="{x["id"]}"><input name="name" value="{e(x["name"])}"><input name="email" type="email" value="{e(x["email"])}"><button class="btn secondary">حفظ</button></form></td><td>{"نشط" if x["active"] else "موقوف"}</td><td><form method="post" action="/settings/manage">{token(r)}<input type="hidden" name="op" value="toggle_contact"><input type="hidden" name="id" value="{x["id"]}"><button class="btn secondary">{"إيقاف" if x["active"] else "تفعيل"}</button></form></td></tr>'
 body+='</tbody></table></div><form method="post" action="/settings/manage" class="panel">'+token(r)+'<input type="hidden" name="op" value="add_department"><h3>إضافة إدارة</h3>'+field('name','اسم الإدارة')+'<button>إضافة الإدارة</button></form>'
 body+='<form method="post" action="/settings/manage" class="panel">'+token(r)+'<input type="hidden" name="op" value="add_contact"><h3>إضافة ضابط اتصال</h3><div class="grid">'+select('department','الإدارة',dept_opts)+field('name','اسم ضابط الاتصال')+field('email','البريد الإلكتروني',typ='email')+'</div><button>إضافة ضابط الاتصال</button></form></div>'
 mail_status = 'مهيأ' if all(os.getenv(k) for k in ('SMTP_HOST', 'SMTP_USER', 'SMTP_PASSWORD')) else 'غير مهيأ'
 body += f'<div class="card"><h2>البريد الإلكتروني والإشعارات</h2><p>البريد {mail_status}. يدير فريق التقنية إعدادات الإرسال على الخادم.</p></div>' 
 body+=f'<div class="card"><h2>النسخ الاحتياطي التلقائي</h2><form method="post" action="/settings/backups">{token(r)}<div class="grid">{field("backup_interval_hours","الفاصل بالساعات",setting("backup_interval_hours","12"),"number")}{field("backup_retention","عدد النسخ المحتفظ بها",setting("backup_retention","30"),"number")}</div><br><button>حفظ الإعداد</button></form></div>'
 return page(r,'الإعدادات',body,u)

@app.post('/settings/manage')
async def settings_manage(r:Request):
 global courts
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin':raise HTTPException(403)
 op=str(f.get('op',''));name=str(f.get('name','')).strip();old=str(f.get('old','')).strip()
 with db() as c:
  if op=='add_department':
   if not name:raise HTTPException(400,'اسم الإدارة مطلوب')
   c.execute('INSERT OR IGNORE INTO departments(name,active) VALUES(?,1)',(name,));audit(c,u['username'],'إضافة إدارة '+name)
  elif op=='rename_department':
   if not old or not name or (name!=old and c.execute('SELECT 1 FROM departments WHERE name=?',(name,)).fetchone()):raise HTTPException(400,'اسم الإدارة غير صالح أو مستخدم')
   c.execute('UPDATE departments SET name=? WHERE name=?',(name,old));c.execute('UPDATE users SET department=? WHERE department=?',(name,old));c.execute('UPDATE department_contacts SET department=? WHERE department=?',(name,old));c.execute('UPDATE records SET department=? WHERE department=?',(name,old));audit(c,u['username'],'تعديل اسم الإدارة '+old+' إلى '+name)
  elif op=='add_contact':
   dep=str(f.get('department','')).strip();email=str(f.get('email','')).strip()
   if not name or '@' not in email or not c.execute('SELECT 1 FROM departments WHERE name=? AND active=1',(dep,)).fetchone():raise HTTPException(400,'أدخل إدارة واسمًا وبريدًا إلكترونيًا صحيحًا')
   c.execute('INSERT INTO department_contacts(department,name,email,active) VALUES(?,?,?,1)',(dep,name,email));audit(c,u['username'],'إضافة ضابط اتصال '+name+' — '+dep)
  elif op=='edit_contact':
   email=str(f.get('email','')).strip();cid=int(f.get('id') or 0)
   if not name or '@' not in email:raise HTTPException(400,'الاسم والبريد الإلكتروني مطلوبان')
   c.execute('UPDATE department_contacts SET name=?,email=? WHERE id=?',(name,email,cid));audit(c,u['username'],'تعديل ضابط اتصال '+str(cid))
  elif op=='toggle_contact':
   cid=int(f.get('id') or 0);c.execute('UPDATE department_contacts SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?',(cid,));audit(c,u['username'],'تغيير حالة ضابط الاتصال '+str(cid))
  elif op in ('add_court','rename_court','delete_court','add_circuit','rename_circuit','delete_circuit'):
   courts=json.loads(setting('courts_json',json.dumps(courts,ensure_ascii=False)))
   court=str(f.get('court','')).strip()
   if op=='add_court':
    if not name:raise HTTPException(400,'اسم الجهة القضائية مطلوب')
    courts.setdefault(name,[])
   elif op=='rename_court':
    if not old or not name or (name!=old and name in courts):raise HTTPException(400,'اسم الجهة غير صالح أو موجود')
    courts[name]=courts.pop(old)
   elif op=='delete_court':courts.pop(name,None)
   elif op=='add_circuit':
    if court not in courts or not name:raise HTTPException(400,'اختر جهة واكتب اسم الدائرة')
    if name not in courts[court]:courts[court].append(name)
   elif op=='rename_circuit':
    old=str(f.get('old','')).strip()
    if court not in courts or old not in courts[court] or not name:raise HTTPException(400,'الدائرة غير موجودة')
    idx=courts[court].index(old);courts[court][idx]=name
   elif op=='delete_circuit':
    old=str(f.get('old','')).strip()
    if court in courts:courts[court]=[v for v in courts[court] if v!=old]
   c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('courts_json',?)",(json.dumps(courts,ensure_ascii=False),));audit(c,u['username'],'تعديل الجهات القضائية والدوائر')
  else:raise HTTPException(400,'إجراء الإعدادات غير معروف')
 globals()['courts']=courts
 return RedirectResponse('/settings',303)

@app.post('/settings/backups')
async def settings_backups(r:Request):
 u=user(r);f=await r.form();check(r,f)
 if not u or u['role']!='admin':raise HTTPException(403)
 try:hours=int(f.get('backup_interval_hours'));retention=int(f.get('backup_retention'))
 except Exception:raise HTTPException(400,'أدخل أرقاماً صحيحة')
 if not 1<=hours<=168 or not 1<=retention<=365:raise HTTPException(400,'الفاصل من ١ إلى ١٦٨ ساعة والاحتفاظ من ١ إلى ٣٦٥ نسخة')
 with db() as c:
  c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('backup_interval_hours',?)",(str(hours),))
  c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('backup_retention',?)",(str(retention),))
  audit(c,u['username'],'تعديل إعدادات النسخ الاحتياطي')
 return RedirectResponse('/settings',303)

def automatic_backup():
 folder=DATA/'backups';folder.mkdir(parents=True,exist_ok=True)
 stamp=datetime.datetime.now().strftime('%Y%m%d-%H%M%S');snapshot=DATA/('snapshot-'+secrets.token_hex(6)+'.sqlite3')
 try:
  with db() as source:
   audit(source,'system','نسخة احتياطية تلقائية كل ١٢ ساعة');source.commit()
   target=sqlite3.connect(str(snapshot));source.backup(target);target.close()
  out=folder/f'legal-system-full-{stamp}.zip'
  with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
   z.write(snapshot,'legal.db')
   attach=DATA/'attachments'
   if attach.exists():
    for p in attach.iterdir():
     if p.is_file():z.write(p,'attachments/'+p.name)
  retention=max(1,min(365,int(setting('backup_retention','30'))))
  old=sorted(folder.glob('legal-system-*.zip'),key=lambda x:x.stat().st_mtime,reverse=True)
  for p in old[retention:]:p.unlink(missing_ok=True)
 finally:snapshot.unlink(missing_ok=True)
def alert_today_hearings():
 today=datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=3))).date()
 alert_date=(today+datetime.timedelta(days=1)).isoformat()
 with db() as c:
  due=c.execute("SELECT h.id,h.title,h.case_no,h.due,h.hearing_time,h.owner,u.email FROM records h LEFT JOIN users u ON u.username=h.owner WHERE h.section='hearings' AND h.due=? AND h.status NOT IN ('مكتمل','مغلق') AND COALESCE(h.deleted,0)=0",(alert_date,)).fetchall()
  for h in due:
   if c.execute('SELECT 1 FROM hearing_alerts WHERE record_id=? AND alert_date=?',(h['id'],alert_date)).fetchone():continue
   message=f'لديك جلسة غداً بتاريخ {alert_date} للقضية {h["case_no"]} — {h["title"]} الساعة {h["hearing_time"]}.'
   if h['owner']:c.execute('INSERT INTO notifications(recipient,title,body,href,created) VALUES(?,?,?,?,?)',(h['owner'],'تذكير جلسة خلال 24 ساعة',message,'/record/'+str(h['id']),datetime.datetime.now().isoformat(timespec='seconds')))
   if h['email']:send_email(h['email'],'تذكير جلسة خلال 24 ساعة',message)
   c.execute('INSERT OR IGNORE INTO hearing_alerts(record_id,alert_date) VALUES(?,?)',(h['id'],alert_date))
def send_weekly_hearing_digest():
 now=datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=3)))
 if now.weekday()!=0 or now.hour<8:return
 monday=now.date();sunday=monday+datetime.timedelta(days=6);week_key=monday.strftime('%G-W%V')
 with db() as c:
  hearings=c.execute("SELECT h.*,u.email AS owner_email FROM records h LEFT JOIN users u ON u.username=h.owner WHERE h.section='hearings' AND h.due BETWEEN ? AND ? AND h.status NOT IN ('مكتمل','مغلق') AND COALESCE(h.deleted,0)=0 ORDER BY h.due,h.hearing_time",(monday.isoformat(),sunday.isoformat())).fetchall()
  specialists={}
  for h in hearings:
   if h['owner'] and h['owner_email']:specialists.setdefault(h['owner'],(h['owner_email'],[]))[1].append(h)
  manager_emails=[x['email'] for x in c.execute("SELECT email FROM users WHERE role='manager' AND active=1 AND COALESCE(email,'')!=''")]
  messages=[]
  for username,(email,items) in specialists.items():
   if c.execute('SELECT 1 FROM hearing_weekly_alerts WHERE username=? AND week_key=?',(username,week_key)).fetchone():continue
   body='جلساتك خلال الأسبوع الحالي:\n'+''.join(f"- {h['due']} {h['hearing_time'] or ''}: القضية {h['case_no']} — {h['title']}\n" for h in items)
   send_email(email,'جدول جلساتك لهذا الأسبوع',body);c.execute('INSERT OR IGNORE INTO hearing_weekly_alerts(username,week_key) VALUES(?,?)',(username,week_key))
  if hearings:
   body='الجلسات القضائية المكلف بها فريق القضايا خلال الأسبوع الحالي:\n'+''.join(f"- {h['due']} {h['hearing_time'] or ''}: القضية {h['case_no']} — {h['title']} | الموظف المختص: {h['owner']}\n" for h in hearings)
   for email in manager_emails:
    username=c.execute("SELECT username FROM users WHERE email=? AND role='manager' AND active=1",(email,)).fetchone()
    if username and not c.execute('SELECT 1 FROM hearing_weekly_alerts WHERE username=? AND week_key=?',(username['username'],week_key)).fetchone():
     send_email(email,'جلسات القضايا لهذا الأسبوع',body);c.execute('INSERT OR IGNORE INTO hearing_weekly_alerts(username,week_key) VALUES(?,?)',(username['username'],week_key))

@app.on_event('startup')
async def start_backup_scheduler():
 def loop():
  def hearing_loop():
   while True:
    try:alert_today_hearings();send_weekly_hearing_digest()
    except Exception:pass
    time.sleep(60)
  threading.Thread(target=hearing_loop,name='legal-hearing-alerts',daemon=True).start()
  while True:
   try:automatic_backup()
   except Exception:pass
   try:hours=max(1,min(168,int(setting('backup_interval_hours','12'))))
   except Exception:hours=12
   time.sleep(hours*3600)
 threading.Thread(target=loop,name='legal-backup-scheduler',daemon=True).start()
