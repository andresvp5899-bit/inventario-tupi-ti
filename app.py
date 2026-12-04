import os,json,uuid,io,time,threading,secrets,random,re
from datetime import datetime
from zoneinfo import ZoneInfo
from functools import wraps
from flask import Flask,render_template,request,redirect,url_for,session,abort,send_file,flash
from dotenv import load_dotenv
import gspread
from gspread.exceptions import APIError
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer
from reportlab.lib.styles import getSampleStyleSheet
from xml.sax.saxutils import escape
load_dotenv()
app=Flask(__name__); app.secret_key=os.getenv('SECRET_KEY') or secrets.token_hex(32)
app.config.update(SESSION_COOKIE_HTTPONLY=True,SESSION_COOKIE_SAMESITE='Lax',SESSION_COOKIE_SECURE=bool(os.getenv('RENDER')))
SCHEMA={'EQUIPOS':'id cedula funcionario empresa departamento ubicacion tipo marca estado prioridad tecnico observaciones fecha archivado antiguedad','FALLAS':'id equipo problema estado tecnico repuesto costo fecha actualizado','HISTORIAL':'fecha equipo tecnico accion detalle','DEPARTAMENTOS':'empresa departamento','TECNICOS':'nombre'}
PROBLEMAS=['Teclado dañado','Falta de teclado','Bisagra dañada','Pantalla dañada','Batería defectuosa','Carcasa dañada','Touchpad dañado','Cargador dañado','Mouse dañado','Monitor dañado','Fuente dañada','Disco defectuoso','RAM insuficiente','Placa madre dañada','Sobrecalentamiento','Bajo rendimiento','Equipo obsoleto','Otros']
ESTADOS=['Pendiente','En proceso','Esperando repuesto','Reparado','Requiere reemplazo']
lock=threading.RLock(); book=None; cache={}; worksheets={}; completed={}
def now(): return datetime.now(ZoneInfo('America/Asuncion')).strftime('%Y-%m-%d %H:%M:%S')
def sheet(name):
 global book
 if book is None:
  raw=os.getenv('GOOGLE_CREDENTIALS_JSON'); gc=gspread.service_account_from_dict(json.loads(raw)) if raw else gspread.service_account(filename=os.getenv('GOOGLE_CREDENTIALS_FILE','credenciales.json'))
  book=gc.open_by_key(os.environ['GOOGLE_SHEET_ID']); worksheets.update({s.title:s for s in book.worksheets()}); existing=set(worksheets)
  for n,h in SCHEMA.items():
   if n not in existing:
    w=book.add_worksheet(title=n,rows=1000,cols=20); worksheets[n]=w; w.append_row(h.split(),value_input_option='RAW')
    if n=='DEPARTAMENTOS': w.append_rows([[e,'Administración'] for e in ['TUPI RUVICHA','GLOBO','BELLAVISTA']],value_input_option='RAW')
  w=worksheets['EQUIPOS']
  if w.col_count<15: w.add_cols(15-w.col_count)
  h=w.row_values(1)
  if len(h)<15: w.update(range_name='O1',values=[['antiguedad']],value_input_option='RAW')
 return worksheets[name]
CACHE_TTL=60
class StorageBusy(Exception): pass

def retry_read(fn):
 for attempt in range(4):
  try: return fn()
  except APIError as exc:
   if exc.response.status_code not in (429,500,502,503,504): raise
   if attempt==3: raise StorageBusy() from exc
   time.sleep(2**attempt+random.random())

def rows(n):
 with lock:
  if n not in cache or time.monotonic()-cache[n][0]>CACHE_TTL:
   def fetch():
    sheet(n)
    return book.values_batch_get(["'"+k+"'!A:O" for k in SCHEMA])
   result=retry_read(fetch)
   ranges=result['valueRanges']
   if len(ranges)!=len(SCHEMA): raise StorageBusy()
   stamp=time.monotonic()
   for k,block in zip(SCHEMA,ranges):
    headers=SCHEMA[k].split(); values=block.get('values',[])
    cache[k]=(stamp,[dict(zip(headers,(r+['']*len(headers))[:len(headers)]),_row=i) for i,r in enumerate(values[1:],2) if any(r)])
  return [r.copy() for r in cache[n][1]]

def write(n,d,row=None):
 with lock:
  vals=[str(d.get(k,'')) for k in SCHEMA[n].split()]; w=sheet(n)
  try:
   if row: w.update(range_name=f'A{row}',values=[vals],value_input_option='RAW')
   else:
    result=w.append_row(vals,value_input_option='RAW',insert_data_option='INSERT_ROWS')
    match=re.search(r'!\$?A\$?(\d+)(?::|$)',result.get('updates',{}).get('updatedRange',''))
    row=int(match.group(1)) if match else None
  except Exception:
   cache.pop(n,None)
   raise
  if n in cache and row:
   stamp,records=cache[n]; record=dict(zip(SCHEMA[n].split(),vals),_row=row)
   cache[n]=(stamp,sorted([r for r in records if r['_row']!=row]+[record],key=lambda r:r['_row']))
  else: cache.pop(n,None)

@app.errorhandler(StorageBusy)
@app.errorhandler(APIError)
def storage_error(exc):
 if isinstance(exc,APIError) and exc.response.status_code not in (429,500,502,503,504):
  app.logger.error('Google Sheets: %s',exc.response.status_code)
 return ('<meta charset="utf-8"><h2>Servicio de datos temporalmente no disponible</h2><p>Esperá un minuto. Si estabas guardando, revisá el inventario antes de volver a registrar el equipo.</p><a href="/vista/inventario">Volver al inventario</a>',503,{'Retry-After':'60'})
def log(e,a,d,t): write('HISTORIAL',dict(fecha=now(),equipo=e,accion=a,detalle=d,tecnico=t))
def get(n,id):
 for r in rows(n):
  if r.get('id')==id:return r.copy()
 abort(404)
@app.before_request
def guard():
 if request.endpoint in ('login','static'):return
 if not os.getenv('APP_PASSWORD'): return 'Configure APP_PASSWORD en .env o Render',503
 if not session.get('auth'):return redirect(url_for('login'))
 if request.method=='POST' and not secrets.compare_digest(request.form.get('csrf',''),session.get('csrf','!')):abort(403)
@app.route('/login',methods=['GET','POST'])
def login():
 error=''
 if request.method=='POST':
  if os.getenv('APP_PASSWORD') and secrets.compare_digest(request.form.get('password',''),os.environ['APP_PASSWORD']):
   session.clear();session.update(auth=True,csrf=secrets.token_hex(24));return redirect('/')
  error='Contraseña incorrecta'
 return render_template('login.html',error=error)
@app.post('/logout')
def logout():session.clear();return redirect('/login')
def data():
 es=[e for e in rows('EQUIPOS') if e['archivado']!='1']; fs=rows('FALLAS'); q=request.args.get('q','').lower(); empresa=request.args.get('empresa',''); dep=request.args.get('departamento',''); ubicacion=request.args.get('ubicacion',''); tipo=request.args.get('tipo',''); marca=request.args.get('marca',''); problema=request.args.get('problema',''); combo=request.args.get('combo',''); estado=request.args.get('estado','')
 for e in es:
  e['fallas']=[f for f in fs if f['equipo']==e['id']]; e['activas']=[f for f in e['fallas'] if f['estado']!='Reparado']; e['situacion']='Requiere reemplazo' if any(f['estado']=='Requiere reemplazo' for f in e['activas']) else ('Con fallas' if e['activas'] else 'Operativo')
 return [e for e in es if (not q or q in ' '.join(str(v) for v in e.values()).lower()) and (not empresa or e['empresa']==empresa) and (not dep or e['departamento']==dep) and (not ubicacion or e['ubicacion'].strip().casefold()==ubicacion.strip().casefold()) and (not tipo or e['tipo']==tipo) and (not marca or e['marca']==marca) and (not estado or e['situacion']==estado) and (not problema or any(f['problema']==problema for f in e['activas'])) and (not combo or combo=='|'.join(sorted({f['problema'] for f in e['activas']})))]
def dashboard_summary(es):
 brands=sorted({e['marca'] for e in es if e['marca']} | {'HP','Dell','Lenovo','Acer','Asus','Otros'})
 matrix={p:{b:sum(e['marca']==b and any(f['problema']==p for f in e['activas']) for e in es) for b in brands} for p in PROBLEMAS}
 combos={}
 for e in es:
  problems=sorted({f['problema'] for f in e['activas']})
  if len(problems)>1:
   key=(e['marca'],'|'.join(problems)); combos[key]=combos.get(key,0)+1
 def link(**changes):
  args=request.args.to_dict(); args.update(changes)
  return url_for('index',view='danados',**args)
 return dict(brands=brands,matrix=matrix,brand_stats=[(b,sum(e['marca']==b for e in es),sum(e['marca']==b and bool(e['activas']) for e in es)) for b in brands],combos=sorted([(b,c,n) for (b,c),n in combos.items()],key=lambda x:(-x[2],x[0],x[1])),companies=[(c,sum(e['empresa']==c and e['tipo']=='Notebook' and bool(e['activas']) for e in es),sum(e['empresa']==c and e['tipo']=='PC' and bool(e['activas']) for e in es),sum(e['empresa']==c and bool(e['activas']) for e in es)) for c in sorted({e['empresa'] for e in es})],link=link)
@app.route('/')
@app.route('/vista/<view>')
def index(view='dashboard'):
 es=data(); fs=[f for e in es for f in e['activas']]; allf=[f for e in es for f in e['fallas']]; counts={p:sum(f['problema']==p for f in fs) for p in PROBLEMAS}; deps=rows('DEPARTAMENTOS'); hist=rows('HISTORIAL') if view in ['historial','productividad'] else []; tech=rows('TECNICOS');
 if view=='danados':es=[e for e in es if e['activas']]
 if view=='reemplazos':es=[e for e in es if e['situacion']=='Requiere reemplazo']
 return render_template('index.html',view=view,ubicaciones=sorted({r['ubicacion'].strip() for r in rows('EQUIPOS') if r['archivado']!='1' and r['ubicacion'].strip()},key=str.casefold),summary=dashboard_summary(es),es=es,fs=fs,counts=counts,deps=deps,tech=tech,hist=hist[::-1],allf=allf,problemas=PROBLEMAS,estados=ESTADOS,stats=[len(es),sum(e['tipo']=='Notebook' for e in es),sum(e['tipo']=='PC' for e in es),sum(bool(e['activas']) for e in es),sum(not e['activas'] and bool(e['fallas']) for e in es),sum(e['situacion']=='Requiere reemplazo' for e in es)])
@app.route('/equipo',methods=['GET','POST'])
@app.route('/equipo/<id>',methods=['GET','POST'])
def equipo(id=None):
 if request.method=='POST':
  with lock:
   token=request.form.get('submission_id','')
   if len(token)!=32 or any(c not in '0123456789abcdef' for c in token):abort(400)
   for k,v in list(completed.items()):
    if time.monotonic()-v[0]>3600:completed.pop(k,None)
   if token in completed:return redirect(url_for('index',view='inventario',saved=1) if not id else url_for('equipo',id=completed[token][1],saved=1),code=303)
   target=id or 'EQ-'+token.upper()
   existing=next((r.copy() for r in rows('EQUIPOS') if r['id']==target),None)
   e=get('EQUIPOS',id) if id else (existing or {})
   fs=[f for f in rows('FALLAS') if f['equipo']==target]; deps=rows('DEPARTAMENTOS')
   d={k:request.form.get(k,'').strip() for k in SCHEMA['EQUIPOS'].split()}; d.update(id=target,fecha=e.get('fecha',now()),archivado=e.get('archivado','0'))
   if d['antiguedad'] and (not d['antiguedad'].isascii() or not d['antiguedad'].isdigit() or len(d['antiguedad'])>2):abort(400)
   if not all(d[k] for k in ('funcionario','tecnico','tipo','empresa','departamento','marca','estado','prioridad','cedula','ubicacion')):abort(400)
   for k,opts in [('tipo',['Notebook','PC']),('marca',['HP','Dell','Lenovo','Acer','Asus','Otros']),('estado',['Operativo','Operativo con fallas','Fuera de servicio']),('prioridad',['Normal','Alta','Urgente'])]:
    d[k]=next((v for v in opts if v.casefold()==d[k].casefold()),d[k])
   match=next((x for x in deps if x['empresa'].casefold()==d['empresa'].casefold() and x['departamento'].casefold()==d['departamento'].casefold()),None)
   if match: d.update(empresa=match['empresa'],departamento=match['departamento'])
   else:
    d['empresa']=next((x['empresa'] for x in deps if x['empresa'].casefold()==d['empresa'].casefold()),d['empresa'].upper()); d['departamento']=d['departamento'].upper()
    write('DEPARTAMENTOS',dict(empresa=d['empresa'],departamento=d['departamento']))
   match=next((x for x in rows('TECNICOS') if x['nombre'].casefold()==d['tecnico'].casefold()),None)
   if match: d['tecnico']=match['nombre']
   else: write('TECNICOS',dict(nombre=d['tecnico']))
   if id or not existing:
    write('EQUIPOS',d,e.get('_row')); log(d['id'],'Edición' if id else 'Registro',json.dumps({k:[e.get(k,''),v] for k,v in d.items() if e.get(k,'')!=v},ensure_ascii=False),d['tecnico'])
   for p in set(request.form.getlist('problemas')) & set(PROBLEMAS):
    if not any(f['problema']==p and f['estado']!='Reparado' for f in fs):
     write('FALLAS',dict(id=uuid.uuid4().hex,equipo=d['id'],problema=p,estado='Pendiente',tecnico=d['tecnico'],fecha=now(),actualizado=now()));log(d['id'],'Nueva falla',p,d['tecnico'])
   completed[token]=(time.monotonic(),d['id'])
  return redirect(url_for('equipo',id=d['id'],saved=1) if id else url_for('index',view='inventario',saved=1),code=303)
 e=get('EQUIPOS',id) if id else {}; fs=[f for f in rows('FALLAS') if f['equipo']==id] if id else []; deps=rows('DEPARTAMENTOS')
 return render_template('equipo.html',submission_id=uuid.uuid4().hex,e=e,fs=fs,deps=deps,problemas=PROBLEMAS,estados=ESTADOS,hist=[h for h in rows('HISTORIAL')[::-1] if h['equipo']==id],tech=rows('TECNICOS'),catalogos={k:sorted({r[k] for r in rows('EQUIPOS') if r[k]}) for k in ('tipo','marca','estado','prioridad')})
@app.post('/falla/<id>')
def falla(id):
 with lock:
  f=get('FALLAS',id); estado=request.form['estado']; tecnico=request.form['tecnico'].strip(); costo=request.form.get('costo','0') or '0'
  if estado not in ESTADOS or not tecnico or not costo.isdigit():abort(400)
  old=f.copy(); f.update(estado=estado,tecnico=tecnico,repuesto=request.form.get('repuesto',''),costo=costo,actualizado=now());write('FALLAS',f,f['_row']);log(f['equipo'],'Actualización de falla',f"{f['problema']}: {old['estado']} → {estado}; repuesto: {f['repuesto']}; costo: {costo}; {request.form.get('detalle','')}",tecnico)
 if request.form.get('volver_equipo')=='1':
  return redirect(url_for('equipo',id=f['equipo'],updated=1,_anchor='fallas-equipo'),code=303)
 return redirect(url_for('index',view='reparaciones',updated=1),code=303)
@app.post('/archivar/<id>')
def archivar(id):
 with lock:
  e=get('EQUIPOS',id);e['archivado']='0' if e['archivado']=='1' else '1';write('EQUIPOS',e,e['_row']);log(id,'Archivo/restauración',e['archivado'],request.form.get('tecnico') or e['tecnico'])
 return redirect('/vista/inventario')
@app.post('/catalogo')
def catalogo():
 with lock:
  empresa=request.form.get('empresa','').strip(); dep=request.form.get('departamento','').strip(); nombre=request.form.get('nombre','').strip()
  if empresa and dep and not any(x['empresa']==empresa and x['departamento']==dep for x in rows('DEPARTAMENTOS')):write('DEPARTAMENTOS',dict(empresa=empresa,departamento=dep))
  if nombre and not any(x['nombre']==nombre for x in rows('TECNICOS')):write('TECNICOS',dict(nombre=nombre))
 return redirect('/vista/configuracion')
@app.get('/export/<fmt>')
def export(fmt):
 es=data(); out=io.BytesIO(); headers=['Código','Cédula','Funcionario','Empresa','Departamento','Ubicación','Tipo','Marca','Antigüedad (años)','Situación','Fallas pendientes','Observaciones']
 records=[[e['id'],e['cedula'],e['funcionario'],e['empresa'],e['departamento'],e['ubicacion'],e['tipo'],e['marca'],e['antiguedad'],e['situacion'],', '.join(f['problema'] for f in e['activas']),e['observaciones']] for e in es]
 if fmt=='xlsx':
  w=Workbook();s=w.active;s.title='Inventario';s.append(headers)
  for r in records:
   s.append(r)
   for c in s[s.max_row]:c.data_type='s'
  s.freeze_panes='A2';s.auto_filter.ref=s.dimensions
  for col in s.columns:s.column_dimensions[col[0].column_letter].width=24
  w.save(out)
 elif fmt=='pdf':
  styles=getSampleStyleSheet(); story=[Paragraph('TUPI | Informe de activos TI',styles['Title'])]
  for r in records:story.extend([Paragraph(escape(' | '.join(f'{k}: {v}' for k,v in zip(headers,r))),styles['BodyText']),Spacer(1,8)])
  SimpleDocTemplate(out).build(story)
 else:abort(404)
 out.seek(0);return send_file(out,download_name='inventario.'+fmt,as_attachment=True)
@app.get('/archivados')
def archivados():return render_template('archivados.html',es=[e for e in rows('EQUIPOS') if e['archivado']=='1'])
if __name__=='__main__':app.run(port=int(os.getenv('PORT','8085')))
