import os,json,uuid,io,time,threading,secrets
from datetime import datetime
from zoneinfo import ZoneInfo
from functools import wraps
from flask import Flask,render_template,request,redirect,url_for,session,abort,send_file,flash
from dotenv import load_dotenv
import gspread
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer
from reportlab.lib.styles import getSampleStyleSheet
from xml.sax.saxutils import escape
load_dotenv()
app=Flask(__name__); app.secret_key=os.getenv('SECRET_KEY') or secrets.token_hex(32)
app.config.update(SESSION_COOKIE_HTTPONLY=True,SESSION_COOKIE_SAMESITE='Lax',SESSION_COOKIE_SECURE=bool(os.getenv('RENDER')))
SCHEMA={'EQUIPOS':'id cedula funcionario empresa departamento ubicacion tipo marca estado prioridad tecnico observaciones fecha archivado antiguedad item modelo serie','FALLAS':'id equipo problema estado tecnico repuesto costo fecha actualizado','HISTORIAL':'fecha equipo tecnico accion detalle','DEPARTAMENTOS':'empresa departamento','TECNICOS':'nombre'}
PROBLEMAS=['Teclado dañado','Falta de teclado','Bisagra dañada','Pantalla dañada','Batería defectuosa','Carcasa dañada','Touchpad dañado','Cargador dañado','Mouse dañado','Monitor dañado','Fuente dañada','Disco defectuoso','RAM insuficiente','Placa madre dañada','Sobrecalentamiento','Bajo rendimiento','Equipo obsoleto','Otros']
ESTADOS=['Pendiente','En proceso','Esperando repuesto','Reparado','Requiere reemplazo']
lock=threading.RLock(); book=None; cache={}
def now(): return datetime.now(ZoneInfo('America/Asuncion')).strftime('%Y-%m-%d %H:%M:%S')
def sheet(name):
 global book
 if book is None:
  raw=os.getenv('GOOGLE_CREDENTIALS_JSON'); gc=gspread.service_account_from_dict(json.loads(raw)) if raw else gspread.service_account(filename=os.getenv('GOOGLE_CREDENTIALS_FILE','credenciales.json'))
  book=gc.open_by_key(os.environ['GOOGLE_SHEET_ID']); existing={s.title for s in book.worksheets()}
  for n,h in SCHEMA.items():
   if n not in existing:
    w=book.add_worksheet(title=n,rows=1000,cols=20); w.append_row(h.split(),value_input_option='RAW')
    if n=='DEPARTAMENTOS': w.append_rows([[e,'Administración'] for e in ['TUPI RUVICHA','GLOBO','BELLAVISTA']],value_input_option='RAW')
 w=book.worksheet(name)
 return w
def layout(n,w,values):
 # Preserve existing column positions; add missing fields only at the end.
 import unicodedata
 def normalize(v):
  return ''.join(c for c in unicodedata.normalize('NFKD',str(v).strip().casefold()) if not unicodedata.combining(c))
 expected=SCHEMA[n].split()
 actual=list(values[0]) if values else []
 width=max([len(actual)]+[len(r) for r in values[1:]])
 actual += ['']*(width-len(actual))
 keys=[normalize(v) for v in actual]
 nonempty=[k for k in keys if k]
 if len(nonempty)!=len(set(nonempty)):
  raise RuntimeError('Encabezados duplicados en '+n+'; revisar sin mover datos')
 missing=[k for k in expected if k not in keys]
 if missing:
  start=len(actual)+1
  end=len(actual)+len(missing)
  if w.col_count<end: w.add_cols(end-w.col_count)
  w.update(range_name=gspread.utils.rowcol_to_a1(1,start)+':'+gspread.utils.rowcol_to_a1(1,end),values=[missing],value_input_option='RAW')
  keys.extend(missing)
 return keys

def rows(n):
 with lock:
  if n not in cache or time.monotonic()-cache[n][0]>20:
   w=sheet(n); values=w.get_all_values(); keys=layout(n,w,values)
   records=[]
   for i,r in enumerate(values[1:],2):
    if not any(r): continue
    d={k:'' for k in SCHEMA[n].split()}
    d.update({k:r[j] for j,k in enumerate(keys) if k in d and j<len(r)})
    d['_row']=i; records.append(d)
   cache[n]=(time.monotonic(),records)
  return cache[n][1]

def write(n,d,row=None):
 with lock:
  w=sheet(n); keys=layout(n,w,w.get_all_values())
  if row:
   updates=[{'range':gspread.utils.rowcol_to_a1(row,j+1),'values':[[str(d[k])]]} for j,k in enumerate(keys) if k in SCHEMA[n].split() and k in d]
   if updates: w.batch_update(updates,value_input_option='RAW')
  else:
   w.append_row([str(d.get(k,'')) if k in SCHEMA[n].split() else '' for k in keys],value_input_option='RAW',table_range='A1')
  cache.pop(n,None)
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
DEFAULTS={'tipo':['Notebook','PC'],'marca':['HP','Dell','Lenovo','Acer','Asus','Otros'],'estado':['Operativo','Operativo con fallas','Fuera de servicio'],'prioridad':['Normal','Alta','Urgente']}
def opciones():
 es=rows('EQUIPOS'); deps=rows('DEPARTAMENTOS'); tech=rows('TECNICOS')
 result={k:list(dict.fromkeys(v+[e[k] for e in es if e[k]])) for k,v in DEFAULTS.items()}
 for k in ('empresa','departamento','tecnico'):
  extra=[d[k] for d in deps if d[k]] if k!='tecnico' else [t['nombre'] for t in tech if t['nombre']]
  result[k]=list(dict.fromkeys(extra+[e[k] for e in es if e[k]]))
 return result
def data():
 es=[e for e in rows('EQUIPOS') if e['archivado']!='1']; fs=rows('FALLAS'); q=request.args.get('q','').lower(); empresa=request.args.get('empresa',''); dep=request.args.get('departamento',''); tipo=request.args.get('tipo',''); marca=request.args.get('marca',''); problema=request.args.get('problema',''); estado=request.args.get('estado','')
 for e in es:
  e['fallas']=[f for f in fs if f['equipo']==e['id']]; e['activas']=[f for f in e['fallas'] if f['estado']!='Reparado']; e['situacion']='Requiere reemplazo' if any(f['estado']=='Requiere reemplazo' for f in e['activas']) else ('Con fallas' if e['activas'] else 'Operativo')
 return [e for e in es if (not q or q in ' '.join(str(v) for v in e.values()).lower()) and (not empresa or e['empresa']==empresa) and (not dep or e['departamento']==dep) and (not tipo or e['tipo']==tipo) and (not marca or e['marca']==marca) and (not estado or e['situacion']==estado) and (not problema or any(f['problema']==problema for f in e['activas']))]
@app.route('/')
@app.route('/vista/<view>')
def index(view='dashboard'):
 es=data(); fs=[f for e in es for f in e['activas']]; allf=[f for e in es for f in e['fallas']]; counts={p:sum(f['problema']==p for f in fs) for p in PROBLEMAS}; deps=rows('DEPARTAMENTOS'); hist=rows('HISTORIAL') if view in ['historial','productividad'] else []; tech=rows('TECNICOS');
 if view=='danados':es=[e for e in es if e['activas']]
 if view=='reemplazos':es=[e for e in es if e['situacion']=='Requiere reemplazo']
 return render_template('index.html',opciones=opciones(),view=view,es=es,fs=fs,counts=counts,deps=deps,tech=tech,hist=hist[::-1],allf=allf,problemas=PROBLEMAS,estados=ESTADOS,stats=[len(es),sum(e['tipo']=='Notebook' for e in es),sum(e['tipo'].casefold() in ('pc','computadora de mesa','computadora de escritorio') for e in es),sum(bool(e['activas']) for e in es),sum(not e['activas'] and bool(e['fallas']) for e in es),sum(e['situacion']=='Requiere reemplazo' for e in es)])
@app.route('/equipo',methods=['GET','POST'])
@app.route('/equipo/<id>',methods=['GET','POST'])
def equipo(id=None):
 e=get('EQUIPOS',id) if id else {}; fs=[f for f in rows('FALLAS') if f['equipo']==id]; deps=rows('DEPARTAMENTOS')
 if request.method=='POST':
  with lock:
   for n in ('EQUIPOS','FALLAS','DEPARTAMENTOS','TECNICOS'): cache.pop(n,None)
   existing=rows('EQUIPOS'); e=get('EQUIPOS',id) if id else {}; fs=[f for f in rows('FALLAS') if f['equipo']==id]; deps=rows('DEPARTAMENTOS')
   d={k:request.form.get(k,e.get(k,'')).strip() for k in SCHEMA['EQUIPOS'].split()}; d.update(id=id or 'EQ-'+uuid.uuid4().hex[:10].upper(),fecha=e.get('fecha',now()),archivado=e.get('archivado','0'))
   if not all(d[k] for k in ('funcionario','tecnico','tipo','empresa','departamento')):abort(400)
   for k,opts in opciones().items():
    d[k]=next((x for x in opts if x.casefold()==d[k].casefold()),d[k])
   norm=lambda x: ''.join(c for c in str(x).casefold() if c.isalnum())
   def duplicate(x):
    if x['id']==id:return False
    if d['serie'] and x.get('serie') and norm(d['serie'])==norm(x['serie']):return True
    same_person=(norm(d['cedula'])==norm(x['cedula']) if d['cedula'] and x['cedula'] else norm(d['funcionario'])==norm(x['funcionario']))
    if not same_person or x['archivado']=='1':return False
    return not (d['serie'] and x.get('serie') and norm(d['serie'])!=norm(x['serie']))
   conflict=next((x for x in existing if duplicate(x)),None)
   if conflict:
    flash('No se guardó: existe un equipo para este funcionario o número de serie. Revisá el registro '+conflict['id']+'.','error')
    return render_template('equipo.html',opciones=opciones(),e=d if id else {},draft=d,fs=fs,deps=deps,problemas=PROBLEMAS,estados=ESTADOS),409
   d['item']=e.get('item') or str(max([int(x['item']) for x in existing if x.get('item','').isdigit()]+[0])+1)
   if not any(x['empresa']==d['empresa'] and x['departamento']==d['departamento'] for x in deps):write('DEPARTAMENTOS',dict(empresa=d['empresa'],departamento=d['departamento']))
   if not any(x['nombre']==d['tecnico'] for x in rows('TECNICOS')):write('TECNICOS',dict(nombre=d['tecnico']))
   write('EQUIPOS',d,e.get('_row')); log(d['id'],'Edición' if id else 'Registro',json.dumps({k:[e.get(k,''),v] for k,v in d.items() if e.get(k,'')!=v},ensure_ascii=False),d['tecnico'])
   for p in set(request.form.getlist('problemas')) & set(PROBLEMAS):
    if not any(f['problema']==p and f['estado']!='Reparado' for f in fs):
     write('FALLAS',dict(id=uuid.uuid4().hex,equipo=d['id'],problema=p,estado='Pendiente',tecnico=d['tecnico'],fecha=now(),actualizado=now()));log(d['id'],'Nueva falla',p,d['tecnico'])
  flash(('Equipo actualizado correctamente' if id else 'Equipo registrado correctamente')+' · Ítem '+d['item']+' · '+d['funcionario'],'success')
  return redirect(url_for('equipo',id=d['id']) if id else url_for('equipo'), code=303)
 return render_template('equipo.html',opciones=opciones(),e=e,fs=fs,deps=deps,problemas=PROBLEMAS,estados=ESTADOS,hist=[h for h in rows('HISTORIAL')[::-1] if h['equipo']==id],tech=rows('TECNICOS'))
@app.post('/falla/<id>')
def falla(id):
 with lock:
  f=get('FALLAS',id); estado=request.form['estado']; tecnico=request.form['tecnico'].strip(); costo=request.form.get('costo','0') or '0'
  if estado not in ESTADOS or not tecnico or not costo.isdigit():abort(400)
  old=f.copy(); f.update(estado=estado,tecnico=tecnico,repuesto=request.form.get('repuesto',''),costo=costo,actualizado=now());write('FALLAS',f,f['_row']);log(f['equipo'],'Actualización de falla',f"{f['problema']}: {old['estado']} → {estado}; repuesto: {f['repuesto']}; costo: {costo}; {request.form.get('detalle','')}",tecnico)
 flash('Reparación guardada correctamente.','success')
 return redirect(url_for('equipo',id=f['equipo']))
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
 es=data(); out=io.BytesIO(); headers=['Ítem','Modelo','Antigüedad','Serie','Código','Funcionario','Empresa','Departamento','Tipo','Marca','Situación','Fallas pendientes','Observaciones']
 records=[[e['item'],e['modelo'],e['antiguedad'],e['serie'],e['id'],e['funcionario'],e['empresa'],e['departamento'],e['tipo'],e['marca'],e['situacion'],', '.join(f['problema'] for f in e['activas']),e['observaciones']] for e in es]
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
  for r in records:story.extend([Paragraph(escape(' | '.join(r)),styles['BodyText']),Spacer(1,8)])
  SimpleDocTemplate(out).build(story)
 else:abort(404)
 out.seek(0);return send_file(out,download_name='inventario.'+fmt,as_attachment=True)
@app.get('/archivados')
def archivados():return render_template('archivados.html',es=[e for e in rows('EQUIPOS') if e['archivado']=='1'])
if __name__=='__main__':app.run(port=int(os.getenv('PORT','8085')))
