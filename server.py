#!/usr/bin/env python3
import json, os, sqlite3, mimetypes
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse
from datetime import datetime
import xlsxwriter

BASE=os.path.dirname(os.path.abspath(__file__))
DB=os.path.join(BASE,'registros_tfg.sqlite3')
XLSX=os.path.join(BASE,'registros_tfg.xlsx')

FIELDS=[
'estudios','curso_academico','convocatoria','alumno_apellidos','alumno_nombre','alumno_dni','alumno_email','alumno_telefono','titulo_tfg',
'director1_dni','director1_nombre','director1_institucion','director2_dni','director2_nombre','director2_institucion',
'tribunal_presidente','tribunal_vocal','tribunal_secretario','director_evaluador','dir_a','dir_b','dir_subtotal','dir_c','dir_d','dir_total','director_calif_num','director_calif_texto','firma_director1','firma_director2',
'apto','trib_a','trib_b','trib_subtotal','trib_c','trib_d','trib_total','observaciones','tutor_observacion1','tutor_observacion2','tutor_observacion3','fondo_bibliografico','nota_acta_num','nota_acta_texto','fecha_dia','fecha_mes','fecha_anio','firma_presidente','firma_secretario','firma_vocal','firma_alumno','saved_at']

HEADERS={
'estudios':'Estudios','curso_academico':'Curso académico','convocatoria':'Convocatoria','alumno_apellidos':'Alumno - Apellidos','alumno_nombre':'Alumno - Nombre','alumno_dni':'DNI/Pasaporte','alumno_email':'E-mail','alumno_telefono':'Teléfono','titulo_tfg':'Título TFG',
'director1_dni':'Director 1 DNI','director1_nombre':'Director 1 Nombre','director1_institucion':'Director 1 Institución','director2_dni':'Director 2 DNI','director2_nombre':'Director 2 Nombre','director2_institucion':'Director 2 Institución',
'tribunal_presidente':'Tribunal - Presidente','tribunal_vocal':'Tribunal - Vocal','tribunal_secretario':'Tribunal - Secretario','director_evaluador':'Director evaluador','dir_a':'Dir A','dir_b':'Dir B','dir_subtotal':'Dir subtotal','dir_c':'Dir C','dir_d':'Dir D','dir_total':'Dir total','director_calif_num':'Calificación director num.','director_calif_texto':'Calificación director texto','firma_director1':'Fdo. Director 1','firma_director2':'Fdo. Director 2',
'apto':'Apto/No Apto','trib_a':'Trib A','trib_b':'Trib B','trib_subtotal':'Trib subtotal','trib_c':'Trib C','trib_d':'Trib D','trib_total':'Trib total','observaciones':'Observaciones / indicios de calidad','tutor_observacion1':'Tutor obs. 1','tutor_observacion2':'Tutor obs. 2','tutor_observacion3':'Tutor obs. 3','fondo_bibliografico':'Fondo bibliográfico','nota_acta_num':'Nota acta num.','nota_acta_texto':'Nota acta texto','fecha_dia':'Día','fecha_mes':'Mes','fecha_anio':'Año','firma_presidente':'Fdo. Presidente','firma_secretario':'Fdo. Secretario','firma_vocal':'Fdo. Vocal','firma_alumno':'Fdo. Alumno','saved_at':'Fecha/hora registro'}

NUMERIC={'dir_a','dir_b','dir_subtotal','dir_c','dir_d','dir_total','director_calif_num','trib_a','trib_b','trib_subtotal','trib_c','trib_d','trib_total','nota_acta_num'}

def conn():
    c=sqlite3.connect(DB)
    c.execute('CREATE TABLE IF NOT EXISTS entries (id INTEGER PRIMARY KEY AUTOINCREMENT, created_at TEXT NOT NULL, payload TEXT NOT NULL)')
    c.commit(); return c

def write_excel():
    c=conn(); rows=c.execute('SELECT id,created_at,payload FROM entries ORDER BY id').fetchall(); c.close()
    wb=xlsxwriter.Workbook(XLSX)
    ws=wb.add_worksheet('Registros TFG')
    fmt_head=wb.add_format({'bold':True,'bg_color':'#6B2A83','font_color':'white','border':1,'text_wrap':True,'valign':'vcenter'})
    fmt_text=wb.add_format({'border':1,'valign':'top','text_wrap':True})
    fmt_num=wb.add_format({'border':1,'num_format':'0.00','valign':'top'})
    headers=['ID','Creado']+[HEADERS[f] for f in FIELDS]
    for col,h in enumerate(headers): ws.write(0,col,h,fmt_head)
    for r,(rid,created,payload) in enumerate(rows,1):
        d=json.loads(payload); ws.write_number(r,0,rid,fmt_num); ws.write(r,1,created,fmt_text)
        for idx,f in enumerate(FIELDS,2):
            v=d.get(f,'')
            if f in NUMERIC and v not in ('',None):
                try: ws.write_number(r,idx,float(v),fmt_num); continue
                except: pass
            ws.write(r,idx,v,fmt_text)
    ws.freeze_panes(1,2); ws.autofilter(0,0,max(1,len(rows)),len(headers)-1)
    ws.set_row(0,34)
    for col in range(len(headers)): ws.set_column(col,col,14)
    ws.set_column(0,1,11); ws.set_column(2,2,28); ws.set_column(10,10,36); ws.set_column(37,37,45)
    meta=wb.add_worksheet('Información')
    meta.write('A1','Archivo generado automáticamente por la plantilla HTML5 del Acta TFG.')
    meta.write('A2','Cada pulsación de “Guardar entrada” añade un registro y regenera este Excel.')
    wb.close()

def save_entry(data):
    # Recalculate server-side to avoid trusting derived client values.
    def num(k):
        try:return float(data.get(k) or 0)
        except:return 0.0
    for p in ('dir','trib'):
        sub=num(p+'_a')+num(p+'_b'); total=sub+num(p+'_c')+num(p+'_d')
        data[p+'_subtotal']=round(sub,2); data[p+'_total']=round(total,2)
    if not data.get('nota_acta_num'):
        data['nota_acta_num']=round(.2*num('dir_total')+.8*num('trib_total'),2)
    now=datetime.now().astimezone().isoformat(timespec='seconds')
    data['saved_at']=data.get('saved_at') or now
    c=conn(); cur=c.execute('INSERT INTO entries(created_at,payload) VALUES (?,?)',(now,json.dumps(data,ensure_ascii=False))); rid=cur.lastrowid;c.commit();c.close();write_excel();return rid

class Handler(BaseHTTPRequestHandler):
    def _json(self,obj,status=200):
        body=json.dumps(obj,ensure_ascii=False).encode(); self.send_response(status);self.send_header('Content-Type','application/json; charset=utf-8');self.send_header('Content-Length',str(len(body)));self.end_headers();self.wfile.write(body)
    def do_POST(self):
        if urlparse(self.path).path!='/api/save': return self._json({'error':'Ruta no encontrada'},404)
        try:
            n=int(self.headers.get('Content-Length','0')); data=json.loads(self.rfile.read(n).decode('utf-8'))
            if not data.get('estudios') or not data.get('curso_academico') or not data.get('alumno_apellidos') or not data.get('alumno_nombre'):
                return self._json({'error':'Faltan campos obligatorios'},400)
            rid=save_entry(data); self._json({'ok':True,'id':rid})
        except Exception as e:self._json({'error':str(e)},500)
    def do_GET(self):
        path=urlparse(self.path).path
        if path=='/download/excel':
            if not os.path.exists(XLSX): write_excel()
            return self._file(XLSX,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',download='registros_tfg.xlsx')
        if path=='/': path='/index.html'
        target=os.path.abspath(os.path.join(BASE,path.lstrip('/')))
        if not target.startswith(BASE) or not os.path.isfile(target): return self.send_error(404)
        self._file(target,mimetypes.guess_type(target)[0] or 'application/octet-stream')
    def _file(self,path,ctype,download=None):
        data=open(path,'rb').read(); self.send_response(200);self.send_header('Content-Type',ctype);self.send_header('Content-Length',str(len(data)))
        if download:self.send_header('Content-Disposition',f'attachment; filename="{download}"')
        self.end_headers();self.wfile.write(data)
    def log_message(self,fmt,*args): print('[HTTP]',fmt%args)

if __name__=='__main__':
    write_excel()
    host=os.environ.get('HOST','127.0.0.1'); port=int(os.environ.get('PORT','8000'))
    print(f'Acta TFG disponible en http://{host}:{port}')
    print('Ctrl+C para detener el servidor.')
    ThreadingHTTPServer((host,port),Handler).serve_forever()
