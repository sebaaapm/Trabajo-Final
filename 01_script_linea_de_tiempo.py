# Ejecutar en la carpeta que contiene el Excel correspondiente.
# Dependencias: pip install openpyxl cairosvg matplotlib
# El código exporta el gráfico en PNG y SVG.
from pathlib import Path
from datetime import date,timedelta
from xml.sax.saxutils import escape
import cairosvg
from openpyxl import load_workbook
P=Path(__file__).resolve().parent
# Entrada: hoja documental del Excel (fechas, rótulos y periodos).
wb=load_workbook(P/'01_excel_linea_de_tiempo.xlsx', read_only=True, data_only=True)
records=wb['Hitos y periodos'].values
headers=next(records)
rows={r[0]:dict(zip(headers,r)) for r in records if r[0]}
wb.close()
def periodo(id):
    return rows[id]['Fecha del hecho'].split(' a ')
def fecha(id):
    return rows[id]['Fecha del marcador']
def rotulo(id):
    return rows[id]['Rótulo gráfico']
def fecha_breve(value):
    d=date.fromisoformat(value)
    return f'{d.day} '+['ene.','feb.','mar.','abr.','may.','jun.','jul.','ago.','sep.','oct.','nov.','dic.'][d.month-1]
W,H=2500,1300
ink='#19232D'; muted='#506070'; axis='#637381'; orange='#D46B31'; blue='#196BA0'; green='#398B68'; grey='#83909B'; emph='#235E46'
start=date(2025,12,1); end=date(2026,3,1); step=25.8; left=88; Y=620
D=lambda s:date.fromisoformat(s)
def x(s):return left+(D(s)-start).days*step
s=[f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}" width="{W}" height="{H}"><rect width="100%" height="100%" fill="white"/>']
def add(v):s.append(v)
def txt(xx,yy,t,size=30,c=ink,weight=400,anchor='middle'):
 add(f'<text x="{xx:.2f}" y="{yy:.2f}" font-family="Arial,Liberation Sans,sans-serif" font-size="{size}" font-weight="{weight}" fill="{c}" text-anchor="{anchor}">{escape(t)}</text>')
def line(a,b,c,d,col=axis,w=2,dash=None):add(f'<line x1="{a}" y1="{b}" x2="{c}" y2="{d}" stroke="{col}" stroke-width="{w}"'+(f' stroke-dasharray="{dash}"' if dash else '')+'/>')
def rect(xx,yy,w,h,c,r=0,stroke='none',sw=1):add(f'<rect x="{xx}" y="{yy}" width="{w}" height="{h}" rx="{r}" fill="{c}" stroke="{stroke}" stroke-width="{sw}"/>')
def dot(xx,yy,c,r=11,stroke='white',sw=2):add(f'<circle cx="{xx}" cy="{yy}" r="{r}" fill="{c}" stroke="{stroke}" stroke-width="{sw}"/>')
def mid(a,b):return (x(a)+x(b))/2
# Calendar uses actual month lengths, with a fixed day unit.
txt(88,65,'De las reuniones no registradas a la censura y la sucesión presidencial',51,ink,700,'start')
txt(88,112,'Crisis política de José Jerí: 11 ene. – 18 feb. de 2026  |  Antecedentes desde el 26 dic. de 2025',30,muted,400,'start')
months=[('2025-12-01','2026-01-01','DICIEMBRE 2025'),('2026-01-01','2026-02-01','ENERO 2026'),('2026-02-01','2026-03-01','FEBRERO 2026')]
for i,(a,b,t) in enumerate(months):
 rect(x(a),150,x(b)-x(a),55,'#E8EDF1' if i%2==0 else '#F1F4F6')
 txt(mid(a,b),186,t,31,muted,700)
 if i:line(x(a),150,x(a),Y+16,'#CFD7DF',2,'5 8')
# Contextual phase bands: exact calendar days represented by [start, next day).
phases=[]
for id,c in [('F00','#E9EDF0'),('F01','#F7E3D5'),('F02','#E1EDF5'),('F03','#E4EEE9'),('F04','#398B68')]:
    a,b=periodo(id)
    phases.append((a,(D(b)+timedelta(days=1)).isoformat(),c,rotulo(id)))
for a,b,c,t in phases:
 rect(x(a),226,x(b)-x(a),54,c,3)
 txt(mid(a,b),248 if t!='IV' else 260,t,19 if t.startswith('II') else 23,'white' if t=='IV' else ink,700)
 if t!='IV':
  last=(D(b)-timedelta(days=1)).isoformat()
  datestr=f'{D(a).day}–{fecha_breve(last)}' if D(a).month==D(last).month else f'{fecha_breve(a)} – {fecha_breve(last)}'
  txt(mid(a,b),272,datestr,19,muted,400)
a,b=periodo('F04'); right=(D(b)+timedelta(days=1)).isoformat()
txt(x(right)+12,249,'IV · Desenlace',24,emph,700,'start')
txt(x(right)+12,272,f'{D(a).day}–{fecha_breve(b)}',22,muted,400,'start')
# Main axis, weekly ticks within months (equal days, not equally spaced events).
line(left,Y,x('2026-03-01'),Y,axis,2.5)
for a,b,t in months:
 d=D(a)
 while d<D(b):
  xx=x(d.isoformat());line(xx,Y-6,xx,Y+7,'#A5B1BA',1.6)
  txt(xx,Y-42,str(d.day),20,grey,400)
  d+=timedelta(days=7)
# Conectores entre la fecha de cada encuentro y la fecha en que se difundió (A01->H01, A02->H03).
# Se leen del Excel: cada antecedente se une con el hito de prensa que lo reveló.
add('<defs><marker id="flecha" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M0,0 L10,5 L0,10 z" fill="#83909B"/></marker></defs>')
def conector(a,b,lado):
 xa,xb=x(fecha(a)),x(fecha(b))
 if lado=='abajo':
  y0,y1,ra,rb=Y+12,Y+32,11,19
  pts=f'{xa:.2f},{Y+ra} {xa:.2f},{y1} {xb:.2f},{y1} {xb:.2f},{Y+rb+3}'
 else:
  y0,y1,ra,rb=Y-12,Y-26,11,12
  pts=f'{xa:.2f},{Y-ra} {xa:.2f},{y1} {xb:.2f},{y1} {xb:.2f},{Y-rb-2}'
 add(f'<polyline points="{pts}" fill="none" stroke="#83909B" stroke-width="2.4" stroke-dasharray="8 6" marker-end="url(#flecha)"/>')
conector('A01','H01','abajo')
conector('A02','H03','arriba')
# event marker position remains exact; vertical stems run between label and dot.
# date, event lines, side, label y, category, alignment, key marker
items=[
 ('A01',True,454,grey,'middle',False),
 ('A02',False,705,grey,'end',False),
 ('H01',True,435,orange,'middle',True),
 ('H03',False,705,orange,'end',False),
 ('H05',True,488,blue,'middle',False),
 ('H06',False,825,blue,'middle',False),
 ('H09',True,398,green,'middle',False),
 ('H10',False,705,blue,'middle',False),
 ('H11',True,550,orange,'middle',False),
 ('H15',True,385,green,'end',False),
 ('H16',False,705,green,'end',False),
 ('H18',True,488,green,'start',True),
 ('H19',False,825,green,'start',True),
]
# top date is nearest to axis; bottom date is first. Explicit highlight uses larger dot and bold text, not new category.
for id,up,y,c,anchor,key in items:
 dt=fecha_breve(fecha(id)); desc=rotulo(id).splitlines()
 xx=x(fecha(id)); r=(17 if id=='H01' else 16 if id=='H18' else 10) if key else 10
 # label shifted a few pixels when anchored, with stem staying on date
 lx=xx+(-10 if anchor=='end' else 10 if anchor=='start' else 0)
 if up:
  # y is date baseline; event precedes date
  line(xx,y+14,xx,Y-r-1,c if key else axis,3 if key else 1.7)
  for j,t in enumerate(desc):txt(lx,y-35*(len(desc)-j),t,29 if key else 28,ink,700 if key else 400,anchor)
  txt(lx,y,dt,28,c,700,anchor)
 else:
  line(xx,Y+r+1,xx,y-33,c if key else axis,3 if key else 1.7)
  txt(lx,y,dt,28,c,700,anchor)
  for j,t in enumerate(desc):txt(lx,y+35*(j+1),t,29 if key else 28,ink,700 if key else 400,anchor)
 if key:
  kr=17 if id=='H01' else 16 if id=='H18' else 10
  dot(xx,Y,c,kr,'white',2)
 elif id.startswith('A'):dot(xx,Y,'white',11,c,3)
 else:dot(xx,Y,c,r)
# two dates of motion presentation: small separate marks and exact interval annotation
for d in [fecha('H07'),fecha('H08')]:
 xx=x(d);dot(xx,Y-25,green,5,green,0)
line(x(fecha('H07')),Y-25,x(fecha('H08')),Y-25,green,3)
# interval bars below all labels, matching axis endpoints.
def bracket(a,b,y,col):
 xa,xb=x(a),x(b);line(xa,y,xb,y,col,5);line(xa,y-10,xa,y+10,col,3);line(xb,y-10,xb,y+10,col,3)
a,b=periodo('P01'); bracket(a,b,962,green)
txt(x(b)+22,973,f'{D(a).day}–{fecha_breve(b)} · {rotulo("P01")}',32,emph,700,'start')
a,b=periodo('P03'); bracket(a,b,1034,green)
txt(mid(a,b),1082,f'{(D(b)-D(a)).days} días {rotulo("P03")}',34,emph,700)
# Legend and evidence note
line(88,1120,2410,1120,'#DCE3E8',1.5)
for xx,c,t in [(90,grey,'Encuentros previos'),(570,orange,'Revelaciones y respuestas'),(1190,blue,'Investigación y fiscalización'),(1800,green,'Decisiones parlamentarias')]:
 dot(xx,1161,'white' if c==grey else c,10,c if c==grey else 'white',2);txt(xx+22,1170,t,27,muted,400,'start')
txt(88,1215,'Escala diaria uniforme · círculo vacío: antecedente · línea punteada: del encuentro a su difusión · círculo mayor: hito decisivo · barras superiores: etapas · barras inferiores: intervalos.',24,muted,400,'start')
txt(88,1255,'Fuentes: Punto Final (vía RPP), El Comercio, El Peruano, Congreso, Presidencia y La República. Fechas y enlaces por elemento en la tabla de respaldo.',23,muted,400,'start')
add('</svg>');svg='\n'.join(s)
(P/'01_editable_linea_de_tiempo.svg').write_text(svg,encoding='utf-8')
cairosvg.svg2png(bytestring=svg.encode(),write_to=str(P/'01_figura_linea_de_tiempo.png'),output_width=5000,output_height=2600)
