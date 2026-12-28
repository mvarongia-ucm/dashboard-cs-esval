"""Actualiza los datos del dashboard de Experiencia de Clientes (index.html).

Entradas (exports diarios de Smart Report, en Excel):
  1. "..._Horarios de Cierres_Tabla.xlsx"   casos cerrados, acumulado
  2. "..._Reclamos -Requerimientos_Tabla.xlsx"   casos pendientes, foto del día

Uso:
  python3 herramientas/actualizar_dashboard.py CIERRES.xlsx PENDIENTES.xlsx index.html index_nuevo.html AAAA-MM-DD
  (AAAA-MM-DD = fecha de la foto de pendientes; los cierres se toman hasta el día anterior)

Reemplaza la línea "const DATA = ...", agrega la foto del día a "const HIST = ..." (evolución de
pendientes) y actualiza las dos fechas de corte del index.html.
No guarda números de caso ni de suministro: solo códigos agregados.
"""
import sys, openpyxl, json, re, datetime as dt
cier,pend,src,dst,foto=sys.argv[1:6]
foto=dt.date.fromisoformat(foto)
M={'ene':1,'feb':2,'mar':3,'abr':4,'may':5,'jun':6,'jul':7,'ago':8,'sept':9,'sep':9,'oct':10,'nov':11,'dic':12}
MC=['','ene','feb','mar','abr','may','jun','jul','ago','sept','oct','nov','dic']
def p(x):
    a=re.match(r'(\d+) (\w+) (\d+), (\d+):(\d+):(\d+)',x).groups()
    return dt.datetime(int(a[2]),M[a[1]],int(a[0]),int(a[3]),int(a[4]),int(a[5]))
FER={dt.date(*t) for t in [(2026,12,8),(2026,12,25),(2027,1,1),(2027,3,26),(2027,3,27),(2027,5,1),(2027,5,21),(2027,6,21),(2027,6,28),(2027,7,16),(2027,8,15),(2027,9,17),(2027,9,18),(2027,9,19),(2027,10,11),(2027,10,31),(2027,11,1),(2027,12,8),(2027,12,25)]}
def extra(emp,t):
    if t.weekday()>=5 or t.date() in FER: return 1
    hm=t.hour*60+t.minute
    if hm<8*60: return 0
    if t.weekday()==4: return int(hm>=13*60+1)
    return int(hm>=(18*60+31 if emp=='ESVAL' else 18*60+1))
def org(c): return 0 if c=='FISCALIZADORES SISS' else 1 if c=='FISCALIZADOR SERNAC' else 2
def load(f):
    r=list(openpyxl.load_workbook(f,read_only=True).worksheets[0].iter_rows(values_only=True)); h=r[0]
    I={k:h.index(k) for k in h}; I['DH']=[i for i,k in enumerate(h) if str(k).startswith('DIAS_HAB')][0]
    return I,[x for x in r[1:] if x[I['NRO_ATENCION']] not in (None,'null')]
s=open(src,encoding='utf-8').read(); L=s.split('\n')
li=[i for i,l in enumerate(L) if l.startswith('const DATA = ')]; assert len(li)==1; li=li[0]
old=json.loads(L[li][len('const DATA = '):].rstrip().rstrip(';')); D=old['dict']
IC,RC=load(cier); IP,RP=load(pend)
# cierres: el export de Horarios de Cierres es acumulado; se toma hasta el día anterior a la foto
seen=set(); cl=[]
for r in RC:
    k=r[IC['NRO_ATENCION']]
    if k in seen: continue
    if r[IC['FECHA_CIERRE']] in (None,'null',''): continue  # sin fecha de cierre: no está cerrado
    seen.add(k); t=p(r[IC['FECHA_CIERRE']])
    if t.date()<foto: cl.append((r,t))
cerrados=seen
def ix(lst,v):
    if v not in lst: lst.append(v)
    return lst.index(v)
fechas=sorted({t.date().isoformat() for _,t in cl}|set(D['fecha']))
dict_new={'emp':list(D['emp']),'tipo':list(D['tipo']),'cat':list(D['cat']),'rol':list(D['rol']),'origen':D['origen'],'tramo':D['tramo'],'fecha':fechas}
# roles nuevos: se agregan al final (orden alfabético se reconstruye abajo)
C=[]
for r,t in cl:
    e=r[IC['EMPRESA']]
    C.append([ix(dict_new['emp'],e),ix(dict_new['tipo'],r[IC['TIPO_ATENCION']]),ix(dict_new['cat'],r[IC['CATEGORÍA']]),ix(dict_new['rol'],r[IC['ROL_RESPONSABLE']]),fechas.index(t.date().isoformat()),t.hour,extra(e,t),int(r[IC['DH']]),org(r[IC['CANAL_CONTACTO']])])
# conservar cierres antiguos del dashboard que ya no vengan en el export (fechas anteriores al inicio del export)
mind=min(t.date() for _,t in cl).isoformat()
kept=0
for r in old['C']:
    f=D['fecha'][r[4]]
    if f<mind:
        rr=list(r); rr[3]=ix(dict_new['rol'],D['rol'][r[3]]); rr[0]=ix(dict_new['emp'],D['emp'][r[0]]); rr[1]=ix(dict_new['tipo'],D['tipo'][r[1]]); rr[2]=ix(dict_new['cat'],D['cat'][r[2]]); rr[4]=fechas.index(f); C.append(rr); kept+=1
P=[]
for r in RP:
    if r[IP['NRO_ATENCION']] in cerrados: continue
    if str(r[IP['ESTADO Rev']]).upper()!='PENDIENTE': continue
    o=org(r[IP['CANAL_CONTACTO']]); dh=int(r[IP['DH']]); pl=7 if o==1 else 10
    tr=0 if dh<=pl else 1 if dh<=pl+2 else 2 if dh<=19 else 3
    P.append([ix(dict_new['emp'],r[IP['EMPRESA']]),ix(dict_new['tipo'],r[IP['TIPO_ATENCION']]),ix(dict_new['cat'],r[IP['CATEGORÍA']]),ix(dict_new['rol'],r[IP['ROL_RESPONSABLE']]),o,tr,dh,int(dh>pl)])
# reordenar roles alfabéticamente
order=sorted(range(len(dict_new['rol'])),key=lambda i:dict_new['rol'][i]); remap={o:n for n,o in enumerate(order)}
dict_new['rol']=[dict_new['rol'][i] for i in order]
for r in C: r[3]=remap[r[3]]
for r in P: r[3]=remap[r[3]]
L[li]='const DATA = '+json.dumps({'dict':dict_new,'C':C,'P':P},ensure_ascii=False,separators=(',',':'))+';'
# historial diario de pendientes (gráfico de evolución): agrega la foto de hoy, o la reemplaza si ya existe
hi=[i for i,l in enumerate(L) if l.startswith('const HIST = ')]; assert len(hi)==1; hi=hi[0]
H=json.loads(L[hi][len('const HIST = '):].rstrip().rstrip(';')); fi=foto.isoformat()
assert not H['fecha'] or fi>=H['fecha'][-1], 'la foto es anterior a la última del historial'
if fi in H['fecha']: H['R']=[r for r in H['R'] if r[0]!=H['fecha'].index(fi)]
else: H['fecha'].append(fi)
hist={}
for r in P:
    k=(ix(H['emp'],dict_new['emp'][r[0]]),ix(H['tipo'],dict_new['tipo'][r[1]]),ix(H['cat'],dict_new['cat'][r[2]]),ix(H['rol'],dict_new['rol'][r[3]]),r[4]); hist[k]=hist.get(k,0)+1
H['R']+=[[H['fecha'].index(fi),*k,n] for k,n in sorted(hist.items())]
# ingresos por día (según FECHA_INICIO): casos únicos entre cerrados y pendientes, hasta el día anterior a la foto.
# Es completo desde el primer día de cierres del export; los días anteriores que ya estaban guardados se conservan.
ini=dt.date.fromisoformat(mind); fin=foto-dt.timedelta(1); vistos=set(); ing={}
for I,filas in ((IC,RC),(IP,RP)):
    for r in filas:
        n=r[I['NRO_ATENCION']]
        if n in vistos: continue
        vistos.add(n); d=p(r[I['FECHA_INICIO']]).date()
        if not ini<=d<=fin: continue
        k=(d.isoformat(),ix(H['emp'],r[I['EMPRESA']]),ix(H['tipo'],r[I['TIPO_ATENCION']]),ix(H['cat'],r[I['CATEGORÍA']]),ix(H['rol'],r[I['ROL_RESPONSABLE']]),org(r[I['CANAL_CONTACTO']])); ing[k]=ing.get(k,0)+1
G=H.setdefault('ing',{'fecha':[],'R':[]})
for r in G['R']:
    if G['fecha'][r[0]]<mind: ing[(G['fecha'][r[0]],*r[1:6])]=r[6]
d0=min([dt.date.fromisoformat(f) for f in G['fecha'][:1]]+[ini]); dias=[(d0+dt.timedelta(i)).isoformat() for i in range((fin-d0).days+1)]
H['ing']={'fecha':dias,'R':[[dias.index(k[0]),*k[1:],n] for k,n in sorted(ing.items())]}
L[hi]='const HIST = '+json.dumps(H,ensure_ascii=False,separators=(',',':'))+';'
out='\n'.join(L)
ult=max(t.date() for _,t in cl)
def lbl(d): return f'{d.day} {MC[d.month]} {d.year}'
out,n1=re.subn(r'(Fecha de actualización: <b>)[^<]*(</b>)',lambda m:m.group(1)+lbl(ult)+m.group(2),out)
out,n2=re.subn(r'(Foto al )\d+ \w+ \d{4}',lambda m:m.group(1)+lbl(foto),out)
assert n1==1 and n2==1, (n1,n2)
open(dst,'w',encoding='utf-8').write(out)
print(json.dumps({'ingresos_ultimos_dias':{f:sum(r[6] for r in H['ing']['R'] if r[0]==i) for i,f in enumerate(dias) if i>=len(dias)-7},'cierres':len(C),'cierres_previos_conservados':kept,'ultimo_dia_cierres':ult.isoformat(),'pendientes':len(P),'pend_excluidos_por_cerrados':sum(1 for r in RP if r[IP['NRO_ATENCION']] in cerrados),'vencidos':sum(r[7] for r in P),'roles':dict_new['rol']},ensure_ascii=False))
