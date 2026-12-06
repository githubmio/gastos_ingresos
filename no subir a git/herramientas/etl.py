import glob, re, json, uuid, datetime as dt, hashlib, unicodedata
from openpyxl import load_workbook
SRC='/home/claude/data'
def norm(s):
    if s is None: return ''
    s=unicodedata.normalize('NFKD',str(s)).encode('ascii','ignore').decode().lower()
    return re.sub(r'[^a-z0-9]+','',s)
def clean(s):
    if s is None: return None
    s=str(s).strip()
    return s or None

# ---------- 1. Configuración canónica desde Gastos 26 ----------
wb=load_workbook(f'{SRC}/Gastos 26.xlsx',read_only=True,data_only=True)
def table(ws, header_first):
    rows=list(ws.iter_rows(values_only=True)); out=[]; on=False
    for r in rows:
        if r and r[0]=='Tipo' and r[1]=='Subtipo': on=True; hdr=r; continue
        if on:
            if not r or r[0] in (None,'HITOS'): 
                if r and r[0]=='HITOS': break
                continue
            out.append(dict(zip(hdr,r)))
    return out
cg=table(wb['Con.Gas.'],True); ci=table(wb['Con.Ing.'],True)
X=lambda v: bool(v) and str(v).strip().upper()=='X'
imps={}; tipos=[]
def add_imp(clase,nombre,activa=True,veh=False):
    k=(clase,nombre)
    if k not in imps: imps[k]=dict(id=f'{clase}:{nombre}',c=clase,n=nombre,act=activa,veh=veh)
    return imps[k]['id']
def add_tipo(clase,imp,nombre,activo=True,**kw):
    iid=add_imp(clase,imp,activo or (clase,imp) in imps and imps[(clase,imp)]['act'],imp in('Coche','Autocaravana'))
    tid=f'{clase}:{imp}:{nombre}'
    tipos.append(dict(id=tid,c=clase,i=iid,n=nombre,act=activo,**kw)); return tid
for r in cg:
    add_tipo('G',r['Tipo'].strip(),r['Subtipo'].strip(),regla=clean(r['Regla']),x=X(r['Extraordinario']),dom=X(r['Domiciliado']))
COMP={'Blablacar':'G:Coche','Viajar_ingreso':'G:Viajar'}
for r in ci:
    t=r['Tipo'].strip()
    add_tipo('I',t,r['Subtipo'].strip(),x=X(r['Extraordinario']),dom=X(r['Domiciliado']),
             trab=X(r['Trabajo']),rec=X(r['Recurrentes NO del trabajo']),emp=X(r['Emprendedor']),comp=COMP.get(t))
# Legacy (inactivas) aprobadas
add_tipo('G','Casa_Blanca','Hipoteca',False,regla='Básico',x=False,dom=True)
add_tipo('G','Casa_Blanca','Préstamo_familia',False,regla='Básico',x=False,dom=False)
imps[('G','Vivienda_alquiler')]=dict(id='G:Vivienda_alquiler',c='G',n='Vivienda_alquiler',act=False,veh=False)
add_tipo('G','Vivienda_alquiler','Mensualidad',False,regla='Básico',x=False,dom=True)
add_tipo('G','Vivienda_alquiler','Suministros',False,regla='Básico',x=False,dom=True)
imps[('I','Alquiler_Casa_Blanca')]=dict(id='I:Alquiler_Casa_Blanca',c='I',n='Alquiler_Casa_Blanca',act=False,veh=False)
add_tipo('I','Alquiler_Casa_Blanca','Mensualidad',False,x=False,dom=True,trab=False,rec=True,emp=False,comp=None)
add_tipo('I','Alquiler_Casa_Blanca','Repercusión_suministros',False,x=False,dom=False,trab=False,rec=True,emp=False,comp='G:Casa_Blanca')
# Teléfono existe en la lista pero sin tipos -> no se crea (se usa Casa_Blanca·Wifi_TLFs)
T={t['id']:t for t in tipos}
def tid(c,i,n): 
    k=f'{c}:{i}:{n}'; assert k in T,k; return k

# ---------- 2. Mapeo semántico ----------
def kw(desc,*words): d=(desc or '').lower(); return any(w in d for w in words)
def map_g(imp,tipo,desc):
    I,Tp=norm(imp),norm(tipo)
    A='Alta';M='Media';B='Baja'
    if I=='alimentacion': return tid('G','Alimentación','Alimentación'),A
    if I=='autocaravana':
        Tp=Tp.replace('vieja','')
        m={'bombonaac':'Bombona_AC','combustibleac':'Combustible_AC','combustible':'Combustible_AC','mantenimientoac':'Mantenimiento_AC',
           'extraordinariosac':'Extraordinarios_AC','garajeac':'Garaje_AC','itvac':'ITV_AC','impuestosseguroac':'Impuestos_Seguro_AC',
           'impuestoac':'Impuestos_Seguro_AC','seguroac':'Impuestos_Seguro_AC','compraac':'Extraordinarios_AC'}
        if Tp in m: return tid('G','Autocaravana',m[Tp]),A
        if Tp=='otrosac': return tid('G','Autocaravana','Mantenimiento_AC'),M
    if I in('alquiler','alquilerpiso'):
        if Tp in('','mensualidad'): return tid('G','Vivienda_alquiler','Mensualidad'),A
        return tid('G','Vivienda_alquiler','Suministros'),A
    if I in('casa','casablanca'):
        m={'luz':'Recibo luz','reciboluz':'Recibo luz','reciboagua':'Recibo agua','agua':'Recibo agua','seguros':'Seguros e impuestos','impuestos':'Seguros e impuestos',
           'segurosimpuestos':'Seguros e impuestos','segurose impuestos':'Seguros e impuestos','wifitlfs':'Wifi_TLFs','variosextraordinario':'Varios extraordinario',
           'varioshabituales':'Varios habituales','hipoteca':'Hipoteca','hipotecabanco':'Hipoteca','casahipotecabanco':'Hipoteca','credito':'Préstamo_familia',
           'prestamo':'Préstamo_familia','prestamopapis':'Préstamo_familia','casahipotecapapis':'Préstamo_familia'}
        Tp2=Tp.replace('eimpuestos','impuestos')
        if Tp2 in m: return tid('G','Casa_Blanca',m[Tp2]),A
        if Tp=='impuestossegurosac' or Tp=='impuestosseguroac': return tid('G','Autocaravana','Impuestos_Seguro_AC'),A
        if Tp in('gastosinquilinos','casablancagastosinquilinos','casablancaotrosgastos','varios',''): return tid('G','Casa_Blanca','Varios habituales'),M
    if I=='coche':
        if 'combustible' in Tp: return tid('G','Coche','Combustible'),A
        if Tp in('mantenimiento','mantenimientovehiculo','reparaciones','cochemantenimiento','otros','mantenimientoreparar'): return tid('G','Coche','Mantenimiento/Reparar'),A
        if Tp in('seguros','impuestos','segurosimpuestos','segurosimpuestos'.replace('e','')) or 'seguros' in Tp: return tid('G','Coche','Seguros e impuestos'),A
        if Tp in('compra','compravw','cochecompra','cochecamperizar','extracoche'): return tid('G','Coche','ExtraCoche'),A
        if Tp=='cocheparking': return tid('G','Viajar','Parking'),M
        if Tp=='cochepeaje': return tid('G','Viajar','Peaje'),M
        if Tp=='': return tid('G','Coche','Mantenimiento/Reparar'),B
    if I in('compras','comprasvarias','comprasropa','comprasdani'):
        if Tp=='dani' or I=='comprasdani': return tid('G','Pensión_Dani','Gastos_Dani'),M
        if Tp in('extracompras','tecnologia'): return tid('G','Compras','ExtraCompras'),(A if Tp=='extracompras' else M)
        if Tp=='habitual': return tid('G','Compras','Habitual'),A
        return tid('G','Compras','Habitual'),M
    if I in('donacion','regalos','ong') or Tp in('regalos','limosna','ong'): return tid('G','Donación','Regalos'),A
    if I in('emprender','formacion') or Tp=='formacion': return tid('G','Emprender','Formación'),A
    if I=='ocio':
        m={'cenas':'Comilonas','comilonas':'Comilonas','otrasocio':'Otras_ocio','tomaralgo':'Tomar_algo','varios':'Otras_ocio'}
        if Tp in m: return tid('G','Ocio',m[Tp]),A
        if kw(desc,'comer','cena','cenar','comida','churrasc','pulpo','restaurante','menú','menu'): return tid('G','Ocio','Comilonas'),M
        if kw(desc,'tomar','café','cafe','caña','cana','cerve','vino','desayun','merienda','copa','bar'): return tid('G','Ocio','Tomar_algo'),M
        return tid('G','Ocio','Otras_ocio'),M
    if I in('pensiondani',): 
        return tid('G','Pensión_Dani','Gastos_Dani' if Tp=='gastosdani' else 'Pensión_Dani'),A
    if I=='salud' or I=='medicinas':
        m={'consultas':'Consultas','dentista':'Consultas','deporte':'Deporte','gimnasio':'Deporte','mascarillas':'Mascarillas','medicinas':'Medicinas','':'Medicinas'}
        if Tp in m: return tid('G','Salud',m[Tp]),A
    if I in('telefono',): return tid('G','Casa_Blanca','Wifi_TLFs'),M
    if I=='trabajo':
        if Tp=='tren': return tid('G','Viajar','Alquiler transporte'),B
        return tid('G','Ocio','Tomar_algo'),M   # 'cafés máquina'
    if I=='activo': return tid('G','Emprender','Formación'),B  # dominio web
    if I=='varios':
        if Tp in('varios','variosextraordinario',''): return tid('G','Varios','Varios extraordinario'),M
    if I=='viajar':
        m={'alimentacion':'Alimentación','comida':'Alimentación','alojamiento':'Alojamiento','alquilertransporte':'Alquiler transporte',
           'combustible':'Combustible','cochecombustible':'Combustible','entradasatracciones':'Entradas atracciones','ocio':'Entradas atracciones',
           'parking':'Parking','peaje':'Peaje','cochepeaje':'Peaje','varios':'Varios','viajar':'Varios','':'Varios','vuelos':'Vuelos'}
        if Tp in m: return tid('G','Viajar',m[Tp]),(A if Tp not in('ocio','') else M)
    return None,None
def map_i(imp,tipo,desc):
    I,Tp=norm(imp),norm(tipo); A='Alta';M='Media'
    if I.startswith('alquilercasablanca'):
        if Tp in('','mensualidad'): return tid('I','Alquiler_Casa_Blanca','Mensualidad'),A
        return tid('I','Alquiler_Casa_Blanca','Repercusión_suministros'),A
    if I in('ayudarosa','ayudarosita'): return tid('I','Otros','Otros_ingresos'),A
    if I=='blablacar':
        if Tp=='blablacarac' or kw(desc,' ac','autocaravana'): return tid('I','Blablacar','Blablacar_AC'),(A if Tp else M)
        return tid('I','Blablacar','Blablacar_coche'),(A if Tp else M)
    if I=='nomina':
        m={'nomina':'Nómina','':'Nómina','nominaextra':'Nómina_Extra','recuperarnomina':'Recuperar_Nómina'}
        if Tp in m: return tid('I','Nómina',m[Tp]),A
    if I=='nominaextra': return tid('I','Nómina','Nómina_Extra'),A
    if I=='recuperarnomina': return tid('I','Nómina','Recuperar_Nómina'),A
    if I in('otros','varios'): return tid('I','Otros','Otros_ingresos'),A
    if I=='ventas':
        if Tp in('ventas',''): return tid('I','Ventas','Ventas'),A
        return tid('I','Otros','Otros_ingresos'),M
    if I=='emprendedor': return (tid('I','Emprendedor','Servicios'),'Media') if Tp!='servicios' else (tid('I','Emprendedor','Servicios'),A)
    if I=='viajaringreso':
        m={'blablacarviajar':'Blablacar_coche_viajar','blablacarcocheviajar':'Blablacar_coche_viajar','blablacaracviajar':'Blablacar_AC_viajar','otrosviajar':'Otros_viajar'}
        if Tp in m: return tid('I','Viajar_ingreso',m[Tp]),A
    return None,None

# ---------- 3. Lectura y reparación ----------
def pstr(s):
    m=re.match(r'^\s*(\d{1,2})/(\d{1,2})/(\d{4})',str(s))
    if not m: return None
    a,b,y=map(int,m.groups())
    for mm,dd in((a,b),(b,a)):
        try: return dt.date(y,mm,dd)
        except: pass
def swapd(d):
    try: return dt.date(d.year,d.day,d.month)
    except: return d
def find(h,names):
    for i,c in enumerate(h):
        if isinstance(c,str) and c.strip().lower() in names: return i
raw=[]
for f in sorted(glob.glob(f'{SRC}/Gastos *.xlsx')):
    yr=2000+int(re.search(r'Gastos (\d\d)',f).group(1)); fn=f.split('/')[-1]
    wb=load_workbook(f,read_only=True,data_only=True)
    for ws in wb.worksheets:
        t=ws.title.lower()
        if t in('resumen','con.gas.','con.ing.'): continue
        kind='I' if t.startswith('i') else 'G'
        rows=list(ws.iter_rows(values_only=True)); recs=[]
        if yr==2016:
            for n,r in enumerate(rows,1):
                if r and isinstance(r[0],(int,float)) and r[3] is not None:
                    recs.append(dict(row=n,imp=r[1],tipo=r[2],fecha=r[3],imp_raw=r[0],desc=r[4] if len(r)>4 else None))
        else:
            h=rows[0]
            cI=find(h,{'imputación'}); cT=find(h,{'tipo'})
            if cI is None: cI=find(h,{'tipo'}); cT=find(h,{'subtipo'})
            cF=find(h,{'fecha','fec. ope.'}); cA=find(h,{'importe'}); cD=find(h,{'descripción'})
            if cD is None: cD=cA+1
            cX=find(h,{'extra.','extraordinario'}); cC=find(h,{'contrapartida','contrapartida de ingresos'})
            cDom=find(h,{'domiciliado'}); cDet=find(h,{'detalles'}); cMi=find(h,{'mes imputación','mes'})
            cL=find(h,{'litros'}); cK=find(h,{'km'})
            g=lambda r,c: r[c] if c is not None and c<len(r) else None
            for n,r in enumerate(rows[1:],2):
                if not r or len(r)<=cA: continue
                if r[cA] is None or r[cF] is None: continue
                recs.append(dict(row=n,imp=g(r,cI),tipo=g(r,cT),fecha=r[cF],imp_raw=r[cA],desc=g(r,cD),xraw=g(r,cX),
                    contra=g(r,cC),dom=g(r,cDom),det=g(r,cDet),mi=g(r,cMi),lit=g(r,cL),km=g(r,cK)))
        # decisión de inversión día/mes por hoja (menos saltos atrás)
        def seq(swap):
            out=[]
            for x in recs:
                v=x['fecha']
                if isinstance(v,str): out.append(pstr(v))
                elif isinstance(v,dt.datetime):
                    d=v.date(); out.append(swapd(d) if swap and d.day<=12 else d)
                else: out.append(None)
            return out
        def inv(s):
            o=[d.toordinal() for d in s if d]; return sum(o[i]<o[i-1] for i in range(1,len(o)))
        sa,sb=seq(False),seq(True); swap=inv(sb)<inv(sa)
        dates=sb if swap else sa
        for x,d in zip(recs,dates):
            x.update(year=yr,kind=kind,file=fn,sheet=ws.title,date=d,swapped=swap and isinstance(x['fecha'],dt.datetime) and x['fecha'].day<=12 and x['fecha'].day!=x['fecha'].month)
            raw.append(x)
        print(fn,ws.title,len(recs),'swap' if swap else 'asis',inv(sa),inv(sb))

# ---------- 4. Construcción de movimientos ----------
def amount(v):
    if isinstance(v,(int,float)): return round(v,2),None
    if isinstance(v,str):
        try: return round(float(v.replace(',','.')),2),'importe_texto'
        except: return None,None
    if isinstance(v,dt.datetime):
        d=v.day; cents=d*10 if d<10 else d
        return round(v.month+cents/100,2),('importe_reconstruido_ambiguo' if d<10 else 'importe_reconstruido')
    return None,None
KM_SKIP=re.compile(r'(cada|a los|por cada|x|/)\s*100\s*(km|kms|kilómetros)?',re.I)
def parse_fuel(desc):
    if not desc: return None,None,None
    s=str(desc)
    s2=KM_SKIP.sub(' ',s)
    s2=re.sub(r'(\d+[.,]?\d*)\s*(l|litros|lts?)\s*(cada|a los|x|/)\s*100',' ',s2,flags=re.I)
    s2=re.sub(r'(\d+[.,]?\d*)\s*(€|euros?)\s*(cada|a los|x|/)',' ',s2,flags=re.I)
    km=odo=lit=None
    m=re.search(r'(\d{1,3}(?:\.\d{3})+|\d+)\s*(?:km|kms|kilómetros)\b',s2,re.I)
    if m:
        v=int(m.group(1).replace('.',''))
        if v>5000: odo=v
        elif v>=20: km=v
    m=re.search(r'(\d+(?:[.,]\d+)?)\s*(?:litros|lts?|l)\b',s2,re.I)
    if m:
        v=float(m.group(1).replace(',','.'))
        if 1<=v<=150: lit=v
    return km,lit,odo
movs=[]; review=[]
unmapped={}
for x in raw:
    a,af=amount(x['imp_raw'])
    if a is None or x['date'] is None: continue
    imp=clean(x['imp']); tipo=clean(x['tipo']); desc=clean(x['desc'])
    if imp is None and tipo is None:
        review.append(dict(x,motivo='sin_categoria')); 
    mp=map_g if x['kind']=='G' else map_i
    t,conf=mp(imp,tipo,desc)
    if t is None and imp is None and x['kind']=='G':
        if kw(desc,'alimento','gadis','mercadona','super'): t,conf=tid('G','Alimentación','Alimentación'),'Baja'
        elif kw(desc,'cenar','comer','cena'): t,conf=tid('G','Ocio','Comilonas'),'Baja'
    if t is None:
        unmapped[(x['kind'],imp,tipo)]=unmapped.get((x['kind'],imp,tipo),0)+1
        t,conf=(tid('G','Varios','Varios extraordinario') if x['kind']=='G' else tid('I','Otros','Otros_ingresos')),'Baja'
    tp=T[t]
    w=[]
    if af: w.append(af)
    if x.get('swapped'): w.append('fecha_dia_mes_invertida')
    if a==0: w.append('importe_cero')
    if x['date'].year!=x['year']: w.append('fecha_otro_año')
    if conf!='Alta': w.append('mapeo_'+conf.lower())
    xr=x.get('xraw'); xr_s=str(xr).strip() if xr is not None else ''
    orig_x=xr_s.upper() in ('X','EXTRAORDINARIO','SI','SÍ')
    extra=tp['x']; manual=False
    if orig_x and not tp['x']: extra=True; manual=True
    valid_col = xr is not None or (x.get('xraw') is None and 'xraw' in x and x['year']>2016)
    if tp['n']=='Varios extraordinario' and norm(tipo) in ('varios','') and 'xraw' in x and not xr_s.startswith('#') and not orig_x:
        extra=False; manual=True
    if xr_s.startswith('#'): w.append('extra_recalculado')
    lit=x.get('lit'); km=x.get('km'); odo=None
    fuel='ombustible' in tp['n']
    if fuel:
        if not isinstance(lit,(int,float)): lit=None
        if not isinstance(km,(int,float)): km=None
        if lit is None and km is None:
            k2,l2,o2=parse_fuel(desc)
            if k2 or l2 or o2: w.append('fuel_extraido_descripcion')
            km,lit,odo=k2,l2,o2
    mi=x.get('mi'); mi=int(mi) if isinstance(mi,(int,float)) and 1<=mi<=12 and int(mi)!=x['date'].month else None
    if x['date'].year!=x['year']: m_ai=x['year']
    else: m_ai=None
    key=f"{x['file']}|{x['sheet']}|{x['row']}"
    m=dict(id=hashlib.sha1(key.encode()).hexdigest()[:16],c=x['kind'],f=x['date'].isoformat(),t=t,a=int(round(a*100)),
           d=desc,x=1 if extra else 0)
    if manual: m['xm']=1
    if m_ai: m['ai']=m_ai
    if tp['c']=='G' and tp.get('regla'): m['r']=tp['regla']
    for k,v in (('ct',clean(x.get('contra'))),('dt',clean(x.get('det'))),('mi',mi)):
        if v and not (isinstance(v,str) and v.startswith('#')): m[k]=v
    if X(x.get('dom')) : m['dom']=1
    if lit: m['l']=round(float(lit),2)
    if km: m['k']=int(km)
    if odo: m['o']=odo
    m['src']=dict(h=f"{x['file']}·{x['sheet']}",fl=x['row'],i=imp,tp=tipo,a=str(x['imp_raw']) if af else None,fo=str(x['fecha']) if isinstance(x['fecha'],str) or x.get('swapped') else None,cf=conf)
    m['src']={k:v for k,v in m['src'].items() if v is not None}
    if w: m['w']=w
    movs.append(m)
print('unmapped',unmapped)
# duplicados
from collections import Counter
cnt=Counter((m['c'],m['f'],m['t'],m['a'],m['d']) for m in movs)
for m in movs:
    if cnt[(m['c'],m['f'],m['t'],m['a'],m['d'])]>1: m.setdefault('w',[]).append('posible_duplicado')
movs.sort(key=lambda m:(m['f'],m['c']))
json.dump(dict(movs=movs,tipos=tipos,imps=list(imps.values())),open('stage.json','w'),ensure_ascii=False)
print(len(movs))

# ---------- 5. Vehículos ----------
def first(pred):
    c=[m['f'] for m in movs if pred(m)]; return min(c) if c else None
vw=first(lambda m:(m['src'].get('tp') or '')=='Compra VW') or '2019-06-01'
toy=first(lambda m:m['f']>='2024-01-01' and any(k in (m['d'] or '').lower() for k in('toyota','corolla','yaris'))) or '2024-06-01'
acnew=first(lambda m:m['t'].startswith('G:Autocaravana') and m['f']>='2022-01-01' and not (m['src'].get('tp') or '').startswith('Vieja')) or '2022-06-01'
print('VW desde',vw,'Toyota desde',toy,'AC actual desde',acnew)
vehs=[dict(id='coche_ant',n='Coche (hasta 2019)',i='G:Coche',desde='2016-01-01',hasta=vw,act=False),
      dict(id='vw',n='Volkswagen',i='G:Coche',desde=vw,hasta=toy,act=False),
      dict(id='toyota',n='Toyota',i='G:Coche',desde=toy,hasta=None,act=True,odo=49200),
      dict(id='ac_vieja',n='Autocaravana anterior',i='G:Autocaravana',desde='2018-01-01',hasta=acnew,act=False),
      dict(id='ac',n='Autocaravana',i='G:Autocaravana',desde=acnew,hasta=None,act=True,odo=188260)]
for m in movs:
    if m['t'].startswith('G:Coche:'):
        m['v']='coche_ant' if m['f']<vw else ('vw' if m['f']<toy else 'toyota')
    elif m['t'].startswith('G:Autocaravana:'):
        m['v']='ac_vieja' if (m['src'].get('tp') or '').startswith('Vieja') or m['f']<acnew else 'ac'
# km de trayecto desde odómetro
from collections import defaultdict
last={}
for m in sorted(movs,key=lambda m:m['f']):
    if 'o' in m and 'v' in m:
        p=last.get(m['v'])
        if p and 'k' not in m and 0<m['o']-p<2500: m['k']=m['o']-p; m.setdefault('w',[]).append('km_desde_odometro')
        last[m['v']]=m['o']

# ---------- 6. Ensamblado final ----------
colors={'Alimentación':'#E8A33D','Autocaravana':'#3D7DD8','Casa_Blanca':'#8C6BD1','Coche':'#2BA9B4','Compras':'#D0638F','Donación':'#E06C5A',
 'Emprender':'#6E9F3A','Ocio':'#F08A4B','Pensión_Dani':'#5B8DEF','Salud':'#3FB28C','Varios':'#9A8F85','Viajar':'#C9A227','Vivienda_alquiler':'#7D7A8C',
 'Blablacar':'#2E9E6B','Emprendedor':'#5BAE52','Nómina':'#1F8F5F','Otros':'#7CC08A','Ventas':'#4FB6A0','Viajar_ingreso':'#A6C84B','Alquiler_Casa_Blanca':'#6FA58D'}
for i in imps.values(): i['col']=colors.get(i['n'],'#888')
order=['Alimentación','Ocio','Coche','Autocaravana','Casa_Blanca','Pensión_Dani','Viajar','Compras','Salud','Donación','Emprender','Varios','Nómina','Blablacar','Otros','Ventas','Emprendedor','Viajar_ingreso']
for i in imps.values(): i['o']=order.index(i['n']) if i['n'] in order else 99
saldos={2018:9235,2019:12390,2020:18785.28,2021:16541,2022:23425.51,2023:10968,2024:21002,2025:14257,2026:17127.96}
presu={'Alimentación':1600,'Autocaravana':1755,'Casa_Blanca':1830,'Coche':1300,'Compras':1000,'Donación':1300,'Emprender':100,'Ocio':1850,'Pensión_Dani':2900,'Salud':570,'Varios':1000,'Viajar':3000}
out=dict(formato='finanzas-v1',generado=dt.datetime.now().isoformat(timespec='seconds'),
  config=dict(imps=sorted(imps.values(),key=lambda i:(i['c'],i['o'])),tipos=tipos,vehs=vehs,
    reglas=[dict(n='Básico',ideal=45),dict(n='Donación/Regalos',ideal=3),dict(n='Formación/Inversión',ideal=5),dict(n='Ocio/Viajar',ideal=12),dict(n='Ahorro',ideal=35)],
    saldos={str(k):dict(ini=int(round(v*100)),fuente='usuario') for k,v in saldos.items()},
    presupuesto={'2026':{f'G:{k}':v*100 for k,v in presu.items()}},
    avisosAño={'2016':'Sin ingresos registrados','2025':'Sin movimientos de agosto a diciembre'}),
  movs=movs)
for m in out['movs']: m['u']=0
json.dump(out,open('historico.json','w'),ensure_ascii=False,separators=(',',':'))
import os; print('historico.json',os.path.getsize('historico.json')//1024,'KB', len(movs))
