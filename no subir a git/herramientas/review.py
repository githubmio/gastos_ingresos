import json, collections, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
h=json.load(open('historico.json')); M=h['movs']; T={t['id']:t for t in h['config']['tipos']}
yr=lambda m: m.get('ai') or int(m['f'][:4])
WARN={'fecha_dia_mes_invertida':'Fecha con día/mes invertidos, corregida','importe_texto':'Importe guardado como texto, convertido',
 'importe_reconstruido_ambiguo':'Importe convertido en fecha; reconstruido como ,X0 (podría ser ,0X)','importe_reconstruido':'Importe convertido en fecha; reconstruido sin ambigüedad',
 'mapeo_media':'Categoría mapeada con confianza media','mapeo_baja':'Categoría mapeada con confianza baja','fuel_extraido_descripcion':'Km/litros extraídos de la descripción',
 'extra_recalculado':'Extra tenía una fórmula rota; recalculado desde Con.Gas./Con.Ing.','importe_cero':'Importe 0 € (pagado por otra persona, informativo)',
 'posible_duplicado':'Posible duplicado (no borrado)','km_desde_odometro':'Km calculados por diferencia de cuentakilómetros','fecha_otro_año':'Fecha de otro año; se imputa al año de la hoja'}
wb=Workbook(); F='Arial'
hdr=Font(name=F,bold=True,color='FFFFFF'); fill=PatternFill('solid',fgColor='1F4E5F'); base=Font(name=F,size=10)
def sheet(ws,cols,rows,widths):
    ws.append(cols)
    for c in ws[1]: c.font=hdr; c.fill=fill; c.alignment=Alignment(vertical='center')
    for r in rows: ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.font=base
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
# 1 Cuadre anual con fórmulas
ws=wb.active; ws.title='Cuadre anual'
tot=collections.defaultdict(lambda:[0,0,0,0])
for m in M:
    k=0 if m['c']=='I' else 1; tot[yr(m)][k]+=m['a']/100
    if m['x']: tot[yr(m)][k+2]+=m['a']/100
S=h['config']['saldos']; years=list(range(2016,2027))
rows=[]
for i,y in enumerate(years):
    r=i+2
    ini=S.get(str(y),{}).get('ini'); 
    rows.append([y, ini/100 if ini else None, round(tot[y][0],2), round(tot[y][1],2), f'=C{r}-D{r}', f'=IF(B{r}="","",B{r}+E{r})',
                 f'=IF(OR(B{r+1}="",F{r}=""),"",B{r+1}-F{r})' if y<2026 else '', round(tot[y][2],2), round(tot[y][3],2),
                 h['config']['avisosAño'].get(str(y),'')])
sheet(ws,['Año','Dinero inicio (tuyo)','Ingresos','Gastos','Neto','Fin calculado','Desviación vs inicio año siguiente','Ingresos extraord.','Gastos extraord.','Aviso'],rows,[8,18,13,13,13,15,20,16,16,34])
for row in ws.iter_rows(min_row=2,max_col=9):
    for c in row[1:]: c.number_format='#,##0.00 €;-#,##0.00 €;-'
for c in ws['B'][1:]: c.font=Font(name=F,size=10,color='0000FF')
ws.append([]); ws.append(['Azul: dato aportado por ti. Negro: fórmula. La desviación es lo que el registro no explica (movimientos no anotados, traspasos, intereses…).'])
ws.cell(ws.max_row,1).font=Font(name=F,italic=True,size=9)
# 2 Mapeo
agg=collections.defaultdict(lambda:[0,0.0,set(),''])
for m in M:
    s=m['src']; k=(m['c'],s.get('i') or '(vacío)',s.get('tp') or '(vacío)',m['t'])
    a=agg[k]; a[0]+=1; a[1]+=m['a']/100; a[2].add(yr(m)); a[3]=s.get('cf','Alta')
rows=[]
for (c,i,tp,t),(n,s,ys,cf) in sorted(agg.items(),key=lambda x:(x[0][0],x[0][1],x[0][2])):
    tt=T[t]; ci,cn=t.split(':')[1],tt['n']
    same=(i==ci and tp==cn)
    rows.append(['Gasto' if c=='G' else 'Ingreso',i,tp,ci,cn,'Sí' if not tt['act'] else '',cf,'' if same else 'cambia',n,round(s,2),f'{min(ys)}–{max(ys)}' if len(ys)>1 else str(min(ys))])
sheet(wb.create_sheet('Mapeo'),['Clase','Imputación original','Tipo original','Imputación 2026','Tipo 2026','Categoría inactiva','Confianza','¿Cambia?','Nº mov.','Importe','Años'],rows,[9,24,30,20,24,10,11,10,9,13,11])
for c in wb['Mapeo']['J'][1:]: c.number_format='#,##0.00 €'
# 3 Filas a revisar
def tr(m):
    s=m['src']; t=T[m['t']]
    return [m['id'],yr(m),m['f'],'Gasto' if m['c']=='G' else 'Ingreso',s.get('i'),s.get('tp'),m['t'].split(':')[1],t['n'],m['a']/100,s.get('a') or '',m['d'] or '',
            'X' if m['x'] else '', '; '.join(WARN.get(w,w) for w in m.get('w',[])), s['h'], s['fl']]
cols=['ID','Año','Fecha','Clase','Imput. original','Tipo original','Imputación','Tipo','Importe','Importe original','Descripción','Extra','Avisos','Origen','Fila']
wd=[18,6,11,8,16,18,16,20,10,14,40,6,60,24,6]
crit=lambda m: any(w in m.get('w',[]) for w in ('mapeo_media','mapeo_baja','posible_duplicado','importe_cero','fecha_otro_año'))
sheet(wb.create_sheet('Revisar categoría'),cols,[tr(m) for m in M if crit(m)],wd)
sheet(wb.create_sheet('Importes reconstruidos'),cols,[tr(m) for m in M if 'importe_reconstruido_ambiguo' in m.get('w',[])],wd)
for n in ('Revisar categoría','Importes reconstruidos'):
    for c in wb[n]['I'][1:]: c.number_format='#,##0.00 €'
# 4 Leyenda
ws=wb.create_sheet('Avisos'); 
cnt=collections.Counter(w for m in M for w in m.get('w',[]))
sheet(ws,['Aviso','Significado','Nº filas'],[[k,WARN.get(k,k),v] for k,v in cnt.most_common()],[30,70,10])
wb.move_sheet('Avisos',offset=-3)
wb.save('/mnt/user-data/outputs/revision_historico_2016_2026.xlsx'); print('ok')
