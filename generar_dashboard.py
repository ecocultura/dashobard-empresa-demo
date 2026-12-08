import pandas as pd, json, sys
f=sys.argv[1] if len(sys.argv)>1 else 'Andina_Industrial_Datos_Corporativos.xlsx'
X=lambda s:pd.read_excel(f,s)
areas=X('Áreas_Gerencia'); areas=areas[areas['ID_Área'].notna()]
emp=X('Empleados'); emp=emp[emp.ID_Empleado.notna()&emp.Nombre.notna()]; ev=X('Evaluaciones_Desempeño'); ev=ev[ev.Nombre.notna()]; ret=X('Retiros_Rotación'); ret=ret[ret['Área'].notna()]; cap=X('Capacitaciones'); cap=cap[cap['Área'].notna()]
fin=X('Finanzas_PyG_Mensual'); fin=fin[pd.to_datetime(fin['Mes'],errors='coerce').notna()].copy(); fin['Mes']=pd.to_datetime(fin['Mes'])
pvr=X('Presupuesto_vs_Real'); pvr=pvr[pvr['Área'].notna()]; prod=X('Productos'); cli=X('Clientes'); ven=X('Ventas_2026'); ven=ven[ven.Venta_Neta.notna()]; inv=X('Inventario'); inv=inv[inv.Alerta.notna()]; cxc=X('Cartera_CxC'); cxc=cxc[cxc.Estado.notna()]; pry=X('Proyectos_Estratégicos'); pry=pry[pry.Semáforo.notna()]
v=ven.merge(prod[['ID_Producto','Producto','Categoría']],on='ID_Producto',how='left').merge(cli[['ID_Cliente','Razón_Social','Sector','Ciudad']],on='ID_Cliente',how='left')
v['mes']=pd.to_datetime(v.Fecha).dt.strftime('%Y-%m')
g=lambda s:{str(k):float(x) for k,x in s.items()}
D={}
D['corte']='1 de diciembre de 2026'
D['kpi']=dict(emp=len(emp),nomina=float(emp.Salario_Base.sum()),costo_mes=float(emp.Costo_Mensual_Empresa.sum()),antig=float(emp.Antigüedad_Años.mean()),edad=float(emp.Edad.mean()),
 ing24=float(fin.Ingresos_Operacionales.sum()),ebitda24=float(fin.EBITDA.sum()),un24=float(fin.Utilidad_Neta.sum()),
 ventas26=float(v.Venta_Neta.sum()),ub26=float(v.Utilidad_Bruta.sum()),facturas=len(v),clientes=len(cli),productos=len(prod),
 cartera_v=float(cxc[cxc.Estado=='Vencida'].Valor.sum()),cartera_p=float(cxc[cxc.Estado=='Pendiente'].Valor.sum()),cartera_pag=float(cxc[cxc.Estado=='Pagada'].Valor.sum()),
 inv=float(inv.Valor_Inventario.sum()),pry=float(pry.Presupuesto.sum()),pry_gasto=float(pry.Gasto_Acumulado.sum()),retiros=len(ret),
 cap_horas=float(cap.Horas.sum()),cap_costo=float(cap.Costo_COP.sum()),cap_sat=float(cap['Satisfacción (1-5)'].mean()),
 perf=float(ev.Calificación_Final.mean()),ppto_total=float(areas.Presupuesto_Anual_2026.sum()),costo_anual=float(areas.Costo_Personal_Anual.sum()))
D['fin']=[dict(m=pd.Timestamp(r['Mes']).strftime('%Y-%m'),ing=r['Ingresos_Operacionales'],cv=r['Costo_de_Ventas'],ub=r['Utilidad_Bruta'],ga=r['Gastos_Administrativos'],gv=r['Gastos_de_Ventas_y_Mercadeo'],eb=r['EBITDA'],da=r['Depreciación_Amortización'],gf=r['Gastos_Financieros'],uai=r['Utilidad_Antes_Impuestos'],imp=r['Impuesto_Renta (35%)'],un=r['Utilidad_Neta'],mb=r['Margen_Bruto'],mn=r['Margen_Neto']) for r in fin.to_dict('records')]
D['pvr_am']=[dict(a=r['Área'],m=pd.Timestamp(r['Mes']).strftime('%Y-%m'),p=float(r['Presupuesto']),e=float(r['Ejecutado']),st=r['Estado'],dv=float(r['Desviación_%'])) for r in pvr.to_dict('records')]
D['ret']=[dict(a=r['ID_Área'],f=pd.Timestamp(r['Fecha_Retiro']).strftime('%Y-%m-%d'),c=r['Cargo'],m=r['Motivo'],rc=r['Recontratable']) for r in ret.to_dict('records')]
m=v.groupby('mes').agg(v=('Venta_Neta','sum'),u=('Utilidad_Bruta','sum'),n=('Factura','count')).reset_index()
D['ventas_mes']=m.to_dict('records')
for k,col in [('canal','Canal'),('categoria','Categoría'),('sector','Sector'),('ciudad','Ciudad')]:
    t=v.groupby(col).agg(v=('Venta_Neta','sum'),u=('Utilidad_Bruta','sum')).reset_index().sort_values('v',ascending=False); t.columns=['k','v','u']; D['v_'+k]=t.to_dict('records')
t=v.groupby('Producto').agg(v=('Venta_Neta','sum'),u=('Utilidad_Bruta','sum'),q=('Cantidad','sum')).reset_index().sort_values('v',ascending=False); t.columns=['k','v','u','q']; D['v_prod']=t.to_dict('records')
t=v.groupby('Razón_Social').Venta_Neta.sum().sort_values(ascending=False).head(8); D['top_cli']=[dict(k=a,v=b) for a,b in t.items()]
D['cli_cat']=cli.Categoría.value_counts().to_dict(); D['cli_sector']=cli.Sector.value_counts().to_dict()
D['areas']=[dict(id=r.ID_Área,a=r.Área,g=r.Gerente,h=r.Headcount,nom=r.Nómina_Base_Mensual,costo=r.Costo_Personal_Anual,ppto=r.Presupuesto_Anual_2026,sal=r.Salario_Promedio) for r in areas.itertuples()]
cnt=lambda s:{str(k):int(x) for k,x in s.value_counts().items()}
D['sede']=cnt(emp.Sede); D['contrato']=cnt(emp.Tipo_Contrato); D['genero']=cnt(emp.Género); D['estado']=cnt(emp.Estado); D['educ']=cnt(emp.Nivel_Educativo)
D['perf_cat']=cnt(ev.Categoría); D['potencial']=cnt(ev.Potencial)
D['motivos']=cnt(ret.Motivo); D['ret_area']=cnt(ret.Área); D['recontratable']=cnt(ret.Recontratable)
D['cap_curso']=cap.groupby('Curso').agg(h=('Horas','sum'),c=('Costo_COP','sum'),n=('ID_Registro','count'),s=('Satisfacción (1-5)','mean')).reset_index().rename(columns={'Curso':'k'}).to_dict('records')
p=pvr.groupby('Área').agg(p=('Presupuesto','sum'),e=('Ejecutado','sum')).reset_index(); D['pvr']=p.rename(columns={'Área':'k'}).to_dict('records'); D['pvr_estado']=cnt(pvr.Estado)
D['pvr_mes']=pvr.groupby(pvr.Mes.dt.strftime('%Y-%m')).agg(p=('Presupuesto','sum'),e=('Ejecutado','sum')).reset_index().to_dict('records')
D['mora']={k:float(x) for k,x in cxc.groupby('Rango_Mora').Valor.sum().items()}
D['inv_cat']=inv.merge(prod[['ID_Producto','Categoría']],on='ID_Producto').groupby('Categoría').Valor_Inventario.sum().sort_values(ascending=False).to_dict()
D['inv_bodega']=inv.groupby('Bodega').Valor_Inventario.sum().to_dict()
al=inv[inv.Alerta!='OK'].copy(); D['inv_alert']=[dict(p=r.Producto,b=r.Bodega,s=int(r.Stock_Actual),mn=int(r.Stock_Mínimo),rot=int(r.Rotación_Mensual_Unid)) for r in al.itertuples()]
D['pry']=[dict(id=r.ID_Proyecto,ini=pd.Timestamp(r.Fecha_Inicio).strftime('%Y-%m-%d'),n=r.Proyecto,a=r.ID_Área,r=r.Responsable,p=r.Presupuesto,g=r.Gasto_Acumulado,av=r._9,s=r.Semáforo,fin=r.Fecha_Fin_Plan.strftime('%Y-%m-%d')) for r in pry.itertuples()]
D['catalogo']=[dict(k=r.Producto,c=r.Categoría,pl=r.Precio_Lista,mg=r._6) for r in prod.itertuples()]
D['sedes_ciudades']=cnt(cli.Ciudad)

iso=lambda x:None if pd.isna(x) else pd.Timestamp(x).strftime('%Y-%m-%d')
D['emp']=[dict(id=int(r['ID_Empleado']),n=r['Nombre'],g=r['Género'],nac=iso(r['Fecha_Nacimiento']),a=r['ID_Área'],ar=r['Área'],c=r['Cargo'],ing=iso(r['Fecha_Ingreso']),ct=r['Tipo_Contrato'],s=float(r['Salario_Base']),ed=r['Nivel_Educativo'],sd=r['Sede'],ci=r['Ciudad_Residencia'],eps=r['EPS'],fp=r['Fondo_Pensión'],es=r['Estado'],an=float(r['Antigüedad_Años']),ag=int(r['Edad']),cm=float(r['Costo_Mensual_Empresa'])) for r in emp.to_dict('records')]
D['eval']={int(r['ID_Empleado']):dict(o=float(r['Cumplimiento_Objetivos (1-5)']),c=float(r['Competencias (1-5)']),t=float(r['Trabajo_en_Equipo (1-5)']),f=float(r['Calificación_Final']),k=r['Categoría'],p=r['Potencial'],y=int(r['Año'])) for r in ev.to_dict('records')}
D['caps']={}
for r in cap.sort_values('Fecha').to_dict('records'):
    D['caps'].setdefault(int(r['ID_Empleado']),[]).append(dict(cu=r['Curso'],f=iso(r['Fecha']),h=float(r['Horas']),co=float(r['Costo_COP']),es=r['Estado'],sa=None if pd.isna(r['Satisfacción (1-5)']) else float(r['Satisfacción (1-5)'])))

TEMPLATE=r'''<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Andina Industrial S.A.S. — Dashboard corporativo</title>
<style>
:root{--bg:#f4f6f8;--card:#fff;--ink:#14202b;--mut:#5b6b7a;--line:#e3e8ee;--teal:#0f766e;--teal2:#5eead4;--amber:#d97706;--blue:#2563eb;--red:#dc2626;--green:#16a34a;--violet:#7c3aed;--grid:#e8edf2;--shadow:0 1px 2px rgba(16,24,40,.06),0 1px 3px rgba(16,24,40,.08)}
@media (prefers-color-scheme:dark){:root{--bg:#0e151c;--card:#16202a;--ink:#e8eef4;--mut:#93a4b5;--line:#25323f;--grid:#243240;--teal:#2dd4bf;--teal2:#134e4a;--amber:#fbbf24;--blue:#60a5fa;--red:#f87171;--green:#4ade80;--violet:#a78bfa;--shadow:none}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.5 "Segoe UI",system-ui,-apple-system,Arial,sans-serif}
header{background:linear-gradient(120deg,#0b3b3a,#0f766e 60%,#115e59);color:#fff;padding:28px 32px 22px}
header h1{margin:0;font-size:26px;letter-spacing:.2px}
header p{margin:6px 0 0;max-width:880px;opacity:.92}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px}
.chip{background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.25);padding:3px 11px;border-radius:99px;font-size:12px}
nav{position:sticky;top:0;z-index:20;background:var(--card);border-bottom:1px solid var(--line);display:flex;gap:4px;padding:6px 24px;overflow-x:auto}
nav a{color:var(--mut);text-decoration:none;padding:6px 14px;border-radius:8px;white-space:nowrap;font-weight:600;font-size:13px}
nav a:hover{background:var(--bg);color:var(--ink)}
main{max-width:1280px;margin:0 auto;padding:22px 24px 50px}
section{margin-top:30px;scroll-margin-top:56px}
h2{font-size:18px;margin:0 0 12px;display:flex;align-items:center;gap:8px}
h2:before{content:"";width:4px;height:18px;background:var(--teal);border-radius:2px}
.grid{display:grid;gap:14px}
.kpis{grid-template-columns:repeat(auto-fit,minmax(230px,1fr))}
.g2{grid-template-columns:repeat(auto-fit,minmax(420px,1fr))}
.g3{grid-template-columns:repeat(auto-fit,minmax(300px,1fr))}
@media(max-width:520px){.g2{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px;box-shadow:var(--shadow);min-width:0}
.card h3{margin:0 0 2px;font-size:14px}
.card .sub{color:var(--mut);font-size:12px;margin-bottom:10px}
.kpi .lbl{color:var(--mut);font-size:12px;text-transform:uppercase;letter-spacing:.5px;font-weight:600}
.kpi .val{font-size:27px;font-weight:700;margin:4px 0 2px}
.kpi .note{color:var(--mut);font-size:12px}
.kpi{border-top:3px solid var(--teal)}
.kpi.warn{border-top-color:var(--amber)}.kpi.bad{border-top-color:var(--red)}.kpi.blue{border-top-color:var(--blue)}
.insights{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:10px}
.ins{display:flex;gap:10px;padding:11px 13px;border-radius:10px;background:var(--bg);border:1px solid var(--line)}
.ins i{font-style:normal;font-size:18px;line-height:1.2}
.ins b{display:block}
svg{display:block;width:100%;height:auto}
svg text{fill:var(--mut);font-size:11px}
.legend{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:12px;color:var(--mut);margin-top:8px}
.legend span:before{content:"";display:inline-block;width:10px;height:10px;border-radius:3px;background:var(--c);margin-right:6px;vertical-align:-1px}
.hb{display:grid;grid-template-columns:minmax(90px,44%) 1fr auto;gap:4px 10px;align-items:center;font-size:12.5px}
.hb .n{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.hb .bar{background:var(--grid);border-radius:5px;height:14px;overflow:hidden}
.hb .bar div{height:100%;border-radius:5px}
.hb .v{color:var(--mut);font-variant-numeric:tabular-nums;text-align:right}
table{width:100%;border-collapse:collapse;font-size:12.5px}
th{text-align:left;color:var(--mut);font-weight:600;font-size:11.5px;padding:6px 8px;border-bottom:1px solid var(--line);white-space:nowrap}
td{padding:7px 8px;border-bottom:1px solid var(--line);vertical-align:middle}
tr:last-child td{border-bottom:0}
.num{text-align:right;font-variant-numeric:tabular-nums}
.wrap{overflow-x:auto}
.pill{display:inline-block;padding:1px 9px;border-radius:99px;font-size:11.5px;font-weight:600;color:#fff}
.pill.Verde{background:var(--green)}.pill.Amarillo{background:var(--amber)}.pill.Rojo{background:var(--red)}
.mini{background:var(--grid);border-radius:4px;height:8px;min-width:70px;overflow:hidden}
.mini div{height:100%;border-radius:4px}
.tag{font-size:11px;color:var(--red);font-weight:600}
#tip{position:fixed;pointer-events:none;background:#0b1620;color:#fff;padding:7px 10px;border-radius:8px;font-size:12px;z-index:50;display:none;max-width:260px;box-shadow:0 4px 14px rgba(0,0,0,.3)}
footer{color:var(--mut);font-size:12px;text-align:center;padding:10px 24px 30px}
.about{display:grid;grid-template-columns:1fr 1.5fr;gap:14px;align-items:start}
@media(max-width:820px){.about{grid-template-columns:1fr}}
.about p{margin:0 0 8px}
.about ul{margin:4px 0 0;padding-left:18px}
.tabs{display:flex;gap:4px;background:var(--bg);padding:3px;border-radius:10px;margin-right:10px}
.tabs button{border:0;background:transparent;color:var(--mut);font:600 13px "Segoe UI",system-ui,Arial,sans-serif;padding:6px 16px;border-radius:8px;cursor:pointer;white-space:nowrap}
.tabs button.on{background:var(--teal);color:#fff}
#anchors{display:flex;gap:4px}
.tb{display:flex;flex-wrap:wrap;gap:10px;align-items:center}
.tb input,.tb select{background:var(--card);color:var(--ink);border:1px solid var(--line);border-radius:8px;padding:8px 10px;font:inherit;font-size:13px}
.tb input{flex:1;min-width:220px}
.achips{display:flex;flex-wrap:wrap;gap:6px;margin:12px 0}
.ach{border:1px solid var(--line);background:var(--card);color:var(--ink);border-radius:99px;padding:4px 12px;font:inherit;font-size:12.5px;cursor:pointer}
.ach b{color:var(--mut);font-weight:600;margin-left:4px}
.ach.on{background:var(--teal);border-color:var(--teal);color:#fff}.ach.on b{color:#fff;opacity:.85}
.sumbar{display:flex;flex-wrap:wrap;gap:6px 26px;color:var(--mut);font-size:12.5px;margin:2px 0 12px}
.sumbar b{color:var(--ink)}
#t_emp tbody tr{cursor:pointer}
#t_emp tbody tr:hover td{background:var(--bg)}
#t_emp th.s{cursor:pointer;user-select:none}
#t_emp th.s:hover{color:var(--ink)}
.av{display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;border-radius:50%;color:#fff;font-weight:700;font-size:11.5px;margin-right:9px;flex:none;vertical-align:middle}
.pill.Activo{background:var(--green)}.pill.Vacaciones{background:var(--blue)}.pill.Incapacidad{background:var(--amber)}
.pill.k-Excelente{background:var(--green)}.pill.k-Sobresaliente{background:var(--teal);color:#fff}.pill.k-Cumple{background:var(--amber)}.pill.k-Por{background:var(--red)}
.morebtn{display:block;margin:14px auto 0;border:1px solid var(--line);background:var(--card);color:var(--ink);padding:8px 20px;border-radius:8px;font:inherit;cursor:pointer}
#ovl{position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:60;display:none}
#drawer{position:fixed;top:0;right:0;bottom:0;width:min(580px,100%);background:var(--bg);z-index:61;transform:translateX(105%);transition:transform .25s;overflow:auto;box-shadow:-8px 0 30px rgba(0,0,0,.25)}
#drawer.open{transform:none}
.dh{background:linear-gradient(120deg,#0b3b3a,#0f766e);color:#fff;padding:20px 22px;position:relative}
.dh .av{width:56px;height:56px;font-size:20px;margin:0 14px 0 0;border:2px solid rgba(255,255,255,.5)}
.dh h3{margin:0;font-size:20px}.dh p{margin:2px 0 0;opacity:.9}
.dx{position:absolute;top:12px;right:14px;display:flex;gap:6px}
.dx button{background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.3);color:#fff;border-radius:8px;padding:4px 10px;cursor:pointer;font:inherit;font-size:12px}
.db{padding:16px 18px 30px;display:grid;gap:12px}
.db .card{padding:14px 16px}
.db h4{margin:0 0 8px;font-size:13px;text-transform:uppercase;letter-spacing:.5px;color:var(--mut)}
.kv{display:grid;grid-template-columns:1fr 1fr;gap:8px 18px}
.kv div span{display:block;font-size:11.5px;color:var(--mut)}
.kv div b{font-weight:600}
.sc{display:grid;grid-template-columns:120px 1fr 34px;gap:6px 10px;align-items:center;font-size:12.5px}
.rng{position:relative;height:8px;background:var(--grid);border-radius:4px;margin:8px 0 2px}
.rng i{position:absolute;top:-3px;width:14px;height:14px;border-radius:50%;background:var(--teal);border:2px solid var(--card);transform:translateX(-50%)}
.rng u{position:absolute;top:-8px;bottom:-8px;width:2px;background:var(--amber)}
.hint{font-size:11.5px;color:var(--mut)}
@media print{body>*{display:none!important}body>#drawer{display:block!important;position:static;transform:none;width:auto;box-shadow:none;overflow:visible}.dx{display:none}}
.fbar{position:sticky;z-index:15;background:var(--bg);padding:10px 0 12px;display:flex;flex-wrap:wrap;gap:10px 20px;align-items:flex-end;border-bottom:1px solid var(--line)}
.fg{display:flex;flex-direction:column;gap:4px}
.fg>label{font-size:11px;color:var(--mut);text-transform:uppercase;letter-spacing:.5px;font-weight:600}
.fg select{background:var(--card);color:var(--ink);border:1px solid var(--line);border-radius:8px;padding:7px 9px;font:inherit;font-size:13px}
.presets{display:flex;flex-wrap:wrap;gap:6px}
.seg{display:flex;border:1px solid var(--line);border-radius:8px;overflow:hidden}
.seg button{border:0;background:var(--card);color:var(--mut);padding:7px 14px;cursor:pointer;font:inherit;font-size:13px;font-weight:600}
.seg button.on{background:var(--teal);color:#fff}
.kpi.click{cursor:pointer;transition:transform .12s,box-shadow .12s}
.kpi.click:hover{transform:translateY(-2px)}
.kpi.sel{box-shadow:0 0 0 2px var(--teal)}
.dl{font-size:12px;font-weight:700;padding:1px 8px;border-radius:99px;background:var(--bg);white-space:nowrap}
.dl.up{color:var(--green)}.dl.dn{color:var(--red)}
tr.sub td{font-weight:700;background:var(--bg)}
.pnl td:first-child{white-space:nowrap}
.warnbox{background:var(--bg);border:1px dashed var(--line);border-radius:10px;padding:18px;color:var(--mut);text-align:center}
#pk{grid-template-columns:repeat(auto-fit,minmax(340px,1fr))}
.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;vertical-align:0}
.ucode{display:inline-flex;align-items:center;font-size:10.5px;font-weight:800;letter-spacing:.7px;padding:2px 10px;border-radius:99px;color:#fff;background:var(--uc)}
.pcards{display:grid;grid-template-columns:repeat(auto-fill,minmax(285px,1fr));gap:14px}
.pc{text-align:left;background:var(--card);border:1px solid var(--line);border-left:6px solid var(--uc);border-radius:12px;padding:13px 15px 14px;cursor:pointer;font:inherit;color:var(--ink);box-shadow:var(--shadow);transition:transform .12s,box-shadow .12s}
.pc:hover{transform:translateY(-3px);box-shadow:0 8px 20px rgba(0,0,0,.16)}
.pc:focus-visible{outline:2px solid var(--teal);outline-offset:2px}
.pc .top{display:flex;justify-content:space-between;align-items:center;margin-bottom:7px}
.pc .nm{font-weight:700;font-size:15px;line-height:1.25}
.pc .meta{color:var(--mut);font-size:12px;margin:2px 0 12px}
.pl{display:flex;justify-content:space-between;font-size:12px;color:var(--mut)}.pl b{color:var(--ink)}
.pbar{position:relative;height:9px;background:var(--grid);border-radius:5px;margin:5px 0 13px}
.pbar i{position:absolute;left:0;top:0;bottom:0;border-radius:5px;background:var(--uc)}
.pbar b{position:absolute;top:-4px;bottom:-4px;width:3px;border-radius:2px;background:var(--ink);transform:translateX(-50%)}
.pf{display:grid;grid-template-columns:1fr 1fr;gap:8px;font-size:11.5px;color:var(--mut)}
.pf b{display:block;font-size:13.5px;color:var(--ink)}
.gt{min-width:860px}
.gh,.gr{display:grid;grid-template-columns:220px 1fr;gap:10px;align-items:center}
.gm{position:relative;display:grid;grid-template-columns:repeat(var(--n),1fr);font-size:11px;color:var(--mut);border-bottom:1px solid var(--line);margin-bottom:4px}
.gm span{padding:2px 0 5px 4px;border-left:1px solid var(--grid)}
.gtl{position:absolute;top:-17px;transform:translateX(-50%);background:var(--ink);color:var(--bg);font-size:10px;font-weight:700;padding:1px 7px;border-radius:99px}
.gr{cursor:pointer;border-radius:8px;padding:3px 4px}
.gr:hover{background:var(--bg)}
.gl{display:flex;flex-direction:column;font-size:12.5px;line-height:1.25;min-width:0}
.gl b{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.gl small{color:var(--mut)}
.gtk{position:relative;height:30px;background-image:linear-gradient(to right,var(--grid) 1px,transparent 1px);background-size:calc(100% / var(--n)) 100%}
.gb{position:absolute;top:7px;height:16px;border-radius:5px;background:var(--grid);border:1.5px solid var(--uc);overflow:hidden}
.gb i{display:block;height:100%;background:var(--uc)}
.gd{position:absolute;top:11px;height:8px;border-radius:0 4px 4px 0;background:repeating-linear-gradient(45deg,var(--red) 0 4px,transparent 4px 8px);opacity:.8}
.gtoday{position:absolute;top:-2px;bottom:-2px;width:2px;background:var(--ink);z-index:2}
.why{display:grid;grid-template-columns:22px 1fr 34px;gap:6px 8px;font-size:13px;align-items:start}
.why .pt{text-align:right;font-weight:700;color:var(--mut)}
details summary{cursor:pointer}
details ul{margin:10px 0 0;padding-left:20px;color:var(--mut)}
details li{margin:3px 0}
[hidden]{display:none!important}
.gt{padding-top:20px}
#tip{z-index:90}
.hist{font-size:12px}
.hr{display:grid;grid-template-columns:98px 1fr;gap:8px;align-items:center;margin:5px 0}
.hl{font-size:11.5px;color:var(--mut);line-height:1.2}.hl b{color:var(--ink)}
.ht{position:relative;height:26px;background-image:linear-gradient(to right,var(--grid) 1px,transparent 1px);background-size:calc(100% / var(--n)) 100%}
.hist .gm{margin-bottom:0}.hist .gm span{font-size:10px;padding-left:3px;overflow:hidden;white-space:nowrap}
.rd{position:absolute;top:7px;width:12px;height:12px;border-radius:50%;background:var(--amber);transform:translateX(-50%);border:2px solid var(--card);z-index:1}
.rd.key{background:var(--red)}
.hc{position:absolute;top:6px;height:14px;opacity:.75;border:1px solid var(--card);border-radius:3px}
.hb2{position:absolute;bottom:2px;background:var(--violet);opacity:.75;border-radius:2px 2px 0 0;border-left:3px solid transparent;border-right:3px solid transparent;background-clip:padding-box}
.qa{border-top:1px solid var(--line);padding:8px 0}.qa:first-of-type{border-top:0}
.qa summary{font-weight:600;font-size:13px}.qa div{margin-top:6px;font-size:13px;line-height:1.5;color:var(--ink)}
#pry_diag .insights .ins b{margin-bottom:2px}
</style>
</head>
<body>
<header>
  <h1>Andina Industrial S.A.S.</h1>
  <p>Fabricante y comercializador B2B de soluciones hidráulicas y plásticas (tubería PVC, válvulas, tanques, bombas y riego), con planta en Itagüí, oficina central en Medellín y sucursales en Bogotá, Cali y Barranquilla.</p>
  <div class="chips" id="chips"></div>
</header>
<nav><div class="tabs"><button class="on" data-v="pan">Panorama general</button><button data-v="dash">Análisis detallado</button><button data-v="pry">Proyectos</button><button data-v="emp">Empleados</button></div><div id="anchors" style="display:none"><a href="#ventas">Ventas</a><a href="#personas">Personas</a><a href="#operacion">Operación y riesgos</a></div></nav>
<main id="v_pan">
<div class="fbar" id="fbar">
  <div class="fg"><label>Período</label><div class="presets" id="presets"></div></div>
  <div class="fg"><label>Desde</label><select id="p_from"></select></div>
  <div class="fg"><label>Hasta</label><select id="p_to"></select></div>
  <div class="fg"><label>Comparar con</label><select id="p_cmp"><option value="prev">Período anterior equivalente</option><option value="yoy">Mismo período del año anterior</option><option value="none">Sin comparación</option></select></div>
  <div class="fg"><label>Ver por</label><div class="seg" id="p_gran"><button data-g="m" class="on">Mes</button><button data-g="q">Trimestre</button></div></div>
</div>
<div class="hint" id="fsum" style="margin:10px 2px 14px"></div>

<section style="margin-top:0">
  <h2>Indicadores financieros del período</h2>
  <div class="grid kpis" id="pk"></div>
  <div class="hint" style="margin-top:8px">Haz clic en un indicador para ver su evolución en el gráfico principal.</div>
</section>

<section>
  <div class="grid about">
    <div class="card"><h3>¿Qué es la empresa y cómo gana dinero?</h3><div class="sub">Lectura rápida del archivo</div><div id="about"></div></div>
    <div class="card"><h3>Lo que llama la atención</h3><div class="sub">Se recalcula con el período seleccionado</div><div class="insights" id="insights" style="grid-template-columns:repeat(auto-fit,minmax(250px,1fr))"></div></div>
  </div>
</section>

<section>
  <h2>Evolución</h2>
  <div class="grid g2">
    <div class="card"><h3 id="h_main"></h3><div class="sub" id="s_main"></div><div class="presets" id="mchips" style="margin-bottom:8px"></div><div id="c_main"></div><div class="legend" id="l_main"></div></div>
    <div class="card"><h3>Márgenes</h3><div class="sub">Bruto, EBITDA y neto sobre ingresos, según la vista elegida</div><div id="c_mar"></div><div class="legend"><span style="--c:var(--teal)">Margen bruto</span><span style="--c:var(--blue)">Margen EBITDA</span><span style="--c:var(--amber)">Margen neto</span></div></div>
  </div>
</section>

<section>
  <h2>Estado de resultados del período</h2>
  <div class="grid g2">
    <div class="card"><h3>De los ingresos a la utilidad neta</h3><div class="sub">Cascada: a dónde va cada peso facturado</div><div id="c_wf"></div></div>
    <div class="card"><h3>P&amp;G resumido</h3><div class="sub" id="s_pnl"></div><div class="wrap" id="t_pnl"></div></div>
  </div>
</section>

<section>
  <h2>Ejecución presupuestal</h2>
  <div class="grid g2">
    <div class="card"><h3>Presupuesto vs ejecutado por mes</h3><div class="sub" id="s_pvm"></div><div id="c_pvm"></div><div class="legend"><span style="--c:var(--blue)">Presupuesto</span><span style="--c:var(--teal)">Ejecutado</span></div></div>
    <div class="card"><h3>Desviación por área</h3><div class="sub">Ejecutado vs presupuesto en el período</div><div id="c_pva2"></div></div>
  </div>
</section>

<section>
  <h2>Foto a la fecha de corte (<span id="corte"></span>)</h2>
  <div class="grid kpis" id="kpis"></div>
</section>
</main>
<main id="v_dash" hidden>
<section id="ventas" style="margin-top:0">
  <h2>Ventas 2026 (detalle de facturas)</h2>
  <div class="grid g2">
    <div class="card"><h3>Venta neta mensual y margen</h3><div class="sub">Base: facturas del archivo (ene–nov 2026)</div><div id="c_vm"></div><div class="legend"><span style="--c:var(--teal)">Utilidad bruta</span><span style="--c:var(--teal2)">Costo</span></div></div>
    <div class="card"><h3>Venta por canal</h3><div class="sub">Distribuidor, directo, licitación y e-commerce</div><div id="c_canal"></div></div>
  </div>
  <div class="grid g3" style="margin-top:14px">
    <div class="card"><h3>Venta por categoría de producto</h3><div class="sub">Dónde está el volumen</div><div id="c_cat"></div></div>
    <div class="card"><h3>Venta por sector del cliente</h3><div class="sub">Quién compra</div><div id="c_sec"></div></div>
    <div class="card"><h3>Top 8 clientes</h3><div class="sub">Por venta neta 2026</div><div id="c_cli"></div></div>
  </div>
  <div class="grid g2" style="margin-top:14px">
    <div class="card"><h3>Productos: venta y margen</h3><div class="sub">Top 10 por venta neta; el margen es utilidad bruta / venta</div><div class="wrap" id="t_prod"></div></div>
    <div class="card"><h3>Margen unitario del catálogo</h3><div class="sub">20 referencias, margen sobre precio de lista</div><div id="c_mg"></div></div>
  </div>
</section>

<section id="personas">
  <h2>Personas</h2>
  <div class="grid g3">
    <div class="card"><h3>Headcount por área</h3><div class="sub" id="s_hc"></div><div id="c_hc"></div></div>
    <div class="card"><h3>Por sede</h3><div class="sub">Distribución geográfica</div><div id="c_sede"></div></div>
    <div class="card"><h3>Tipo de contrato</h3><div class="sub">Estabilidad laboral</div><div id="c_con"></div></div>
  </div>
  <div class="grid g3" style="margin-top:14px">
    <div class="card"><h3>Desempeño 2025</h3><div class="sub" id="s_perf"></div><div id="c_perf"></div></div>
    <div class="card"><h3>Retiros 2025-2026: motivos</h3><div class="sub" id="s_ret"></div><div id="c_mot"></div></div>
    <div class="card"><h3>Retiros por área</h3><div class="sub">Dónde se concentra la rotación</div><div id="c_reta"></div></div>
  </div>
  <div class="card" style="margin-top:14px"><h3>Áreas, gerentes y costo de personal</h3><div class="sub">El % compara el costo anual de personal contra el presupuesto anual 2026 del área (&gt;100% resaltado)</div><div class="wrap" id="t_areas"></div></div>
</section>

<section id="operacion">
  <h2>Operación y riesgos</h2>
  <div class="grid g3">
    <div class="card"><h3>Cartera por cobrar</h3><div class="sub" id="s_cart"></div><div id="c_cart"></div></div>
    <div class="card"><h3>Mora (cartera no pagada)</h3><div class="sub">Rangos de días de mora</div><div id="c_mora"></div></div>
    <div class="card"><h3>Ejecución presupuestal 2026</h3><div class="sub">Meses-área según desviación</div><div id="c_pvs"></div></div>
  </div>
  <div class="grid g3" style="margin-top:14px">
    <div class="card"><h3>Inventario por categoría</h3><div class="sub" id="s_inv"></div><div id="c_invc"></div></div>
    <div class="card"><h3>Inventario por bodega</h3><div class="sub">Valor al costo</div><div id="c_invb"></div></div>
    <div class="card"><h3>Presupuesto vs ejecutado por área</h3><div class="sub">Acumulado 2026</div><div id="c_pva"></div></div>
  </div>
  <div class="card" style="margin-top:14px"><h3>Alertas de inventario: reabastecer</h3><div class="sub">Referencias bajo el stock mínimo (cobertura = stock / mínimo)</div><div class="wrap" id="t_inv"></div></div>
</section>

</main>
<main id="v_pry" hidden>
  <h2 style="margin-top:0">Proyectos estratégicos</h2>
  <div class="grid kpis" id="pry_k"></div>
  <div class="tb" style="margin-top:18px">
    <div class="tb" id="pry_fl" style="flex:1"><div class="achips" id="pry_chips" style="margin:0"></div>
    <select id="pry_area" style="margin-left:auto"></select>
    <select id="pry_sort"><option value="urg">Ordenar: más urgente primero</option><option value="pres">Ordenar: mayor presupuesto</option><option value="av">Ordenar: menor avance</option><option value="fin">Ordenar: fecha de fin</option></select></div>
    <div class="seg" id="pry_view"><button data-v="cards" class="on">Tarjetas</button><button data-v="gantt">Cronograma</button><button data-v="diag">Diagnóstico</button></div>
  </div>
  <div class="hint" style="margin:10px 2px 12px" id="pry_hint"></div>
  <div class="pcards" id="pry_cards"></div>
  <div id="pry_diag" hidden></div>
  <div class="card" id="pry_gantt" hidden><div class="wrap"><div class="gt" id="gt_in"></div></div>
    <div class="legend" style="margin-top:12px"><span style="--c:var(--teal)">Avance real</span><span style="--c:var(--grid)">Duración planificada</span><span style="--c:var(--red)">Atraso (plazo vencido)</span><span style="--c:var(--ink)">Hoy (corte)</span></div></div>
  <details class="card" style="margin-top:18px"><summary><b>¿Cómo se calcula el código de urgencia?</b></summary>
    <ul>
      <li><b>Plazo vencido:</b> +2 puntos; +1 si pasan de 60 días de atraso; +1 más si pasan de 120; +2 si falta más de la mitad del alcance (+1 si falta más del 30%).</li>
      <li><b>Dentro del plazo:</b> se compara el avance real con el que se esperaría según las fechas: +1 si va más de 10 puntos por debajo, +2 si más de 25, +3 si más de 50. Si faltan 45 días o menos y resta más del 30% del alcance, +2.</li>
      <li><b>Gasto vs avance:</b> +1 si el porcentaje de presupuesto gastado supera al avance en más de 3%; +2 si lo supera en más de 10%.</li>
      <li><b>Código:</b> <span style="color:#dc2626;font-weight:700">Crítico</span> 6 o más puntos · <span style="color:#ea580c;font-weight:700">Alto</span> 4–5 · <span style="color:#ca8a04;font-weight:700">Medio</span> 2–3 · <span style="color:#16a34a;font-weight:700">Bajo</span> 0–1.</li>
      <li>Es un cálculo propio sobre las fechas, el avance y el gasto del archivo. <b>No usa</b> la columna «Semáforo» del Excel, que en varios proyectos no refleja el atraso real.</li>
    </ul>
  </details>
</main>
<main id="v_emp" hidden>
  <h2 style="margin-top:0">Directorio de empleados</h2>
  <div class="tb">
    <input id="f_q" type="search" placeholder="Buscar por nombre, cargo o código…">
    <select id="f_area"></select><select id="f_sede"></select><select id="f_estado"></select><select id="f_con"></select>
    <button class="morebtn" id="f_clear" style="margin:0">Limpiar</button>
  </div>
  <div class="achips" id="achips"></div>
  <div class="sumbar" id="sumbar"></div>
  <div class="card" style="padding:6px 10px"><div class="wrap"><table id="t_emp"></table></div></div>
  <button class="morebtn" id="f_more">Mostrar más</button>
</main>

<footer>Datos tomados de <b>Andina_Industrial_Datos_Corporativos.xlsx</b> (base sintética, cifras en COP, corte 1-dic-2026). Este archivo funciona sin internet.</footer>
<div id="tip"></div>

<script>
const D=/*DATA*/;
const $=s=>document.querySelector(s);
const C={teal:'var(--teal)',blue:'var(--blue)',amber:'var(--amber)',red:'var(--red)',green:'var(--green)',violet:'var(--violet)'};
const PAL=['#0f766e','#2563eb','#d97706','#7c3aed','#dc2626','#16a34a','#0891b2','#be185d','#64748b'];
const MES=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const lab=m=>MES[+m.slice(5,7)-1]+' '+m.slice(2,4);
const nf=new Intl.NumberFormat('es-CO');
const dec=(x,d=1)=>x.toFixed(d).replace('.',',');
const money=n=>{const a=Math.abs(n);return a>=1e9?'$'+dec(n/1e9)+' mil M':a>=1e6?'$'+nf.format(Math.round(n/1e6))+' M':'$'+nf.format(Math.round(n))};
const pct=(x,d=1)=>dec(x*100,d)+'%';
const sum=(a,f)=>a.reduce((s,x)=>s+(f?f(x):x),0);
const K=D.kpi;
const dict=o=>Object.entries(o).map(([k,v])=>({k,v})).sort((a,b)=>b.v-a.v);
const AREA={};D.areas.forEach(a=>AREA[a.id]=a.a);

/* ---------- tooltip ---------- */
const tip=$('#tip');
document.addEventListener('mousemove',e=>{const t=e.target.closest('[data-tip]');if(!t){tip.style.display='none';return}
 tip.innerHTML=t.getAttribute('data-tip');tip.style.display='block';
 const w=tip.offsetWidth,x=Math.min(e.clientX+14,innerWidth-w-8);tip.style.left=x+'px';tip.style.top=(e.clientY+16)+'px'});

/* ---------- chart helpers ---------- */
function niceMax(v){const p=Math.pow(10,Math.floor(Math.log10(v)));const m=v/p;return (m<=1?1:m<=2?2:m<=2.5?2.5:m<=5?5:10)*p}
function lineChart(el,labels,series,o={}){
 const W=760,H=250,l=58,r=14,t=12,b=28,iw=W-l-r,ih=H-t-b;
 let mx=niceMax(Math.max(...series.flatMap(s=>s.v))*1.02),mn=o.min??0;
 const LB=o.raw?(q=>q):lab,fy=o.fmt||money,x=i=>l+(labels.length==1?iw/2:i*iw/(labels.length-1)),y=v=>t+ih-(v-mn)/(mx-mn)*ih;
 let s=`<svg viewBox="0 0 ${W} ${H}">`;
 for(let i=0;i<=4;i++){const v=mn+(mx-mn)*i/4,yy=y(v);s+=`<line x1="${l}" x2="${W-r}" y1="${yy}" y2="${yy}" stroke="var(--grid)"/><text x="${l-6}" y="${yy+4}" text-anchor="end">${fy(v)}</text>`}
 const step=Math.ceil(labels.length/12);
 labels.forEach((q,i)=>{if(i%step==0)s+=`<text x="${x(i)}" y="${H-8}" text-anchor="middle">${LB(q)}</text>`});
 series.forEach(se=>{
  const pts=se.v.map((v,i)=>`${x(i)},${y(v)}`);
  if(se.area)s+=`<polygon points="${l},${y(mn)} ${pts.join(' ')} ${x(se.v.length-1)},${y(mn)}" fill="${se.c}" opacity=".12"/>`;
  s+=`<polyline points="${pts.join(' ')}" fill="none" stroke="${se.c}" stroke-width="2.4" stroke-linejoin="round"/>`});
 labels.forEach((q,i)=>{const tp=`<b>${LB(q)}</b><br>`+series.map(se=>`${se.n}: ${(o.tfmt||fy)(se.v[i])}`).join('<br>');
  s+=`<rect x="${x(i)-iw/labels.length/2}" y="${t}" width="${iw/labels.length}" height="${ih}" fill="transparent" data-tip="${tp.replace(/"/g,'&quot;')}"/>`});
 el.innerHTML=s+'</svg>'}
function stackBars(el,labels,a,bv,o={}){ // a: bottom (utilidad), bv: top (costo)
 const W=760,H=250,l=58,r=10,t=12,b=28,iw=W-l-r,ih=H-t-b,n=labels.length,bw=iw/n*.62;
 const mx=niceMax(Math.max(...a.map((v,i)=>v+bv[i]))*1.02),y=v=>t+ih-v/mx*ih;let s=`<svg viewBox="0 0 ${W} ${H}">`;
 for(let i=0;i<=4;i++){const v=mx*i/4,yy=y(v);s+=`<line x1="${l}" x2="${W-r}" y1="${yy}" y2="${yy}" stroke="var(--grid)"/><text x="${l-6}" y="${yy+4}" text-anchor="end">${money(v)}</text>`}
 labels.forEach((q,i)=>{const cx=l+iw/n*(i+.5),tot=a[i]+bv[i],tp=`<b>${lab(q)}</b><br>Venta: ${money(tot)}<br>Utilidad bruta: ${money(a[i])} (${pct(a[i]/tot)})`;
  s+=`<g data-tip="${tp}"><rect x="${cx-bw/2}" y="${y(tot)}" width="${bw}" height="${y(a[i])-y(tot)}" rx="3" fill="var(--teal2)" stroke="var(--teal)" stroke-opacity=".25"/><rect x="${cx-bw/2}" y="${y(a[i])}" width="${bw}" height="${y(0)-y(a[i])}" fill="var(--teal)"/><text x="${cx}" y="${H-8}" text-anchor="middle">${lab(q)}</text></g>`});
 el.innerHTML=s+'</svg>'}
function groupBars(el,labels,A,B,o={}){
 const W=520,H=210,l=64,r=6,t=10,b=26,iw=W-l-r,ih=H-t-b,n=labels.length,bw=iw/n*.34;
 const mx=niceMax(Math.max(...A,...B)*1.02),y=v=>t+ih-v/mx*ih;let s=`<svg viewBox="0 0 ${W} ${H}">`;
 for(let i=0;i<=4;i++){const v=mx*i/4,yy=y(v);s+=`<line x1="${l}" x2="${W-r}" y1="${yy}" y2="${yy}" stroke="var(--grid)"/><text x="${l-5}" y="${yy+4}" text-anchor="end">${money(v)}</text>`}
 labels.forEach((q,i)=>{const cx=l+iw/n*(i+.5),tp=`<b>${lab(q)}</b><br>Presupuesto: ${money(A[i])}<br>Ejecutado: ${money(B[i])} (${pct(B[i]/A[i]-1)})`;
  s+=`<g data-tip="${tp}"><rect x="${cx-bw-1}" y="${y(A[i])}" width="${bw}" height="${y(0)-y(A[i])}" rx="2" fill="var(--blue)"/><rect x="${cx+1}" y="${y(B[i])}" width="${bw}" height="${y(0)-y(B[i])}" rx="2" fill="var(--teal)"/><text x="${cx}" y="${H-7}" text-anchor="middle">${lab(q)[0].toUpperCase()+lab(q).slice(1,3)}</text></g>`});
 el.innerHTML=s+'</svg>'}
const q=x=>String(x).replace(/"/g,'&quot;');
function hbars(el,items,o={}){
 const f=o.fmt||money,mx=o.max||Math.max(...items.map(i=>i.v)),col=o.colors||(()=>o.color||C.teal);
 el.innerHTML='<div class="hb">'+items.map((it,i)=>`<div class="n" title="${q(it.k)}">${it.k}</div><div class="bar" data-tip="${q(it.k+': '+f(it.v)+(it.extra?'<br>'+it.extra:''))}"><div style="width:${Math.max(1.5,it.v/mx*100)}%;background:${col(it,i)}"></div></div><div class="v">${o.label?o.label(it):f(it.v)}</div>`).join('')+'</div>'}
function donut(el,items,o={}){
 const f=o.fmt||(v=>nf.format(v)),tot=sum(items,i=>i.v),R=70,r=44,cx=90,cy=90,cols=o.colors||PAL;let a0=-Math.PI/2,s=`<div style="display:flex;gap:14px;align-items:center;flex-wrap:wrap"><svg viewBox="0 0 180 180" style="width:170px;flex:none">`;
 items.forEach((it,i)=>{const a1=a0+it.v/tot*2*Math.PI,lg=a1-a0>Math.PI?1:0,P=(rr,a)=>[cx+rr*Math.cos(a),cy+rr*Math.sin(a)];
  const [x1,y1]=P(R,a0),[x2,y2]=P(R,a1-.0001),[x3,y3]=P(r,a1-.0001),[x4,y4]=P(r,a0);
  s+=`<path d="M${x1},${y1} A${R},${R} 0 ${lg} 1 ${x2},${y2} L${x3},${y3} A${r},${r} 0 ${lg} 0 ${x4},${y4}Z" fill="${cols[i%cols.length]}" data-tip="${q(it.k)}: ${f(it.v)} (${pct(it.v/tot)})"/>`;a0=a1});
 s+=`<text x="${cx}" y="${cy-1}" text-anchor="middle" style="font-size:12.5px;font-weight:700;fill:var(--ink)">${o.center??f(tot)}</text><text x="${cx}" y="${cy+14}" text-anchor="middle">${o.cl||'total'}</text></svg><div style="flex:1;min-width:120px;font-size:12.5px">`;
 s+=items.map((it,i)=>`<div style="display:flex;justify-content:space-between;gap:8px;padding:2px 0"><span><span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:${cols[i%cols.length]};margin-right:6px"></span>${it.k}</span><span style="color:var(--mut)">${pct(it.v/tot,0)}</span></div>`).join('')+'</div></div>';
 el.innerHTML=s}
function kpi(l,v,n,cls=''){return `<div class="card kpi ${cls}"><div class="lbl">${l}</div><div class="val">${v}</div><div class="note">${n}</div></div>`}

/* ---------- derived numbers ---------- */
const fin=D.fin,last12=fin.slice(-12),prev12=fin.slice(0,12);
const ing12=sum(last12,x=>x.ing),ingP=sum(prev12,x=>x.ing),growth=ing12/ingP-1;
const ebM=K.ebitda24/K.ing24,netM=K.un24/K.ing24,grM=K.ub26/K.ventas26;
const carteraNoPag=K.cartera_v+K.cartera_p,carteraTot=carteraNoPag+K.cartera_pag;
const over100=D.areas.filter(a=>a.costo/a.ppto>1);
const corte=new Date('2026-12-01'),vencidos=D.pry.filter(p=>new Date(p.fin)<corte&&p.av<1);
const ing26=sum(fin.filter(x=>x.m>='2026-01'),x=>x.ing),cover=K.ventas26/ing26;
const prodArea=D.areas.find(a=>a.a=='Producción');
const retProd=D.ret_area['Producción']||0,retLog=D.ret_area['Logística y Cadena de Suministro']||0;
const top3=D.v_categoria.slice(0,3),top3s=sum(top3,x=>x.v)/K.ventas26;

/* ---------- header chips ---------- */
$('#chips').innerHTML=[`${K.emp} empleados`,`10 áreas`,`${K.clientes} clientes B2B`,`${K.productos} productos`,`5 sedes`,`Corte: ${D.corte}`].map(t=>`<span class="chip">${t}</span>`).join('');
$('#corte').textContent=D.corte;
$('#kpis').innerHTML=
 kpi('Empleados',nf.format(K.emp),`Costo mensual ${money(K.costo_mes)} · antigüedad prom. ${dec(K.antig)} años`)+
 kpi('Inventario',money(K.inv),`${D.inv_alert.length} referencias-bodega bajo el mínimo`,D.inv_alert.length>8?'warn':'')+
 kpi('Cartera vencida',money(K.cartera_v),`${pct(K.cartera_v/carteraNoPag,0)} de la cartera por cobrar; ${pct(D.mora['+60']/carteraNoPag,0)} con +60 días`,'bad')+
 kpi('Proyectos estratégicos',money(K.pry),`${D.pry.length} proyectos · gastado ${pct(K.pry_gasto/K.pry,0)} del presupuesto`,'warn')+
 kpi('Rotación 2025-26',nf.format(K.retiros)+' retiros',`≈ ${pct(K.retiros/K.emp,0)} del headcount · desempeño prom. ${dec(K.perf,2)}/5`)+
 kpi('Clientes y catálogo',nf.format(K.clientes)+' clientes',`${K.productos} productos · ${nf.format(K.facturas)} facturas en 2026`,'blue');
/* ---------- about + insights ---------- */
$('#about').innerHTML=`<p><b>Negocio:</b> Andina Industrial fabrica y vende productos para manejo de agua y construcción liviana: tubería PVC y PEAD, accesorios, válvulas, tanques plásticos, bombas, riego por goteo y artículos para el hogar. Vende a <b>${K.clientes} clientes empresariales</b> (constructoras, gobierno, agroindustria, ferreterías, retail, industria y distribuidores) por cuatro canales: distribuidores, venta directa, licitaciones y e-commerce.</p>
<p><b>Dimensión:</b> factura ≈ ${money(ing12/12)} al mes, con margen bruto de ~${pct(sum(fin,x=>x.ub)/K.ing24,0)} y margen neto de ~${pct(netM,0)}. Tiene ${K.emp} personas (${pct(prodArea.h/K.emp,0)} en Producción), organizadas en 10 áreas, con bodegas en Itagüí, Bogotá y Cali.</p>
<p><b>Dónde se gana el dinero:</b> ${top3.map(x=>x.k).join(', ')} concentran ${pct(top3s,0)} de la venta 2026. El canal más grande es ${D.v_canal[0].k.toLowerCase()} (${pct(D.v_canal[0].v/K.ventas26,0)}).</p>
<p style="color:var(--mut);margin:0">Nota: es una base de datos <b>sintética</b> creada para practicar análisis, no una empresa real.</p>`;


/* ================= PANORAMA DINÁMICO ================= */
const FL=fin.map(x=>x.m),N=FL.length;
const PRE=[['l12','Últ. 12 meses',N-12,N-1],['y26','2026 (ene–nov)',13,N-1],['y25','Año 2025',1,12],['l6','Últ. 6 meses',N-6,N-1],['l3','Últ. trimestre',N-3,N-1],['all','Todo',0,N-1]];
const P={i0:N-12,i1:N-1,cmp:'prev',gran:'m',metric:'ing'};
const FK=['ing','cv','ub','ga','gv','eb','da','gf','uai','imp','un'];
const aggr=idx=>{const o={};FK.forEach(k=>o[k]=sum(idx,i=>fin[i][k]));o.mb=o.ub/o.ing;o.me=o.eb/o.ing;o.mn=o.un/o.ing;o.gop=o.ga+o.gv;return o};
const rngI=(a,b)=>Array.from({length:b-a+1},(_,i)=>a+i);
const MET={ing:{n:'Ingresos',f:o=>o.ing},ub:{n:'Utilidad bruta',f:o=>o.ub},eb:{n:'EBITDA',f:o=>o.eb},un:{n:'Utilidad neta',f:o=>o.un},gop:{n:'Gastos operativos',f:o=>o.gop,inv:true}};
const cmpShift=()=>P.cmp=='prev'?P.i1-P.i0+1:P.cmp=='yoy'?12:null;
const cmpIdx=idx=>{const sh=cmpShift();if(sh==null)return null;const c=idx.map(i=>i-sh);return c.every(i=>i>=0)?c:null};
const cmpName=()=>P.cmp=='yoy'?'mismo período del año anterior':'período anterior';
function groups(idx){
 if(P.gran=='m')return idx.map(i=>({idx:[i],label:lab(FL[i])}));
 const g={};idx.forEach(i=>{const m=FL[i],q=Math.floor((+m.slice(5,7)-1)/3)+1,k=m.slice(0,4)+'-'+q;(g[k]=g[k]||{idx:[],label:'T'+q+' '+m.slice(2,4)}).idx.push(i)});
 return Object.values(g).map(x=>({idx:x.idx,label:x.label+(x.idx.length<3?'*':'')}));
}
const dchip=(c,p,inv)=>{if(p==null||!p)return'';const d=c/p-1,good=inv?d<=0:d>=0;return `<span class="dl ${good?'up':'dn'}">${d>=0?'▲':'▼'} ${pct(Math.abs(d))}</span>`};
const ppchip=(c,p)=>{const d=(c-p)*100,good=d>=0;return `<span class="dl ${good?'up':'dn'}">${d>=0?'▲':'▼'} ${dec(Math.abs(d))} pp</span>`};
const VM={};D.ventas_mes.forEach(x=>VM[x.mes]=x);
const salesOf=idx=>{const ms=idx.map(i=>FL[i]).filter(m=>VM[m]);return {n:ms.length,v:sum(ms,m=>VM[m].v),u:sum(ms,m=>VM[m].u),f:sum(ms,m=>VM[m].n)}};
const pkpi=(key,lbl,val,note,cls='')=>`<div class="card kpi ${key?'click':''} ${cls} ${key&&P.metric==key?'sel':''}" ${key?`data-m="${key}"`:''}><div class="lbl">${lbl}</div><div class="val">${val}</div><div class="note">${note}</div></div>`;

function barsCmp(el,labels,vals,cv,o={}){
 const W=760,H=270,l=64,r=14,t=16,b=30,iw=W-l-r,ih=H-t-b,n=labels.length,bw=Math.min(46,iw/n*.62);
 const mx=niceMax(Math.max(...vals,...(cv||[]),1)*1.05),y=v=>t+ih-v/mx*ih,x=i=>l+iw/n*(i+.5);
 let s=`<svg viewBox="0 0 ${W} ${H}">`;
 for(let i=0;i<=4;i++){const v=mx*i/4,yy=y(v);s+=`<line x1="${l}" x2="${W-r}" y1="${yy}" y2="${yy}" stroke="var(--grid)"/><text x="${l-6}" y="${yy+4}" text-anchor="end">${money(v)}</text>`}
 const step=Math.ceil(n/12),avg=sum(vals)/n;
 vals.forEach((v,i)=>{s+=`<rect x="${x(i)-bw/2}" y="${y(v)}" width="${bw}" height="${Math.max(0,y(0)-y(v))}" rx="3" fill="var(--teal)" opacity=".9"/>`;if(i%step==0)s+=`<text x="${x(i)}" y="${H-9}" text-anchor="middle">${labels[i]}</text>`});
 s+=`<line x1="${l}" x2="${W-r}" y1="${y(avg)}" y2="${y(avg)}" stroke="var(--mut)" stroke-dasharray="5 4"/><text x="${W-r}" y="${y(avg)-5}" text-anchor="end">prom. ${money(avg)}</text>`;
 if(cv){s+=`<polyline points="${cv.map((v,i)=>x(i)+','+y(v)).join(' ')}" fill="none" stroke="var(--amber)" stroke-width="2.4"/>`+cv.map((v,i)=>`<circle cx="${x(i)}" cy="${y(v)}" r="3.5" fill="var(--amber)"/>`).join('')}
 labels.forEach((q,i)=>{let tp=`<b>${q}</b><br>${o.name}: ${money(vals[i])}`;if(cv)tp+=`<br>Comparación: ${money(cv[i])}`+(cv[i]?` (${vals[i]>=cv[i]?'+':'−'}${pct(Math.abs(vals[i]/cv[i]-1))})`:'');
  s+=`<rect x="${l+iw/n*i}" y="${t}" width="${iw/n}" height="${ih}" fill="transparent" data-tip="${tp}"/>`});
 el.innerHTML=s+'</svg>'}

function waterfall(el,c){
 const st=[['Ingresos',c.ing,'tot'],['Costo ventas',-c.cv,'neg'],['Utilidad bruta',c.ub,'sub'],['G. administ.',-c.ga,'neg'],['G. ventas',-c.gv,'neg'],['EBITDA',c.eb,'sub'],['Deprec. y amort.',-c.da,'neg'],['G. financieros',-c.gf,'neg'],['Impuesto',-c.imp,'neg'],['Utilidad neta',c.un,'tot']];
 const W=760,H=300,l=10,r=10,t=24,b=52,iw=W-l-r,ih=H-t-b,n=st.length,bw=iw/n*.66,mx=c.ing*1.06,y=v=>t+ih-v/mx*ih,x=i=>l+iw/n*(i+.5);
 let run=0,s=`<svg viewBox="0 0 ${W} ${H}"><line x1="${l}" x2="${W-r}" y1="${y(0)}" y2="${y(0)}" stroke="var(--grid)"/>`;
 st.forEach(([k,v,ty],i)=>{let a,bb;if(ty=='neg'){a=run;run+=v;bb=run}else{a=0;bb=v;run=v}
  const top=Math.max(a,bb),bot=Math.min(a,bb),col=ty=='neg'?'var(--red)':ty=='sub'?'var(--blue)':'var(--teal)';
  s+=`<g data-tip="${k}: ${ty=='neg'?'−':''}${money(Math.abs(v))}<br>${pct(Math.abs(v)/c.ing)} de los ingresos"><rect x="${x(i)-bw/2}" y="${y(top)}" width="${bw}" height="${Math.max(1.5,y(bot)-y(top))}" rx="2" fill="${col}"/>
  <text x="${x(i)}" y="${y(top)-5}" text-anchor="middle" style="fill:var(--ink);font-weight:600;font-size:10.5px">${ty=='neg'?'−':''}${money(Math.abs(v))}</text>`;
  const w=k.split(' ');const l1=w.length>1?w[0]:k,l2=w.length>1?w.slice(1).join(' '):'';
  s+=`<text x="${x(i)}" y="${H-30}" text-anchor="middle">${l1}</text><text x="${x(i)}" y="${H-17}" text-anchor="middle">${l2}</text></g>`;
  if(i<n-1&&st[i+1][2]=='neg')s+=`<line x1="${x(i)+bw/2}" x2="${x(i+1)-bw/2}" y1="${y(run)}" y2="${y(run)}" stroke="var(--mut)" stroke-dasharray="2 3"/>`});
 el.innerHTML=s+'</svg>'}

function renderPan(){
 const idx=rngI(P.i0,P.i1),n=idx.length,cur=aggr(idx),cidx=cmpIdx(idx),cm=cidx?aggr(cidx):null,cn=cmpName(),sh=cmpShift();
 $('#fsum').innerHTML=`<b style="color:var(--ink)">${lab(FL[P.i0])} → ${lab(FL[P.i1])}</b> · ${n} ${n==1?'mes':'meses'}`+(P.cmp=='none'?'':cm?` · comparado con <b style="color:var(--ink)">${lab(FL[cidx[0]])} → ${lab(FL[cidx[cidx.length-1]])}</b> (${cn})`:` · <span style="color:var(--amber)">sin datos para comparar con el ${cn}: el archivo empieza en ${lab(FL[0])}</span>`);
 document.querySelectorAll('#presets .ach').forEach(b=>{const p=PRE.find(x=>x[0]==b.dataset.p);b.classList.toggle('on',p[2]==P.i0&&p[3]==P.i1)});
 $('#p_from').value=P.i0;$('#p_to').value=P.i1;$('#p_cmp').value=P.cmp;
 document.querySelectorAll('#p_gran button').forEach(b=>b.classList.toggle('on',b.dataset.g==P.gran));
 /* KPIs */
 const vs=cm?`vs ${cn}`:'';
 const note=(chip,extra)=>(chip?`${chip} ${vs}<br>`:'')+extra;
 const sA=salesOf(idx),sB=cidx?salesOf(cidx):null,okS=sB&&sA.n>0&&sB.n==sA.n;
 $('#pk').innerHTML=
  pkpi('ing','Ingresos',money(cur.ing),note(cm&&dchip(cur.ing,cm.ing),`≈ ${money(cur.ing/n)} al mes`))+
  pkpi('ub','Utilidad bruta',money(cur.ub),note(cm&&dchip(cur.ub,cm.ub),`Margen bruto ${pct(cur.mb)}`+(cm?' · '+ppchip(cur.mb,cm.mb):'')))+
  pkpi('eb','EBITDA',money(cur.eb),note(cm&&dchip(cur.eb,cm.eb),`Margen EBITDA ${pct(cur.me)}`+(cm?' · '+ppchip(cur.me,cm.me):'')))+
  pkpi('un','Utilidad neta',money(cur.un),note(cm&&dchip(cur.un,cm.un),`Margen neto ${pct(cur.mn)}`+(cm?' · '+ppchip(cur.mn,cm.mn):'')))+
  pkpi('gop','Gastos operativos',money(cur.gop),note(cm&&dchip(cur.gop,cm.gop,true),`${pct(cur.gop/cur.ing)} de los ingresos (admin. + ventas)`),'warn')+
  pkpi('','Ventas facturadas',sA.n?money(sA.v):'—',sA.n?note(okS&&dchip(sA.v,sB.v),`Margen bruto ${pct(sA.u/sA.v)} · ${nf.format(sA.f)} facturas<br>${sA.n} de ${n} meses con detalle`):'El detalle de facturas solo cubre ene–nov 2026','blue');
 /* gráfico principal */
 const G=groups(idx),M=MET[P.metric],vals=G.map(g=>M.f(aggr(g.idx))),cv=cidx?G.map(g=>M.f(aggr(g.idx.map(i=>i-sh)))):null;
 $('#h_main').textContent='Evolución: '+M.n;$('#s_main').textContent=(P.gran=='m'?'Mensual':'Trimestral (* = trimestre incompleto)')+', en COP';
 $('#mchips').innerHTML=Object.entries(MET).map(([k,m])=>`<button class="ach ${k==P.metric?'on':''}" data-m="${k}">${m.n}</button>`).join('');
 barsCmp($('#c_main'),G.map(g=>g.label),vals,cv,{name:M.n});
 $('#l_main').innerHTML=`<span style="--c:var(--teal)">Período seleccionado</span>`+(cv?`<span style="--c:var(--amber)">${cn[0].toUpperCase()+cn.slice(1)}</span>`:'')+`<span style="--c:var(--mut)">Promedio</span>`;
 lineChart($('#c_mar'),G.map(g=>g.label),[{n:'Margen bruto',v:G.map(g=>aggr(g.idx).mb),c:C.teal},{n:'Margen EBITDA',v:G.map(g=>aggr(g.idx).me),c:C.blue},{n:'Margen neto',v:G.map(g=>aggr(g.idx).mn),c:C.amber}],{fmt:v=>(v*100).toFixed(1).replace('.0','').replace('.',',')+'%',tfmt:v=>pct(v,1),raw:1});
 /* cascada y P&G */
 waterfall($('#c_wf'),cur);
 const R=[['Ingresos operacionales','ing',0,1],['(−) Costo de ventas','cv',1],['Utilidad bruta','ub',0,1],['(−) Gastos administrativos','ga',1],['(−) Gastos de ventas y mercadeo','gv',1],['EBITDA','eb',0,1],['(−) Depreciación y amortización','da',1],['(−) Gastos financieros','gf',1],['Utilidad antes de impuestos','uai',0,1],['(−) Impuesto de renta (35%)','imp',1],['Utilidad neta','un',0,1]];
 $('#s_pnl').textContent=`${lab(FL[P.i0])} → ${lab(FL[P.i1])}`+(cm?` vs ${lab(FL[cidx[0]])} → ${lab(FL[cidx[cidx.length-1]])}`:'');
 $('#t_pnl').innerHTML='<table class="pnl"><tr><th>Concepto</th><th class="num">Período</th><th class="num">% ingr.</th>'+(cm?'<th class="num">Comparación</th><th class="num">Var.</th>':'')+'</tr>'+R.map(([l,k,cost,sub])=>{
  const d=cm&&cm[k]?cur[k]/cm[k]-1:null,good=cost?d<=0:d>=0;
  return `<tr class="${sub?'sub':''}"><td>${l}</td><td class="num">${money(cur[k])}</td><td class="num">${pct(cur[k]/cur.ing)}</td>`+(cm?`<td class="num">${money(cm[k])}</td><td class="num" style="color:var(--${good?'green':'red'})">${d==null?'—':(d>=0?'+':'−')+pct(Math.abs(d))}</td>`:'')+'</tr>'}).join('')+'</table>';
 /* presupuesto vs ejecución */
 const ms=new Set(idx.map(i=>FL[i])),rows=D.pvr_am.filter(r=>ms.has(r.m)),mlist=[...new Set(rows.map(r=>r.m))].sort();
 if(!rows.length){const msg=`<div class="warnbox">El presupuesto vs ejecución solo existe para ene–nov 2026.<br>Elige un período que incluya esos meses.</div>`;$('#c_pvm').innerHTML=msg;$('#c_pva2').innerHTML=msg;$('#s_pvm').textContent='Sin datos en el período'}
 else{const tp=sum(rows,r=>r.p),te=sum(rows,r=>r.e);
  $('#s_pvm').innerHTML=`Total del período: ejecutado ${money(te)} vs presupuesto ${money(tp)} (<b style="color:var(--${te>tp?'red':'green'})">${te>=tp?'+':'−'}${pct(Math.abs(te/tp-1))}</b>) · ${mlist.length} de ${n} meses con presupuesto`;
  groupBars($('#c_pvm'),mlist,mlist.map(m=>sum(rows.filter(r=>r.m==m),r=>r.p)),mlist.map(m=>sum(rows.filter(r=>r.m==m),r=>r.e)));
  const byA={};rows.forEach(r=>{(byA[r.a]=byA[r.a]||{p:0,e:0});byA[r.a].p+=r.p;byA[r.a].e+=r.e});
  hbars($('#c_pva2'),Object.entries(byA).map(([k,v])=>({k,v:v.e,p:v.p,extra:`Presupuesto: ${money(v.p)}<br>Ejecutado: ${money(v.e)}`})).sort((a,b)=>b.p-a.p),{color:C.blue,label:it=>{const d=it.v/it.p-1;return `<span style="color:var(--${d>0?'red':'green'})">${d>=0?'+':'−'}${pct(Math.abs(d))}</span>`}});
 }
 renderInsights(cur,cm,idx,n,cn);
}

function renderInsights(cur,cm,idx,n,cn){
 const mon=idx.map(i=>({m:FL[i],ing:fin[i].ing,mn:fin[i].un/fin[i].ing})),best=mon.reduce((a,b)=>b.ing>a.ing?b:a),bn=mon.reduce((a,b)=>b.mn>a.mn?b:a),wn=mon.reduce((a,b)=>b.mn<a.mn?b:a);
 const ins=[];
 const d=cm?cur.ing/cm.ing-1:null;
 ins.push(['📈','Ingresos del período',`${money(cur.ing)} entre ${lab(FL[idx[0]])} y ${lab(FL[idx[n-1]])} (≈ ${money(cur.ing/n)} al mes)${cm?`; ${d>=0?'+':'−'}${pct(Math.abs(d))} frente al ${cn}`:''}. Mes más alto: ${lab(best.m)} (${money(best.ing)}).`]);
 ins.push(['💰','Rentabilidad',`Margen neto ${pct(cur.mn)} y margen EBITDA ${pct(cur.me)}${cm?` (${(cur.mn>=cm.mn?'+':'−')+dec(Math.abs(cur.mn-cm.mn)*100)} pp en margen neto vs ${cn})`:''}. ${n>1?`Mejor margen neto: ${lab(bn.m)} (${pct(bn.mn)}); más bajo: ${lab(wn.m)} (${pct(wn.mn)}).`:''}`]);
 ins.push(['💸','Costo de personal vs presupuesto',`En ${over100.length} de 10 áreas el costo anual de personal supera el presupuesto 2026 del área (total ${pct(K.costo_anual/K.ppto_total,0)}). Conviene validar si el presupuesto excluye prestaciones.`]);
 ins.push(['⚠️','Cartera con mora',`${money(K.cartera_v)} vencidos; ${money(D.mora['+60'])} llevan más de 60 días sin pagar.`]);
 ins.push(['📦','Quiebres de inventario',`${D.inv_alert.length} de 60 combinaciones producto-bodega están por debajo del stock mínimo, con casos críticos de menos del 5% del mínimo.`]);
 ins.push(['🏗️','Proyectos fuera de plazo',`${vencidos.length} de ${D.pry.length} proyectos ya pasaron su fecha fin planificada sin llegar al 100% de avance.`]);
 ins.push(['🔁','Rotación concentrada',`Producción y Logística explican ${retProd+retLog} de ${K.retiros} retiros (${pct((retProd+retLog)/K.retiros,0)}).`]);
 ins.push(['🧾','Cobertura de los datos de venta',`El detalle de facturas 2026 equivale a ~${pct(cover,0)} de los ingresos 2026 del estado de resultados: el archivo no cubre toda la venta.`]);
 $('#insights').innerHTML=ins.map(i=>`<div class="ins"><i>${i[0]}</i><div><b>${i[1]}</b>${i[2]}</div></div>`).join('');
}

/* controles */
$('#presets').innerHTML=PRE.map(p=>`<button class="ach" data-p="${p[0]}">${p[1]}</button>`).join('');
const mopts=FL.map((m,i)=>`<option value="${i}">${lab(m)}</option>`).join('');$('#p_from').innerHTML=mopts;$('#p_to').innerHTML=mopts;
$('#presets').addEventListener('click',e=>{const b=e.target.closest('.ach');if(!b)return;const p=PRE.find(x=>x[0]==b.dataset.p);P.i0=p[2];P.i1=p[3];renderPan()});
$('#p_from').onchange=e=>{P.i0=+e.target.value;if(P.i0>P.i1)P.i1=P.i0;renderPan()};
$('#p_to').onchange=e=>{P.i1=+e.target.value;if(P.i1<P.i0)P.i0=P.i1;renderPan()};
$('#p_cmp').onchange=e=>{P.cmp=e.target.value;renderPan()};
$('#p_gran').addEventListener('click',e=>{const b=e.target.closest('button');if(b){P.gran=b.dataset.g;renderPan()}});
$('#pk').addEventListener('click',e=>{const c=e.target.closest('[data-m]');if(c){P.metric=c.dataset.m;renderPan()}});
$('#mchips').addEventListener('click',e=>{const c=e.target.closest('[data-m]');if(c){P.metric=c.dataset.m;renderPan()}});
$('#fbar').style.top=document.querySelector('nav').offsetHeight+'px';
renderPan();

/* ---------- ventas ---------- */
stackBars($('#c_vm'),D.ventas_mes.map(x=>x.mes),D.ventas_mes.map(x=>x.u),D.ventas_mes.map(x=>x.v-x.u));
donut($('#c_canal'),D.v_canal.map(x=>({k:x.k,v:x.v})),{fmt:money,center:money(K.ventas26),cl:'venta neta'});
hbars($('#c_cat'),D.v_categoria.map(x=>({k:x.k,v:x.v,extra:'Margen: '+pct(x.u/x.v)})),{color:C.teal});
hbars($('#c_sec'),D.v_sector.map(x=>({k:x.k,v:x.v,extra:'Margen: '+pct(x.u/x.v)})),{color:C.blue});
hbars($('#c_cli'),D.top_cli,{color:C.violet});
$('#t_prod').innerHTML='<table><tr><th>Producto</th><th class="num">Unidades</th><th class="num">Venta</th><th>Margen</th></tr>'+D.v_prod.slice(0,10).map(p=>{const m=p.u/p.v;return `<tr><td>${p.k}</td><td class="num">${nf.format(p.q)}</td><td class="num">${money(p.v)}</td><td><div style="display:flex;gap:8px;align-items:center"><div class="mini" style="flex:1"><div style="width:${m*100/0.55*100/100}%;background:var(--teal)"></div></div><span>${pct(m,0)}</span></div></td></tr>`}).join('')+'</table>';
hbars($('#c_mg'),D.catalogo.slice().sort((a,b)=>b.mg-a.mg).map(x=>({k:x.k,v:x.mg,extra:x.c+' · lista '+money(x.pl)})),{fmt:v=>pct(v,0),color:C.amber,max:.6});

/* ---------- personas ---------- */
const hc=D.areas.slice().sort((a,b)=>b.h-a.h);
$('#s_hc').textContent=`${K.emp} personas, edad promedio ${dec(K.edad,0)} años`;
hbars($('#c_hc'),hc.map(a=>({k:a.a,v:a.h,extra:'Salario prom.: '+money(a.sal)})),{fmt:nf.format,color:C.teal});
hbars($('#c_sede'),dict(D.sede),{fmt:nf.format,color:C.blue});
donut($('#c_con'),dict(D.contrato),{cl:'empleados'});
const pc=['Excelente','Sobresaliente','Cumple','Por mejorar'].map(k=>({k,v:D.perf_cat[k]||0}));
$('#s_perf').textContent=`Calificación promedio ${dec(K.perf,2)} / 5`;
donut($('#c_perf'),pc,{colors:['#16a34a','#0f766e','#d97706','#dc2626'],cl:'evaluados'});
$('#s_ret').textContent=`${K.retiros} salidas; ${D.recontratable['Sí']||0} recontratables`;
hbars($('#c_mot'),dict(D.motivos),{fmt:nf.format,color:C.amber});
hbars($('#c_reta'),dict(D.ret_area),{fmt:nf.format,color:C.red});
$('#t_areas').innerHTML='<table><tr><th>Área</th><th>Gerente</th><th class="num">Personas</th><th class="num">Nómina base/mes</th><th class="num">Costo personal/año</th><th class="num">Presupuesto 2026</th><th>Personal / presup.</th></tr>'+D.areas.map(a=>{const r=a.costo/a.ppto;return `<tr><td><b>${a.a}</b></td><td>${a.g}</td><td class="num">${a.h}</td><td class="num">${money(a.nom)}</td><td class="num">${money(a.costo)}</td><td class="num">${money(a.ppto)}</td><td><div style="display:flex;gap:8px;align-items:center"><div class="mini" style="flex:1"><div style="width:${Math.min(100,r/2*100)}%;background:var(--${r>1?'red':'teal'})"></div></div><span style="${r>1?'color:var(--red);font-weight:600':''}">${pct(r,0)}</span></div></td></tr>`}).join('')+'</table>';

/* ---------- operación y riesgos ---------- */
$('#s_cart').textContent=`Total gestionado: ${money(carteraTot)}`;
donut($('#c_cart'),[{k:'Pagada',v:K.cartera_pag},{k:'Pendiente',v:K.cartera_p},{k:'Vencida',v:K.cartera_v}],{fmt:money,colors:['#16a34a','#d97706','#dc2626'],center:money(carteraTot),cl:'facturado'});
hbars($('#c_mora'),['1-30','31-60','+60'].map(k=>({k:k+' días',v:D.mora[k]||0})),{colors:(it,i)=>[C.amber,'#ea580c',C.red][i]});
donut($('#c_pvs'),['En rango','Sobre ejecución','Sub ejecución'].map(k=>({k,v:D.pvr_estado[k]||0})),{colors:['#16a34a','#dc2626','#2563eb'],cl:'registros'});
$('#s_inv').textContent=`Valor total ${money(K.inv)}`;
hbars($('#c_invc'),dict(D.inv_cat),{color:C.teal});
donut($('#c_invb'),dict(D.inv_bodega),{fmt:money,center:money(K.inv),cl:'inventario'});
hbars($('#c_pva'),D.pvr.map(x=>({k:x.k,v:x.e,extra:`Presupuesto: ${money(x.p)}<br>Desviación: ${pct(x.e/x.p-1)}`})),{color:C.blue,label:it=>{const q=D.pvr.find(z=>z.k==it.k);return pct(q.e/q.p-1)}});
$('#t_inv').innerHTML='<table><tr><th>Producto</th><th>Bodega</th><th class="num">Stock</th><th class="num">Mínimo</th><th>Cobertura</th><th class="num">Rotación/mes</th></tr>'+D.inv_alert.slice().sort((a,b)=>a.s/a.mn-b.s/b.mn).map(x=>{const c=x.s/x.mn;return `<tr><td>${x.p}</td><td>${x.b}</td><td class="num">${nf.format(x.s)}</td><td class="num">${nf.format(x.mn)}</td><td><div style="display:flex;gap:8px;align-items:center"><div class="mini" style="flex:1"><div style="width:${c*100}%;background:var(--${c<.25?'red':'amber'})"></div></div><span>${pct(c,0)}</span></div></td><td class="num">${nf.format(x.rot)}</td></tr>`}).join('')+'</table>';

/* ================= PESTAÑA EMPLEADOS ================= */
const E=D.emp,EV=D.eval,CP=D.caps,AIDX={};D.areas.forEach((a,i)=>AIDX[a.id]=i);
const AREAM={};D.areas.forEach(a=>AREAM[a.id]=a);
const cop=v=>'$'+nf.format(Math.round(v));
const esc=x=>String(x??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;');
const norm=s=>String(s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
const fd=s=>s?s.split('-').reverse().join('/'):'—';
const ini=n=>n.split(' ').filter(Boolean).slice(0,2).map(x=>x[0]).join('').toUpperCase();
const avatar=e=>`<span class="av" style="background:${PAL[AIDX[e.a]%PAL.length]}">${ini(e.n)}</span>`;
const SORTS={id:e=>e.id,nombre:e=>e.n,cargo:e=>e.c,area:e=>e.ar,sede:e=>e.sd,contrato:e=>e.ct,salario:e=>e.s,estado:e=>e.es};
const st={q:'',area:'',sede:'',estado:'',con:'',sort:'nombre',dir:1,limit:40};
const opts=(id,label,vals)=>{$(id).innerHTML=`<option value="">${label}</option>`+vals.map(v=>`<option>${esc(v)}</option>`).join('')};
opts('#f_area','Todas las áreas',D.areas.map(a=>a.a));
opts('#f_sede','Todas las sedes',[...new Set(E.map(e=>e.sd))].sort());
opts('#f_estado','Todos los estados',[...new Set(E.map(e=>e.es))].sort());
opts('#f_con','Todos los contratos',[...new Set(E.map(e=>e.ct))].sort());
const match=(e,skipArea)=>(!st.q||norm(e.n+' '+e.c+' '+e.id).includes(norm(st.q)))&&(skipArea||!st.area||e.ar==st.area)&&(!st.sede||e.sd==st.sede)&&(!st.estado||e.es==st.estado)&&(!st.con||e.ct==st.con);
function renderEmp(){
 const base=E.filter(e=>match(e,true)),rows=E.filter(e=>match(e)).sort((a,b)=>{const f=SORTS[st.sort],x=f(a),y=f(b);return (typeof x=='number'?x-y:String(x).localeCompare(String(y),'es'))*st.dir});
 $('#achips').innerHTML=`<button class="ach ${st.area?'':'on'}" data-a="">Todas<b>${base.length}</b></button>`+D.areas.map(a=>`<button class="ach ${st.area==a.a?'on':''}" data-a="${esc(a.a)}">${a.a}<b>${base.filter(e=>e.ar==a.a).length}</b></button>`).join('');
 const n=rows.length;
 $('#sumbar').innerHTML=n?`<span><b>${nf.format(n)}</b> personas</span><span>Nómina base: <b>${money(sum(rows,e=>e.s))}</b>/mes</span><span>Salario promedio: <b>${cop(sum(rows,e=>e.s)/n)}</b></span><span>Antigüedad prom.: <b>${dec(sum(rows,e=>e.an)/n)}</b> años</span><span>Edad prom.: <b>${dec(sum(rows,e=>e.ag)/n,0)}</b></span>`:'<span>Sin resultados con esos filtros.</span>';
 const H=[['id','Código'],['nombre','Empleado'],['cargo','Cargo'],['area','Área'],['sede','Sede'],['contrato','Contrato'],['salario','Salario base'],['estado','Estado']];
 $('#t_emp').innerHTML='<thead><tr>'+H.map(([k,l])=>`<th class="s ${k=='salario'?'num':''}" data-s="${k}">${l}${st.sort==k?(st.dir>0?' ▲':' ▼'):''}</th>`).join('')+'</tr></thead><tbody>'+rows.slice(0,st.limit).map(e=>`<tr data-id="${e.id}"><td>${e.id}</td><td><div style="display:flex;align-items:center">${avatar(e)}<b>${esc(e.n)}</b></div></td><td>${esc(e.c)}</td><td>${esc(e.ar)}</td><td>${esc(e.sd)}</td><td>${esc(e.ct)}</td><td class="num">${cop(e.s)}</td><td><span class="pill ${e.es}">${e.es}</span></td></tr>`).join('')+'</tbody>';
 const more=$('#f_more');more.style.display=n>st.limit?'block':'none';more.textContent=`Mostrar más (${Math.min(40,n-st.limit)} de ${n-st.limit} restantes)`;
}
const upd=()=>{st.limit=40;renderEmp()};
$('#f_q').addEventListener('input',e=>{st.q=e.target.value;upd()});
[['#f_area','area'],['#f_sede','sede'],['#f_estado','estado'],['#f_con','con']].forEach(([id,k])=>$(id).addEventListener('change',e=>{st[k]=e.target.value;upd()}));
$('#f_clear').onclick=()=>{Object.assign(st,{q:'',area:'',sede:'',estado:'',con:''});$('#f_q').value='';['#f_area','#f_sede','#f_estado','#f_con'].forEach(i=>$(i).value='');upd()};
$('#f_more').onclick=()=>{st.limit+=40;renderEmp()};
$('#achips').addEventListener('click',ev=>{const b=ev.target.closest('.ach');if(!b)return;st.area=b.dataset.a;$('#f_area').value=st.area;upd()});
$('#t_emp').addEventListener('click',ev=>{const th=ev.target.closest('th.s');if(th){const k=th.dataset.s;st.dir=st.sort==k?-st.dir:1;st.sort=k;renderEmp();return}
 const tr=ev.target.closest('tbody tr');if(tr)openEmp(+tr.dataset.id)});

/* ---------- expediente ---------- */
const dr=document.createElement('div');dr.id='drawer';const ov=document.createElement('div');ov.id='ovl';document.body.append(ov,dr);
const closeEmp=()=>{dr.classList.remove('open');ov.style.display='none'};
ov.onclick=closeEmp;document.addEventListener('keydown',e=>{if(e.key=='Escape')closeEmp()});
const scoreRow=(l,v)=>`<div>${l}</div><div class="mini" style="height:10px"><div style="width:${v/5*100}%;background:var(--${v>=4?'teal':v>=3?'amber':'red'})"></div></div><b>${dec(v)}</b>`;
const kvs=a=>'<div class="kv">'+a.map(([k,v])=>`<div><span>${k}</span><b>${v}</b></div>`).join('')+'</div>';
function openEmp(id){
 const e=E.find(x=>x.id==id),ar=AREAM[e.a],ev=EV[id],cp=CP[id]||[],team=E.filter(x=>x.a==e.a),peers=E.filter(x=>x.c==e.c&&x.a==e.a);
 const avgA=sum(team,x=>x.s)/team.length,sal=peers.map(x=>x.s),mn=Math.min(...sal),mx=Math.max(...sal),avgC=sum(sal)/sal.length;
 const pos=mx>mn?(e.s-mn)/(mx-mn)*100:50,avgPos=mx>mn?(avgC-mn)/(mx-mn)*100:50;
 const dif=(v,b)=>`<span style="color:var(--${v>=b?'green':'red'});font-weight:600">${v>=b?'+':''}${pct(v/b-1)}</span>`;
 const horas=sum(cp,c=>c.h),inv=sum(cp,c=>c.co);
 dr.innerHTML=`<div class="dh"><div class="dx"><button onclick="window.print()">Imprimir / PDF</button><button onclick="closeEmp()">✕ Cerrar</button></div>
 <div style="display:flex;align-items:center"><span class="av" style="background:${PAL[AIDX[e.a]%PAL.length]}">${ini(e.n)}</span><div><h3>${esc(e.n)}</h3><p>${esc(e.c)} · ${esc(e.ar)}</p><p style="margin-top:6px"><span class="pill ${e.es}" style="background:rgba(255,255,255,.22)">${e.es}</span> &nbsp;Código ${e.id}</p></div></div></div>
 <div class="db">
 <div class="card"><h4>Ubicación en la organización</h4>${kvs([['Área',esc(e.ar)],['Jefe del área / gerente',esc(ar.g)],['Sede',esc(e.sd)],['Compañeros en el área',`${team.length-1}`]])}<div style="margin-top:10px"><button class="morebtn" style="margin:0;padding:5px 12px;font-size:12px" onclick="verEquipo('${esc(e.ar)}')">Ver todo el equipo de ${esc(e.ar)}</button></div></div>
 <div class="card"><h4>Datos personales</h4>${kvs([['Edad',e.ag+' años'],['Fecha de nacimiento',fd(e.nac)],['Género',e.g=='F'?'Femenino':'Masculino'],['Ciudad de residencia',esc(e.ci)],['Nivel educativo',esc(e.ed)]])}</div>
 <div class="card"><h4>Vinculación</h4>${kvs([['Fecha de ingreso',fd(e.ing)],['Antigüedad',dec(e.an)+' años'],['Tipo de contrato',esc(e.ct)],['EPS',esc(e.eps)],['Fondo de pensión',esc(e.fp)]])}</div>
 <div class="card"><h4>Compensación</h4>${kvs([['Salario base',`<span style="font-size:17px">${cop(e.s)}</span>`],['Costo mensual para la empresa',cop(e.cm)],['vs. promedio del área',dif(e.s,avgA)],['vs. promedio del cargo',peers.length>1?dif(e.s,avgC):'—']])}
  ${peers.length>1?`<div class="hint" style="margin-top:12px">Rango salarial del cargo «${esc(e.c)}» en el área (${peers.length} personas): ${cop(mn)} – ${cop(mx)}</div><div class="rng"><u style="left:${avgPos}%" title="Promedio"></u><i style="left:${pos}%"></i></div><div class="hint">● esta persona · <span style="color:var(--amber)">|</span> promedio del cargo</div>`:'<div class="hint" style="margin-top:10px">Única persona con este cargo en el área.</div>'}</div>
 <div class="card"><h4>Evaluación de desempeño ${ev?ev.y:'2025'}</h4>${ev?`<div style="display:flex;gap:10px;align-items:center;margin-bottom:10px"><span style="font-size:28px;font-weight:700">${dec(ev.f,2)}</span><span class="hint">/ 5</span><span class="pill k-${ev.k.split(' ')[0]}">${ev.k}</span><span class="hint" style="margin-left:auto">Potencial: <b style="color:var(--ink)">${ev.p}</b></span></div><div class="sc">${scoreRow('Cumplimiento de objetivos',ev.o)}${scoreRow('Competencias',ev.c)}${scoreRow('Trabajo en equipo',ev.t)}</div>`:'<div class="hint">Sin evaluación registrada (posible ingreso posterior a la evaluación).</div>'}</div>
 <div class="card"><h4>Capacitaciones 2026</h4>${cp.length?`<div class="hint" style="margin-bottom:6px">${cp.length} cursos · ${nf.format(horas)} horas · inversión ${money(inv)}</div><table><tr><th>Curso</th><th>Fecha</th><th class="num">Horas</th><th>Estado</th><th class="num">Satisf.</th></tr>${cp.map(c=>`<tr><td>${esc(c.cu)}</td><td>${fd(c.f)}</td><td class="num">${c.h}</td><td>${esc(c.es)}</td><td class="num">${c.sa==null?'—':dec(c.sa)}</td></tr>`).join('')}</table>`:'<div class="hint">Sin capacitaciones registradas en 2026.</div>'}</div>
 </div>`;
 dr.scrollTop=0;ov.style.display='block';requestAnimationFrame(()=>dr.classList.add('open'));
}
function verEquipo(a){closeEmp();Object.assign(st,{q:'',area:a,sede:'',estado:'',con:''});$('#f_q').value='';$('#f_area').value=a;['#f_sede','#f_estado','#f_con'].forEach(i=>$(i).value='');upd();window.scrollTo(0,0)}

/* ================= PESTAÑA PROYECTOS ================= */
const PT=new Date('2026-12-01T00:00:00'),DAY=864e5;
const UC={'Crítico':'#dc2626','Alto':'#ea580c','Medio':'#ca8a04','Bajo':'#16a34a'},ULV=['Crítico','Alto','Medio','Bajo'];
const fshort=s=>{const [y,m,d]=s.split('-');return `${d}/${m}/${y.slice(2)}`};
function pryCalc(p){
 const s=new Date(p.ini+'T00:00:00'),e=new Date(p.fin+'T00:00:00');
 const tot=Math.round((e-s)/DAY),el=Math.round((PT-s)/DAY),dte=Math.round((e-PT)/DAY);
 const exp=Math.min(1,Math.max(0,el/tot)),gap=p.av-exp,rem=1-p.av,gp=p.g/p.p,ratio=p.av>0?gp/p.av:null;
 let pts=0;const why=[];const add=(n,t,ty)=>{pts+=n;why.push({n,t,ty})};
 if(dte<0){const d=-dte;
  add(2,`El plazo planificado venció hace ${d} días y el proyecto sigue abierto (${pct(p.av,0)} de avance)`,'bad');
  if(d>60)add(1,'Más de 60 días de atraso','bad');
  if(d>120)add(1,'Más de 120 días de atraso','bad');
  if(rem>.5)add(2,`Falta por entregar más de la mitad del alcance (${pct(rem,0)})`,'bad');
  else if(rem>.3)add(1,`Falta por entregar el ${pct(rem,0)} del alcance`,'warn');
 }else{
  const t=`${pct(p.av,0)} real vs ${pct(exp,0)} esperado`;
  if(gap<-.5)add(3,`Avance muy por debajo del cronograma (${t})`,'bad');
  else if(gap<-.25)add(2,`Avance por debajo del cronograma (${t})`,'bad');
  else if(gap<-.1)add(1,`Avance algo rezagado frente al cronograma (${t})`,'warn');
  else add(0,gap>=.1?`Avance adelantado respecto al cronograma (${t})`:`Avance en línea con el cronograma (${t})`,'ok');
  if(dte<=45&&rem>.3)add(2,`Faltan solo ${dte} días para el cierre y resta el ${pct(rem,0)} del alcance`,'bad');
 }
 const gt=`${pct(gp,0)} del presupuesto gastado para ${pct(p.av,0)} de avance`;
 if(ratio>1.10)add(2,`Gasta más rápido de lo que avanza: ${gt}`,'bad');
 else if(ratio>1.03)add(1,`Gasto ligeramente por encima del avance: ${gt}`,'warn');
 else add(0,`Gasto en línea con el avance: ${gt}`,'ok');
 const lv=pts>=6?'Crítico':pts>=4?'Alto':pts>=2?'Medio':'Bajo';
 return {...p,sem:p.s,s,e,tot,el,dte,exp,gap,rem,gp,ratio,pts,why,lv,eac:p.av>0?p.g/p.av:null,col:UC[lv]};
}
const PR=D.pry.map(pryCalc);
const PS={u:'',area:'',sort:'urg',view:'cards'};
const SORTP={urg:(a,b)=>b.pts-a.pts||b.p-a.p,pres:(a,b)=>b.p-a.p,av:(a,b)=>a.av-b.av,fin:(a,b)=>a.e-b.e};
const dueTxt=p=>p.dte<0?`<span style="color:var(--red);font-weight:600">vencido hace ${-p.dte} d</span>`:p.dte==0?'vence hoy':`faltan ${p.dte} d`;
const pryAreas=[...new Set(PR.map(p=>p.a))];
$('#pry_area').innerHTML='<option value="">Todas las áreas</option>'+pryAreas.map(a=>`<option value="${a}">${esc(AREA[a]||a)}</option>`).join('');

const crit=PR.filter(p=>p.lv=='Crítico'||p.lv=='Alto'),exposed=sum(crit,p=>p.p*(1-p.av)),eacSum=sum(PR.filter(p=>p.eac),p=>p.eac),dEac=eacSum-K.pry;
$('#pry_k').innerHTML=
 kpi('Portafolio',`${PR.length} proyectos`,`Presupuesto ${money(K.pry)} · gastado ${money(K.pry_gasto)} (${pct(K.pry_gasto/K.pry,0)})`)+
 kpi('Urgencia crítica o alta',`${crit.length} de ${PR.length}`,`${PR.filter(p=>p.lv=='Crítico').length} críticos · ${PR.filter(p=>p.lv=='Alto').length} altos`,'bad')+
 kpi('Plazo vencido',`${PR.filter(p=>p.dte<0).length} de ${PR.length}`,`Ya pasó su fecha fin planificada (corte ${D.corte})`,'warn')+
 kpi('Trabajo pendiente en riesgo',money(exposed),'Presupuesto × alcance por entregar, en proyectos críticos y altos','warn')+
 kpi('Costo proyectado al cierre',money(eacSum),`${dEac>=0?'+':'−'}${money(Math.abs(dEac))} vs presupuesto (proyección lineal)`,dEac>0?'bad':'');

function renderPry(){
 const base=PR.filter(p=>!PS.area||p.a==PS.area);
 $('#pry_chips').innerHTML=`<button class="ach ${PS.u?'':'on'}" data-u="">Todos<b>${base.length}</b></button>`+ULV.map(l=>`<button class="ach ${PS.u==l?'on':''}" data-u="${l}" ${PS.u==l?`style="background:${UC[l]};border-color:${UC[l]}"`:''}><span class="dot" style="background:${UC[l]}"></span>${l}<b>${base.filter(p=>p.lv==l).length}</b></button>`).join('');
 document.querySelectorAll('#pry_view button').forEach(b=>b.classList.toggle('on',b.dataset.v==PS.view));
 const L=PR.filter(p=>(!PS.u||p.lv==PS.u)&&(!PS.area||p.a==PS.area)).sort(SORTP[PS.sort]);
 $('#pry_cards').hidden=PS.view!='cards';$('#pry_gantt').hidden=PS.view!='gantt';$('#pry_diag').hidden=PS.view!='diag';$('#pry_fl').hidden=PS.view=='diag';
 $('#pry_hint').innerHTML=PS.view=='diag'?'Cruce de los proyectos con los datos de personal, presupuesto operativo y finanzas de cada área. Abre una ficha para ver el historial de un proyecto.':(PS.view=='cards'?'Haz clic en un proyecto para abrir su ficha. La <b style="color:var(--ink)">marca negra</b> en la barra es el avance que se esperaría según el cronograma.':'Haz clic en una fila para abrir la ficha del proyecto.')+` Mostrando ${L.length} de ${PR.length}.`;
 $('#pry_cards').innerHTML=L.length?L.map(p=>`<button class="pc" style="--uc:${p.col}" data-id="${p.id}">
  <div class="top"><span class="ucode">${p.lv.toUpperCase()}</span><span class="hint">${p.id}</span></div>
  <div class="nm">${esc(p.n)}</div><div class="meta">${esc(AREA[p.a]||p.a)} · ${esc(p.r)}</div>
  <div class="pl"><span>Avance <b>${pct(p.av,0)}</b></span><span>esperado ${pct(p.exp,0)}</span></div>
  <div class="pbar"><i style="width:${p.av*100}%"></i><b style="left:${p.exp*100}%"></b></div>
  <div class="pf"><div>Fin planificado<b>${fshort(p.fin)}</b>${dueTxt(p)}</div><div>Presupuesto<b>${money(p.p)}</b>gastado ${pct(p.gp,0)}</div></div></button>`).join(''):'<div class="warnbox" style="grid-column:1/-1">Ningún proyecto coincide con esos filtros.</div>';
 /* cronograma */
 const gS=new Date(Math.min(...PR.map(p=>+p.s))),gE=new Date(Math.max(...PR.map(p=>+p.e))),gm0=gS.getFullYear()*12+gS.getMonth(),gm1=gE.getFullYear()*12+gE.getMonth()+1,gN=gm1-gm0;
 const gx=d=>{const m=d.getFullYear()*12+d.getMonth(),dim=new Date(d.getFullYear(),d.getMonth()+1,0).getDate();return ((m-gm0)+(d.getDate()-1)/dim)/gN*100};
 let h=`<div class="gh" style="--n:${gN}"><div></div><div class="gm" style="--n:${gN}">`+Array.from({length:gN},(_,i)=>{const m=gm0+i;return `<span>${MES[m%12]}${(m%12==0||i==0)?' '+String(Math.floor(m/12)).slice(2):''}</span>`}).join('')+`<div class="gtl" style="left:${gx(PT)}%">Hoy</div></div></div>`;
 h+=L.map(p=>`<div class="gr" data-id="${p.id}" style="--n:${gN}"><div class="gl"><b><span class="dot" style="background:${p.col}"></span>${esc(p.n)}</b><small>${p.lv} · ${pct(p.av,0)} · ${esc(AREA[p.a]||p.a)}</small></div><div class="gtk" style="--n:${gN}">
  <div class="gb" style="left:${gx(p.s)}%;width:${gx(p.e)-gx(p.s)}%;--uc:${p.col}" data-tip="<b>${esc(p.n)}</b><br>${fshort(p.ini)} → ${fshort(p.fin)}<br>Avance ${pct(p.av,0)} (esperado ${pct(p.exp,0)})"><i style="width:${p.av*100}%"></i></div>
  ${p.dte<0?`<div class="gd" style="left:${gx(p.e)}%;width:${gx(PT)-gx(p.e)}%" data-tip="Atraso: ${-p.dte} días"></div>`:''}<div class="gtoday" style="left:${gx(PT)}%"></div></div></div>`).join('');
 $('#gt_in').innerHTML=L.length?h:'<div class="warnbox">Ningún proyecto coincide con esos filtros.</div>';
}
$('#pry_chips').addEventListener('click',e=>{const b=e.target.closest('.ach');if(b){PS.u=b.dataset.u;renderPry()}});
$('#pry_area').onchange=e=>{PS.area=e.target.value;renderPry()};
$('#pry_sort').onchange=e=>{PS.sort=e.target.value;renderPry()};
$('#pry_view').addEventListener('click',e=>{const b=e.target.closest('button');if(b){PS.view=b.dataset.v;renderPry();if(PS.view=='diag')renderDiag()}});
const pryClick=e=>{const c=e.target.closest('[data-id]');if(c)openPry(c.dataset.id)};
$('#pry_cards').addEventListener('click',pryClick);$('#gt_in').addEventListener('click',pryClick);

/* ---------- cruce con el área: personal, presupuesto operativo, capacitación ---------- */
const mean=a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:null;
const sdv=a=>{if(a.length<2)return 0;const m=mean(a);return Math.sqrt(a.reduce((s,x)=>s+(x-m)**2,0)/(a.length-1))};
const cohen=(a,b)=>{const n1=a.length,n2=b.length;if(n1<2||n2<2)return 0;const sp=Math.sqrt(((n1-1)*sdv(a)**2+(n2-1)*sdv(b)**2)/(n1+n2-2));return sp?(mean(a)-mean(b))/sp:0};
const KEYROLE=/supervisor|coordinador|líder|ingeniero|senior|director|jefe|gerente/i,PTISO='2026-12-01';
function areaBase(aid){
 const ar=AREAM[aid],team=E.filter(e=>e.a==aid),hc=team.length,evs=team.map(e=>EV[e.id]).filter(Boolean),ret=D.ret.filter(r=>r.a==aid),pv=D.pvr_am.filter(r=>r.a==ar.a),caps=team.flatMap(e=>CP[e.id]||[]);
 return {hc,retN:ret.length,retPct:ret.length/hc,perf:mean(evs.map(x=>x.f)),mej:evs.filter(x=>x.k=='Por mejorar').length/(evs.length||1),over:pv.filter(r=>r.st=='Sobre ejecución').length/(pv.length||1),overN:pv.filter(r=>r.st=='Sobre ejecución').length,nm:pv.length,capH:sum(caps,c=>c.h)/hc,temp:team.filter(e=>e.ct!='Indefinido').length/hc,ant:mean(team.map(e=>e.an)),load:sum(PR.filter(p=>p.a==aid),p=>p.p)/ar.ppto};
}
const ABASE={};D.areas.forEach(a=>ABASE[a.id]=areaBase(a.id));
const BAVG={};Object.keys(ABASE.A01).forEach(k=>BAVG[k]=mean(D.areas.map(a=>ABASE[a.id][k])));
function pryCtx(p){
 const aid=p.a,ar=AREAM[aid],hc=ABASE[aid].hc,b=ABASE[aid],m0=p.ini.slice(0,7);
 const ret=D.ret.filter(r=>r.a==aid&&r.f>=p.ini&&r.f<=PTISO).sort((x,y)=>x.f<y.f?-1:1),pv=D.pvr_am.filter(r=>r.a==ar.a&&r.m>=m0);
 return {hc,ret,retPct:ret.length/hc,keyRet:ret.filter(r=>KEYROLE.test(r.c)).length,pv,over:pv.filter(r=>r.st=='Sobre ejecución').length,nm:pv.length,devAvg:pv.length?mean(pv.map(r=>r.dv)):null,others:PR.filter(q=>q.a==aid&&q.id!=p.id),b,load:b.load,ppeh:p.p/hc/1e6};
}
const CT={};PR.forEach(p=>CT[p.id]=pryCtx(p));
const FAC=[
 {k:'dur',n:'Duración planificada',f:(p,c)=>p.tot,fmt:v=>nf.format(Math.round(v))+' días'},
 {k:'bud',n:'Presupuesto del proyecto',f:p=>p.p,fmt:v=>money(v)},
 {k:'ppeh',n:'Presupuesto del proyecto por persona del área',f:(p,c)=>c.ppeh,fmt:v=>'$'+dec(v,0)+' M'},
 {k:'load',n:'Carga: proyectos / presupuesto anual del área',f:(p,c)=>c.load*100,fmt:v=>dec(v,0)+'%'},
 {k:'conc',n:'Otros proyectos en la misma área',f:(p,c)=>c.others.length,fmt:v=>dec(v,1)},
 {k:'ret',n:'Retiros del área desde el inicio del proyecto (% del equipo)',f:(p,c)=>c.retPct*100,fmt:v=>dec(v,1)+'%'},
 {k:'perf',n:'Desempeño promedio del equipo (1–5)',f:(p,c)=>c.b.perf,fmt:v=>dec(v,2)},
 {k:'mej',n:'Equipo con desempeño «Por mejorar»',f:(p,c)=>c.b.mej*100,fmt:v=>dec(v,1)+'%'},
 {k:'over',n:'Meses con sobre-ejecución del presupuesto operativo',f:(p,c)=>c.nm?c.over/c.nm*100:0,fmt:v=>dec(v,0)+'%'},
 {k:'cap',n:'Capacitación 2026 (horas por persona)',f:(p,c)=>c.b.capH,fmt:v=>dec(v,1)+' h'},
 {k:'temp',n:'Contratos no indefinidos en el área',f:(p,c)=>c.b.temp*100,fmt:v=>dec(v,0)+'%'},
 {k:'ant',n:'Antigüedad promedio del equipo (años)',f:(p,c)=>c.b.ant,fmt:v=>dec(v,1)},
 {k:'hc',n:'Tamaño del equipo del área (personas)',f:(p,c)=>c.hc,fmt:v=>dec(v,0)}];
const GA=PR.filter(p=>p.lv=='Crítico'||p.lv=='Alto'),GB=PR.filter(p=>p.lv=='Medio'||p.lv=='Bajo');
const DIAG=FAC.map(F=>{const va=GA.map(p=>F.f(p,CT[p.id])),vb=GB.map(p=>F.f(p,CT[p.id])),d=cohen(va,vb);return {...F,ma:mean(va),mb:mean(vb),d,str:Math.abs(d)>=.8?'Fuerte':Math.abs(d)>=.5?'Moderada':'Débil'}}).sort((a,b)=>Math.abs(b.d)-Math.abs(a.d));
const STRC={Fuerte:'var(--teal)',Moderada:'var(--amber)',Débil:'var(--mut)'};

function scatterPry(){
 const W=620,H=340,l=56,r=18,t=16,b=44,iw=W-l-r,ih=H-t-b,xs=PR.map(p=>p.tot),x0=Math.floor(Math.min(...xs)/50)*50-25,x1=Math.ceil(Math.max(...xs)/50)*50+25,ys=PR.map(p=>p.gap*100),y0=Math.floor(Math.min(...ys,-10)/20)*20,y1=Math.ceil(Math.max(...ys,10)/20)*20;
 const X=v=>l+(v-x0)/(x1-x0)*iw,Y=v=>t+ih-(v-y0)/(y1-y0)*ih;let s=`<svg viewBox="0 0 ${W} ${H}">`;
 for(let v=y0;v<=y1;v+=20)s+=`<line x1="${l}" x2="${W-r}" y1="${Y(v)}" y2="${Y(v)}" stroke="${v==0?'var(--mut)':'var(--grid)'}" ${v==0?'stroke-dasharray="5 4"':''}/><text x="${l-6}" y="${Y(v)+4}" text-anchor="end">${v>0?'+':''}${v}</text>`;
 for(let v=Math.ceil(x0/50)*50;v<=x1;v+=50)s+=`<line x1="${X(v)}" x2="${X(v)}" y1="${t}" y2="${t+ih}" stroke="var(--grid)"/><text x="${X(v)}" y="${H-24}" text-anchor="middle">${v}</text>`;
 s+=`<text x="${l+iw/2}" y="${H-6}" text-anchor="middle">Duración planificada (días)</text><text transform="translate(13 ${t+ih/2}) rotate(-90)" text-anchor="middle">Avance real − esperado (pts)</text>`;
 s+=`<text x="${W-r-4}" y="${Y(0)-6}" text-anchor="end" style="fill:var(--green)">adelantado ▲</text><text x="${W-r-4}" y="${Y(0)+14}" text-anchor="end" style="fill:var(--red)">rezagado ▼</text>`;
 PR.slice().sort((a,b)=>b.p-a.p).forEach(p=>{const rr=7+Math.sqrt(p.p/1e9)*9;s+=`<g style="cursor:pointer" onclick="openPry('${p.id}')" data-tip="<b>${q(p.n)}</b><br>${p.lv} · plan de ${p.tot} días<br>Brecha de avance: ${dec(p.gap*100,0)} pts<br>Presupuesto: ${money(p.p)}"><circle cx="${X(p.tot)}" cy="${Y(p.gap*100)}" r="${rr}" fill="${p.col}" fill-opacity=".78" stroke="var(--card)" stroke-width="2"/><text x="${X(p.tot)}" y="${Y(p.gap*100)-rr-4}" text-anchor="middle" style="fill:var(--ink);font-size:10px;font-weight:600">${p.id.slice(4)}</text></g>`});
 return s+'</svg>';
}
function renderDiag(){
 const maxA=Math.max(...GA.map(p=>p.tot)),minB=Math.min(...PR.filter(p=>p.lv=='Bajo').map(p=>p.tot)),top=DIAG[0],mod=DIAG.filter(d=>d.str!='Débil'&&d!==top),weak=DIAG.filter(d=>d.str=='Débil');
 const long=PR.filter(p=>p.tot>maxA).length,hit=GA.filter(p=>p.dte<0).length;
 const finds=[
  ['⏱️','El plazo planificado es el factor que más separa a los proyectos',`Los ${GA.length} proyectos críticos o altos se planificaron a ${nf.format(maxA)} días o menos (~${dec(maxA/30.4,0)} meses); los de urgencia baja, a ${nf.format(minB)} días o más. ${hit} de los ${GA.length} ya vencieron. ${PR.filter(p=>p.tot<=maxA&&p.lv=='Medio').map(p=>p.n).join(', ')?`Excepción parcial: ${PR.filter(p=>p.tot<=maxA&&(p.lv=='Medio'||p.lv=='Bajo')).map(p=>p.n+' ('+p.tot+' d, '+pct(p.av,0)+' de avance)').join(', ')}.`:''}`],
  ['👥',mod.length?'Diferencias de promedio (tomar con cautela)':'El personal del área casi no distingue a unos proyectos de otros',mod.length?mod.map(d=>`${d.n}: ${d.fmt(d.ma)} en críticos/altos vs ${d.fmt(d.mb)} en medios/bajos`).join(' · ')+'. Con grupos de 7 y 5 proyectos, un solo proyecto grande o una sola área mueve el promedio: por ejemplo, comparando proyecto a proyecto, el presupuesto no guarda relación con el avance.':`Rotación, desempeño, capacitación, tipo de contrato y ejecución presupuestal del área tienen valores muy parecidos entre proyectos críticos y sanos.`],
  ['📉',`Sin diferencia notable (${weak.length} factores)`,weak.slice(0,6).map(d=>d.n).join(' · ')+(weak.length>6?' · …':'')],
  ['🔎','Qué no se puede concluir',`El archivo no registra qué personas trabajan en cada proyecto ni horas o costos por persona: el cruce es con el área responsable, y se repite cuando un área tiene dos proyectos. Con 12 proyectos, estas son pistas para investigar, no causas probadas.`]];
 $('#pry_diag').innerHTML=`<div class="card"><h3>Hallazgos del cruce</h3><div class="sub">Proyectos críticos/altos (${GA.length}) vs medios/bajos (${GB.length}), con datos de finanzas, personal y presupuesto de sus áreas</div><div class="insights" style="grid-template-columns:repeat(auto-fit,minmax(300px,1fr))">${finds.map(i=>`<div class="ins"><i>${i[0]}</i><div><b>${i[1]}</b>${i[2]}</div></div>`).join('')}</div></div>
 <div class="grid g2" style="margin-top:14px"><div class="card"><h3>Plazo planificado vs brecha de avance</h3><div class="sub">Cada burbuja es un proyecto (tamaño = presupuesto, color = urgencia). Haz clic para abrir su ficha.</div>${scatterPry()}</div>
 <div class="card"><h3>¿Qué factores se asocian al estado?</h3><div class="sub">Promedios por grupo y fuerza de la diferencia (d de Cohen: ≥0,8 fuerte · ≥0,5 moderada)</div><div class="wrap"><table><tr><th>Factor</th><th class="num">Crít./Altos</th><th class="num">Med./Bajos</th><th>Señal</th></tr>${DIAG.map(d=>`<tr><td>${d.n}</td><td class="num">${d.fmt(d.ma)}</td><td class="num">${d.fmt(d.mb)}</td><td><span class="pill" style="background:${STRC[d.str]}">${d.str}</span></td></tr>`).join('')}</table></div></div></div>
 <div class="card" style="margin-top:14px"><h3>Áreas y sus proyectos</h3><div class="sub">Contexto de personal y presupuesto operativo de cada área responsable</div><div class="wrap"><table><tr><th>Área</th><th>Proyectos</th><th class="num">Personas</th><th class="num">Retiros 2025–26</th><th class="num">Desempeño</th><th class="num">Meses sobre presupuesto</th><th class="num">Carga proyectos</th></tr>${D.areas.map(a=>{const b=ABASE[a.id],ps=PR.filter(p=>p.a==a.id);return `<tr><td><b>${a.a}</b></td><td><div class="presets">${ps.length?ps.map(p=>`<button class="ach" onclick="openPry('${p.id}')"><span class="dot" style="background:${p.col}"></span>${esc(p.n)}</button>`).join(''):'<span class="hint">Sin proyectos</span>'}</div></td><td class="num">${b.hc}</td><td class="num">${b.retN} (${pct(b.retPct,0)})</td><td class="num">${dec(b.perf,2)}</td><td class="num">${b.overN} de ${b.nm}</td><td class="num">${pct(b.load,0)}</td></tr>`}).join('')}</table></div></div>`;
}

/* ---------- historial del proyecto y su área ---------- */
function histChart(p,c){
 const aid=p.a,ar=AREAM[aid],team=E.filter(e=>e.a==aid),s=new Date(p.ini+'T00:00:00'),endD=new Date(Math.max(+p.e,+PT));
 const m0=s.getFullYear()*12+s.getMonth(),N=endD.getFullYear()*12+endD.getMonth()+1-m0;
 const gx=d=>{const m=d.getFullYear()*12+d.getMonth(),dim=new Date(d.getFullYear(),d.getMonth()+1,0).getDate();return ((m-m0)+(d.getDate()-1)/dim)/N*100};
 const key=i=>{const m=m0+i;return Math.floor(m/12)+'-'+String(m%12+1).padStart(2,'0')};
 const today=`<div class="gtoday" style="left:${gx(PT)}%"></div>`;
 let h=`<div class="hist" style="--n:${N}"><div class="hr"><div></div><div class="gm" style="--n:${N}">`+Array.from({length:N},(_,i)=>{const m=m0+i;return `<span>${MES[m%12]}</span>`}).join('')+'</div></div>';
 h+=`<div class="hr"><div class="hl"><b>Proyecto</b></div><div class="ht"><div class="gb" style="left:${gx(p.s)}%;width:${gx(p.e)-gx(p.s)}%;--uc:${p.col};top:5px" data-tip="Plan: ${fshort(p.ini)} → ${fshort(p.fin)}<br>Avance ${pct(p.av,0)}"><i style="width:${p.av*100}%"></i></div>${p.dte<0?`<div class="gd" style="left:${gx(p.e)}%;width:${gx(PT)-gx(p.e)}%;top:9px" data-tip="Atraso: ${-p.dte} días"></div>`:''}${today}</div></div>`;
 h+=`<div class="hr"><div class="hl"><b>Retiros</b><br>del área</div><div class="ht">${c.ret.map(r=>`<div class="rd ${KEYROLE.test(r.c)?'key':''}" style="left:${gx(new Date(r.f+'T00:00:00'))}%" data-tip="<b>${q(r.c)}</b><br>${fshort(r.f)} · ${q(r.m)}<br>Recontratable: ${r.rc}"></div>`).join('')}${today}</div></div>`;
 h+=`<div class="hr"><div class="hl"><b>Presupuesto</b><br>operativo del área</div><div class="ht">${Array.from({length:N},(_,i)=>{const r=D.pvr_am.find(x=>x.a==ar.a&&x.m==key(i));if(!r)return'';const col=r.st=='Sobre ejecución'?'var(--red)':r.st=='Sub ejecución'?'var(--blue)':'var(--green)';return `<div class="hc" style="left:${i/N*100}%;width:${100/N}%;background:${col}" data-tip="${lab(r.m)}: ${r.st}<br>${(r.dv>=0?'+':'−')+pct(Math.abs(r.dv))} vs presupuesto"></div>`}).join('')}${today}</div></div>`;
 const hrs={};team.forEach(e=>(CP[e.id]||[]).forEach(x=>{const k=x.f.slice(0,7);hrs[k]=(hrs[k]||0)+x.h}));const hm=Math.max(...Object.values(hrs),1);
 h+=`<div class="hr"><div class="hl"><b>Capacitación</b><br>horas del área</div><div class="ht">${Array.from({length:N},(_,i)=>{const v=hrs[key(i)];return v?`<div class="hb2" style="left:${i/N*100}%;width:${100/N}%;height:${Math.max(3,v/hm*20)}px" data-tip="${lab(key(i))}: ${v} horas de formación"></div>`:''}).join('')}${today}</div></div>`;
 c.others.forEach(o=>{h+=`<div class="hr"><div class="hl" title="${q(o.n)}">Otro: ${esc(o.n.length>16?o.n.slice(0,15)+'…':o.n)}</div><div class="ht"><div class="gb" style="left:${Math.max(0,gx(o.s))}%;width:${Math.min(100,gx(o.e))-Math.max(0,gx(o.s))}%;--uc:${o.col};top:7px;height:12px" data-tip="<b>${q(o.n)}</b> (${o.lv})<br>${fshort(o.ini)} → ${fshort(o.fin)}"><i style="width:${o.av*100}%"></i></div>${today}</div></div>`});
 return h+`</div><div class="legend" style="margin-top:8px"><span style="--c:var(--amber)">Retiro</span><span style="--c:var(--red)">Retiro de perfil clave / sobre presupuesto</span><span style="--c:var(--green)">Presupuesto en rango</span><span style="--c:var(--blue)">Sub ejecución</span><span style="--c:var(--ink)">Hoy</span></div>`;
}

/* ---------- ficha del proyecto (con cruce) ---------- */
function openPry(id){
 const p=PR.find(x=>x.id==id),ar=AREAM[p.a],c=CT[p.id],b=c.b,mine=PR.filter(x=>x.r==p.r&&x.id!=p.id),same=PR.filter(x=>x.a==p.a&&x.id!=p.id&&x.r!=p.r);
 const ico={bad:'🔴',warn:'🟠',ok:'🟢'},bar=(l,v,col,note)=>`<div style="margin:8px 0 12px"><div class="pl"><span>${l}</span><span><b>${note}</b></span></div><div class="pbar" style="margin:5px 0 0"><i style="width:${Math.min(100,v*100)}%;background:${col}"></i></div></div>`;
 const mism=(p.sem=='Verde'&&(p.lv=='Crítico'||p.lv=='Alto'))||(p.sem=='Rojo'&&p.lv=='Bajo'),dEac=p.eac!=null?p.eac-p.p:null;
 const chip=o=>`<button class="ach" onclick="openPry('${o.id}')"><span class="dot" style="background:${o.col}"></span>${esc(o.n)}</button>`;
 /* respuestas */
 const paceR=p.el>0?p.av*p.tot/p.el:null,mLeft=p.av>0?p.el*(1-p.av)/p.av/30.4:null,reqM=p.dte>0?p.rem/(p.dte/30.4):null,curM=p.el>0?p.av/(p.el/30.4):null;
 const a1=p.dte<0?`<b>No.</b> El plazo venció hace ${-p.dte} días. En ${nf.format(p.el)} días de ejecución avanzó ${pct(p.av,0)}, cuando el plan preveía ${nf.format(p.tot)} días en total: trabaja al <b>${pct(paceR,0)}</b> del ritmo planificado. Al ritmo actual necesitaría ${mLeft>60?'más de 5 años':'unos '+dec(mLeft,0)+' meses'} más (estimación lineal, solo referencial).`
  :`<b>${p.gap>=-.1?'Sí, por ahora.':'En riesgo.'}</b> Lleva ${pct(p.av,0)} frente a ${pct(p.exp,0)} esperado. Para cerrar el ${fd(p.fin)} debe avanzar ${pct(reqM,0)} del alcance por mes; su ritmo promedio hasta hoy es ${pct(curM,0)} por mes${reqM>curM*1.2?', así que exige acelerar':''}.`;
 const a2=`Ha gastado ${cop(p.g)} (${pct(p.gp,0)} del presupuesto) con ${pct(p.av,0)} de avance: ${p.ratio>1.03?'gasta más rápido de lo que avanza':'el gasto es acorde con el avance'}. ${p.eac!=null?`Al ritmo actual cerraría en ${cop(p.eac)} (${dEac>=0?'+':'−'}${cop(Math.abs(dEac))} vs presupuesto).`:''}`;
 const kr=c.ret.filter(r=>KEYROLE.test(r.c)).map(r=>r.c);
 const a3=(c.ret.length?`Desde el inicio del proyecto (${fd(p.ini)}) el área registró <b>${c.ret.length} ${c.ret.length==1?'retiro':'retiros'}</b> (${pct(c.retPct,1)} de su equipo de ${c.hc}).${kr.length?` ${kr.length} de perfil clave: ${[...new Set(kr)].join(', ')}.`:''} Motivos: ${Object.entries(c.ret.reduce((o,r)=>(o[r.m]=(o[r.m]||0)+1,o),{})).sort((x,y)=>y[1]-x[1]).slice(0,3).map(([k,v])=>k+' ('+v+')').join(', ')}.`:`Desde el inicio del proyecto el área no registra retiros.`)+` Rotación acumulada 2025–26 del área: ${pct(b.retPct,0)} vs ${pct(BAVG.retPct,0)} promedio de las áreas. Desempeño promedio del equipo: ${dec(b.perf,2)} (promedio de áreas ${dec(BAVG.perf,2)}).`;
 const a4=c.nm?`En los ${c.nm} meses transcurridos desde el inicio, el área superó su presupuesto operativo en <b>${c.over}</b> (desviación promedio ${(c.devAvg>=0?'+':'−')+pct(Math.abs(c.devAvg))}). ${c.over/c.nm>BAVG.over*1.3?'Es más de lo habitual entre las áreas.':'No es un patrón distinto al de las demás áreas.'}`:'El presupuesto operativo por área solo existe desde enero de 2026; no hay meses para comparar.';
 const a5=`El área tiene ${c.others.length+1} proyecto${c.others.length?'s':''} estratégico${c.others.length?'s':''} (${[p,...c.others].map(x=>esc(x.n)).join(', ')}) por ${money(sum([p,...c.others],x=>x.p))}: ${pct(b.load,0)} de su presupuesto anual 2026, para un equipo de ${c.hc} personas. Este proyecto equivale a ${'$'+dec(c.ppeh,0)} M por persona del área (portafolio: ${'$'+dec(mean(PR.map(x=>CT[x.id].ppeh)),0)} M en promedio).`;
 const top3=DIAG.slice(0,3),a6=top3.map(d=>{const v=d.f(p,c),near=Math.abs(v-d.ma)<Math.abs(v-d.mb)?'se parece a los críticos/altos':'se parece a los medios/bajos';return `<li>${d.n}: <b>${d.fmt(v)}</b> (críticos/altos ${d.fmt(d.ma)} · medios/bajos ${d.fmt(d.mb)}) → ${near}</li>`}).join('');
 const QA=[['¿Va a tiempo?',a1],['¿Cómo va el gasto?',a2],['¿Qué pasó con el equipo del área mientras se ejecutaba?',a3],['¿El área cumplió su presupuesto operativo?',a4],['¿El área está sobrecargada?',a5],['¿En qué se parece a los proyectos críticos o a los sanos?',`<ul style="margin:4px 0 0;padding-left:18px">${a6}</ul><div class="hint" style="margin-top:6px">Factores ordenados por lo que más separa a los dos grupos en todo el portafolio.</div>`],['¿Qué no dicen estos datos?','El archivo no registra qué personas trabajan en cada proyecto ni las horas o costos por persona. Por eso el cruce es con el área responsable: sirve para ver contexto y señales, no para probar causas.']];
 /* equipo del área vs promedio */
 const row=(l,v,base,fv,worseHigh)=>{const rel=base?(v-base)/Math.abs(base):0,bad=worseHigh?rel>.15:rel<-.15,good=worseHigh?rel<-.15:rel>.15;return `<tr><td>${l}</td><td class="num">${fv(v)}</td><td class="num">${fv(base)}</td><td style="width:20px">${bad?'🔴':good?'🟢':'⚪'}</td></tr>`};
 const peso=K.pry?p.p/sum(last12,x=>x.eb):0;
 dr.innerHTML=`<div class="dh" style="background:linear-gradient(120deg,#111827,${p.col})"><div class="dx"><button onclick="window.print()">Imprimir / PDF</button><button onclick="closeEmp()">✕ Cerrar</button></div>
  <div style="font-size:12px;opacity:.9;margin-bottom:6px">${p.id} · Proyecto estratégico</div><h3 style="margin-right:150px">${esc(p.n)}</h3><p>${esc(ar.a)} · ${esc(p.r)}</p>
  <p style="margin-top:10px"><span class="ucode" style="--uc:rgba(255,255,255,.22)">URGENCIA ${p.lv.toUpperCase()} · ${p.pts} PUNTOS</span></p></div>
  <div class="db">
  <div class="card"><h4>¿Por qué este código?</h4><div class="why">${p.why.map(w=>`<span>${ico[w.ty]}</span><span>${w.t}</span><span class="pt">${w.n?'+'+w.n:'0'}</span>`).join('')}</div>
   <div class="hint" style="margin-top:10px">Crítico ≥6 · Alto 4–5 · Medio 2–3 · Bajo 0–1 puntos.</div>
   <div class="hint" style="margin-top:6px">Semáforo en el Excel: <span class="pill ${p.sem}">${p.sem}</span> ${mism?`<span style="color:var(--red);font-weight:600">· no refleja el atraso real de este proyecto.</span>`:''}</div></div>
  <div class="card"><h4>Historial del proyecto y su área</h4><div class="hint" style="margin-bottom:8px">Qué pasó en el área responsable desde que arrancó el proyecto.</div>${histChart(p,c)}</div>
  <div class="card"><h4>Preguntas clave</h4>${QA.map(([qq,aa],i)=>`<details class="qa" ${i<2?'open':''}><summary>${qq}</summary><div>${aa}</div></details>`).join('')}</div>
  <div class="card"><h4>Cronograma y avance</h4>
   ${bar('Avance real del trabajo',p.av,p.col,pct(p.av,0))}
   ${bar('Tiempo transcurrido del plan',p.exp,'var(--mut)',p.dte<0?'100% · vencido':pct(p.exp,0))}
   ${kvs([['Inicio',fd(p.ini)],['Fin planificado',fd(p.fin)],['Duración planificada',nf.format(p.tot)+' días'],[p.dte<0?'Atraso':'Tiempo restante',p.dte<0?`<span style="color:var(--red)">${-p.dte} días vencido</span>`:p.dte+' días'],['Ritmo vs lo planificado',paceR!=null?pct(paceR,0):'—'],['Brecha de avance',`<span style="color:var(--${p.gap>=0?'green':'red'})">${p.gap>=0?'+':'−'}${dec(Math.abs(p.gap)*100,0)} pts</span>`]])}</div>
  <div class="card"><h4>Presupuesto y peso financiero</h4>
   ${bar('Gastado',p.gp,'var(--blue)',pct(p.gp,0)+' del presupuesto')}
   ${kvs([['Presupuesto total',cop(p.p)],['Gasto acumulado',cop(p.g)],['Por ejecutar',cop(p.p-p.g)],['Trabajo pendiente (valorado)',cop(p.p*p.rem)],['Costo proyectado al cierre',p.eac!=null?cop(p.eac):'—'],['Desviación proyectada',dEac!=null?`<span style="color:var(--${dEac>0?'red':'green'});font-weight:700">${dEac>=0?'+':'−'}${cop(Math.abs(dEac))}</span>`:'—'],['Presupuesto vs EBITDA 12 meses',pct(peso,0)],['Presupuesto vs presupuesto anual del área',pct(p.p/ar.ppto,0)]])}
   <div class="hint" style="margin-top:10px">Proyección lineal: gasto actual ÷ avance. Con avances bajos es solo una referencia.</div></div>
  <div class="card"><h4>Equipo del área vs promedio de las áreas</h4><table><tr><th>Indicador</th><th class="num">${esc(ar.a)}</th><th class="num">Promedio áreas</th><th></th></tr>
   ${row('Personas',b.hc,BAVG.hc,v=>dec(v,0),false)}${row('Retiros 2025–26 (% del equipo)',b.retPct,BAVG.retPct,v=>pct(v,0),true)}${row('Desempeño promedio (1–5)',b.perf,BAVG.perf,v=>dec(v,2),false)}${row('Equipo «Por mejorar»',b.mej,BAVG.mej,v=>pct(v,0),true)}${row('Contratos no indefinidos',b.temp,BAVG.temp,v=>pct(v,0),true)}${row('Antigüedad (años)',b.ant,BAVG.ant,v=>dec(v,1),false)}${row('Capacitación (h por persona)',b.capH,BAVG.capH,v=>dec(v,1),false)}${row('Meses sobre presupuesto operativo',b.over,BAVG.over,v=>pct(v,0),true)}${row('Carga de proyectos / presupuesto anual',b.load,BAVG.load,v=>pct(v,0),true)}</table>
   <div class="hint" style="margin-top:8px">🔴 peor que el promedio en más de 15% · 🟢 mejor · ⚪ similar</div></div>
  <div class="card"><h4>Responsable y área</h4>${kvs([[p.r==ar.g?'Responsable (gerente del área)':'Responsable',esc(p.r)],['Área',esc(ar.a)],...(p.r==ar.g?[]:[['Gerente del área',esc(ar.g)]]),['Personas en el área',nf.format(ar.h)]])}
   ${mine.length?`<div class="hint" style="margin:12px 0 6px">Otros proyectos del mismo responsable</div><div class="presets">${mine.map(chip).join('')}</div>`:''}
   ${same.length?`<div class="hint" style="margin:12px 0 6px">Otros proyectos del área</div><div class="presets">${same.map(chip).join('')}</div>`:''}</div>
  </div>`;
 dr.scrollTop=0;ov.style.display='block';requestAnimationFrame(()=>dr.classList.add('open'));
}
document.querySelectorAll('#kpis .kpi').forEach(c=>{if(c.querySelector('.lbl').textContent.startsWith('Proyectos')){c.classList.add('click');c.title='Ver proyectos';c.onclick=()=>setView('pry')}});
renderPry();

/* ---------- pestañas ---------- */
const VIEWS={pan:'#v_pan',dash:'#v_dash',pry:'#v_pry',emp:'#v_emp'},HASH={pan:'',dash:'#analisis',pry:'#proyectos',emp:'#empleados'};
function setView(v){Object.entries(VIEWS).forEach(([k,id])=>$(id).hidden=k!=v);$('#anchors').style.display=v=='dash'?'flex':'none';
 document.querySelectorAll('.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.v==v));window.scrollTo(0,0);history.replaceState(null,'',HASH[v]||location.pathname)}
document.querySelectorAll('.tabs button').forEach(b=>b.onclick=()=>setView(b.dataset.v));
renderEmp();
{const v=Object.keys(HASH).find(k=>HASH[k]&&HASH[k]==location.hash);if(v)setView(v)}
</script>
</body>
</html>
'''
open('Dashboard_Andina_Industrial.html','w',encoding='utf-8').write(TEMPLATE.replace('/*DATA*/',json.dumps(D,ensure_ascii=False,default=float)))
print('Listo: Dashboard_Andina_Industrial.html')
