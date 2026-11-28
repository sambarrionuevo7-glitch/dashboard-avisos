"""
actualizar.py - Lee tu planilla Excel (la "base de datos") y genera data.js para index.html

Uso:   python actualizar.py                      (busca el .xlsx en esta carpeta)
       python actualizar.py MiPlanilla.xlsx
Requiere:  pip install pandas openpyxl
"""
import sys, glob, json, os
import pandas as pd

HOJA_AVISOS = 'consolidado avisos'
HOJA_OT = 'Consolidado OT´S'      # ojo: la comilla es ´ (acento), no '
# Ruta de tu planilla (la base de datos). Si la dejas vacía, busca un .xlsx en esta carpeta.
RUTA_EXCEL = r'C:\Users\samuel.berrios\OneDrive - Cementos Bio Bio\Escritorio\claude\base datos claude\Análisis Avisos y OT 2026.xlsx'
CECO_MINA = '241501'              # centro de costo de Mina Jilguero; el resto = Planta Cal Copiapó

def buscar_excel():
    if len(sys.argv) > 1: return sys.argv[1]
    if RUTA_EXCEL: 
        if os.path.exists(RUTA_EXCEL): return RUTA_EXCEL
        sys.exit('No encuentro la planilla en: ' + RUTA_EXCEL + '\nRevisa RUTA_EXCEL al inicio de actualizar.py')
    xs = [f for f in glob.glob('*.xlsx') if not os.path.basename(f).startswith('~$')]
    if not xs: sys.exit('No encontré ningún .xlsx en esta carpeta. Cópialo aquí o indica la ruta.')
    return max(xs, key=os.path.getmtime)

def txt(x):
    if x is None or (isinstance(x, float) and pd.isna(x)): return ''
    if isinstance(x, float) and x.is_integer(): x = int(x)
    return str(x).strip()

def prio(x):
    try: return int(float(txt(x)))
    except: return 0

def fecha(x):
    d = pd.to_datetime(x, errors='coerce')
    return None if pd.isna(d) else d

def iso(d): return None if d is None else d.strftime('%Y-%m-%d')

archivo = buscar_excel()
print('Leyendo', archivo)
hojas = pd.ExcelFile(archivo).sheet_names
for h in (HOJA_AVISOS, HOJA_OT):
    if h not in hojas:
        sys.exit('No existe la hoja "' + h + '". Hojas encontradas: ' + ', '.join(hojas) +
                 '\nCorrige HOJA_AVISOS / HOJA_OT al inicio de actualizar.py')
av = pd.read_excel(archivo, sheet_name=HOJA_AVISOS, dtype=object)
ot = pd.read_excel(archivo, sheet_name=HOJA_OT, dtype=object)
av = av[av['Aviso'].notna()].reset_index(drop=True)
ot = ot[ot['Orden'].notna()].reset_index(drop=True)

# ---------- avisos ----------
A = []
for _, r in av.iterrows():
    A.append(dict(aviso=txt(r['Aviso']), desc=txt(r['Descripción']), creado=fecha(r['Creado el']),
                  grupo=txt(r['Pto.tbjo.resp.']), equipo=txt(r['Equipo']), status=txt(r['status de sistema']),
                  ceco=txt(r['Centro coste']), prio=prio(r['Prioridad'])))
zona_aviso = {a['aviso']: ('MINA' if a['ceco'] == CECO_MINA else 'PLANTA') for a in A}
corte = max(a['creado'] for a in A if a['creado'] is not None)

# ---------- OT ----------
def estado_ot(st):
    s = st.upper()
    if 'CTEC' in s: return 'FINALIZADA'
    if 'NOTP' in s or 'NOTI' in s: return 'EJECUTADA'
    return 'SIN EJECUCION'
O = []
for _, r in ot.iterrows():
    st = txt(r['Status sistema'])
    O.append(dict(orden=txt(r['Orden']), equipo=txt(r['Equipo']), aviso=txt(r['Aviso']), desc=txt(r['Texto breve']),
                  inicio=fecha(r['Fe.inic.extrema']), grupo=txt(r['Pto.tbjo.resp.']), status=st,
                  ustatus=txt(r['Status usuario']), prio=prio(r['Prioridad']), estado=estado_ot(st)))
    O[-1]['zona'] = zona_aviso.get(O[-1]['aviso'], 'PLANTA')   # OT sin aviso -> Planta

ot_de_aviso = {}
for o in O: ot_de_aviso.setdefault(o['aviso'], o)               # primera OT del aviso
for a in A:
    o = ot_de_aviso.get(a['aviso'])
    a['zona'] = zona_aviso[a['aviso']]
    a['con_ot'] = o is not None
    a['estado_ot'] = o['estado'] if o else ''

# ---------- resultados por zona ----------
def pct(n, d): return round(n / d, 4) if d else 0
def dias(d): return None if d is None else (corte - d).days

def resumen(zona):
    a = [x for x in A if x['zona'] == zona]; o = [x for x in O if x['zona'] == zona]
    sin_ot = [x for x in a if not x['con_ot']]
    cnt = lambda lst, e: sum(1 for x in lst if x['estado'] == e)
    fin, eje, sin = cnt(o, 'FINALIZADA'), cnt(o, 'EJECUTADA'), cnt(o, 'SIN EJECUCION')
    sin_ej = [x for x in o if x['estado'] == 'SIN EJECUCION']
    venc = lambda n: sum(1 for x in sin_ej if (dias(x['inicio']) or 0) > n)
    k = dict(avisos=len(a), avisos_con_ot=len(a) - len(sin_ot),
             avisos_fin=sum(1 for x in a if x['estado_ot'] == 'FINALIZADA'),
             avisos_eje=sum(1 for x in a if x['estado_ot'] == 'EJECUTADA'),
             avisos_sin=sum(1 for x in a if x['estado_ot'] == 'SIN EJECUCION'),
             avisos_sin_ot=len(sin_ot), ot=len(o), ot_fin=fin, ot_eje=eje, ot_sin=sin,
             ot_sin_p1=sum(1 for x in sin_ej if x['prio'] == 1), ot_venc30=venc(30), ot_venc90=venc(90),
             avisos_p1_sin_ot=sum(1 for x in sin_ot if x['prio'] == 1))
    meses = []
    for m in range(1, 13):
        am = [x for x in a if x['creado'] is not None and x['creado'].year == corte.year and x['creado'].month == m]
        meses.append(dict(mes=m, avisos=len(am), con_ot=sum(1 for x in am if x['con_ot']),
                          fin=sum(1 for x in am if x['estado_ot'] == 'FINALIZADA'),
                          eje=sum(1 for x in am if x['estado_ot'] == 'EJECUTADA')))
    grupos = {}
    for x in o:
        g = grupos.setdefault(x['grupo'] or 'Sin dato', dict(grupo=x['grupo'] or 'Sin dato', fin=0, eje=0, sin=0, avisos_sin_ot=0))
        g[{'FINALIZADA': 'fin', 'EJECUTADA': 'eje', 'SIN EJECUCION': 'sin'}[x['estado']]] += 1
    for x in sin_ot:
        g = grupos.setdefault(x['grupo'] or 'Sin dato', dict(grupo=x['grupo'] or 'Sin dato', fin=0, eje=0, sin=0, avisos_sin_ot=0))
        g['avisos_sin_ot'] += 1
    prios = []
    for p in (1, 2, 3, 0):
        prios.append(dict(prio=p, sin=sum(1 for x in sin_ej if x['prio'] == p),
                          eje=sum(1 for x in o if x['estado'] == 'EJECUTADA' and x['prio'] == p),
                          avisos_sin_ot=sum(1 for x in sin_ot if x['prio'] == p)))
    # lista priorizada para programar
    L = []
    for x in o:
        if x['zona'] == zona and x['estado'] != 'FINALIZADA':
            if x['estado'] == 'EJECUTADA':
                acc = 'Completar ejecución y realizar cierre técnico (CTEC)' if 'NOTP' in x['status'].upper() else 'Realizar cierre técnico (CTEC)'
            else:
                acc = 'Gestionar materiales y programar' if 'FMAT' in x['status'].upper() else 'Programar y ejecutar'
            L.append(dict(tipo='OT ejecutada' if x['estado'] == 'EJECUTADA' else 'OT sin ejecución', orden=x['orden'], aviso=x['aviso'],
                          equipo=x['equipo'], desc=x['desc'], grupo=x['grupo'], prio=x['prio'], fecha=iso(x['inicio']),
                          dias=dias(x['inicio']), estado=(x['ustatus'] + ' | ' + x['status']).strip(' |'), accion=acc, _a=0))
    for x in sin_ot:
        L.append(dict(tipo='Aviso sin OT', orden='', aviso=x['aviso'], equipo=x['equipo'], desc=x['desc'], grupo=x['grupo'],
                      prio=x['prio'], fecha=iso(x['creado']), dias=dias(x['creado']), estado=x['status'],
                      accion='Generar OT y programar', _a=1))
    L.sort(key=lambda z: (z['prio'] if 1 <= z['prio'] <= 3 else 4, -(z['dias'] or 0), z['_a']))
    for i, z in enumerate(L, 1): z['n'] = i; z.pop('_a')
    return dict(kpi=k, meses=meses, grupos=sorted(grupos.values(), key=lambda g: -(g['sin'] + g['avisos_sin_ot'])),
                prios=prios, lista=L)

data = dict(corte=iso(corte), anio=int(corte.year), archivo=os.path.basename(archivo),
            PLANTA=resumen('PLANTA'), MINA=resumen('MINA'))
with open('data.js', 'w', encoding='utf-8') as f:
    f.write('const DATA = ' + json.dumps(data, ensure_ascii=False) + ';')
print('Listo -> data.js  | Corte:', iso(corte))
for z in ('PLANTA', 'MINA'):
    k = data[z]['kpi']; print(f"  {z}: {k['avisos']} avisos, {k['ot']} OT, lista a programar: {len(data[z]['lista'])}")
