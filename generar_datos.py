# -*- coding: utf-8 -*-
"""Hub de Vivienda CChC O'Higgins: lee los Excel de la carpeta y genera datos.js.

Uso: python generar_datos.py   (desde la carpeta donde están los .xlsx)
"""
import openpyxl, re, json, unicodedata, datetime as dt, glob, os, sys, urllib.parse
from zoneinfo import ZoneInfo
from collections import defaultdict, OrderedDict

AVISOS = []
def aviso(t):
    AVISOS.append(t); print('AVISO:', t)

def _n(s):
    """Nombre en minúsculas, sin tildes y con espacios, guiones y guiones bajos tratados igual."""
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    return re.sub(r'[\s_\-]+', ' ', s.lower()).strip()

def buscar_excel(clave, descripcion):
    """Elige el Excel más reciente de cada base (por la fecha escrita en el nombre; si no hay, por orden alfabético)."""
    c = [f for f in glob.glob('*.xlsx') if not os.path.basename(f).startswith('~$') and clave(_n(os.path.basename(f)))]
    if not c:
        sys.exit('ERROR: no encuentro el Excel de ' + descripcion + ' en esta carpeta.')
    def fecha(f):
        n = os.path.basename(f)
        m = re.search(r'(\d{2})-(\d{2})-(\d{4})', n)
        if m: return m[3] + m[2] + m[1]
        m = re.search(r'(\d{8})', n)
        return m[1] if m else '00000000'
    c.sort(key=lambda f: (fecha(f), os.path.basename(f)))
    if len(c) > 1: aviso(f'Hay {len(c)} archivos de {descripcion}; uso el más reciente: {os.path.basename(c[-1])}')
    return c[-1]

F49 = buscar_excel(lambda n: 'ds49' in n, 'DS49 (Seleccionados_DS49...)')
F19 = buscar_excel(lambda n: n.startswith('seleccionados o') and 'ds49' not in n and 'higgins' in n, 'DS19 (Seleccionados_ohiggins...)')
FSI = buscar_excel(lambda n: 'sin inicio' in n, 'sin inicio y término (Proyectos_sin_inicio...)')
print('Usando:', F49, '|', F19, '|', FSI)

def strip_acc(s):
    return ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')

def norm(s):
    s = strip_acc(str(s)).upper().replace('’', ' ').replace("'", ' ')
    s = re.sub(r'[^A-Z0-9]+', ' ', s)
    s = re.sub(r'\b(CONDOMINIO|COND|PROYECTO)\b', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()

SMALL = {'de', 'del', 'la', 'las', 'los', 'el', 'y', 'al', 'en', 'a', 'con', 'por'}
ROMAN = {'I', 'II', 'III', 'IV', 'V', 'VI', 'VII'}
def tcase(s):
    s = re.sub(r'\s+', ' ', str(s).strip())
    out = []
    for i, w in enumerate(s.lower().split(' ')):
        raw = w
        core = re.sub(r'[^a-záéíóúñü0-9]', '', w)
        if core.upper() in ROMAN and len(core) <= 3:
            out.append(w.upper()); continue
        if i > 0 and core in SMALL:
            out.append(w); continue
        out.append(w[:1].upper() + w[1:] if w else w)
    return ' '.join(out)

def ent(s):
    """Entidad: capitalización legible + limpieza de sufijos regionales."""
    s = re.sub(r'\s+', ' ', str(s).strip())
    s = re.sub(r'\s*[-–]\s*R6\b', '', s, flags=re.I)
    s = re.sub(r'\s+VI\s+REG(IÓN|ION)?\.?$', '', s, flags=re.I)
    s = re.sub(r'\s+VI REGIÓN$', '', s, flags=re.I)
    t = tcase(s)
    t = re.sub(r'\bSpa\b', 'SpA', t)
    t = re.sub(r'\bS\.?A\.?\b', 'S.A.', t)
    t = re.sub(r'\bLtda\.?\b', 'Ltda.', t, flags=re.I)
    t = re.sub(r'\bEgis\b', 'EGIS', t)
    t = re.sub(r'\bServiu\b', 'SERVIU', t)
    t = re.sub(r'\bEps\b', 'EPS', t); t = re.sub(r'\bEp\b', 'EP', t)
    t = re.sub(r'\bIa (Ocho|Nueve)\b', r'IA \1', t)
    t = re.sub(r'\bPy\b', 'PY', t)
    t = re.sub(r'\bIlustre Municipalidad De\b', 'I. Municipalidad de', t)
    t = t.replace('Ltda..', 'Ltda.')
    return t

def fdate(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, (int, float)): return (dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))).date()
    if isinstance(v, str):
        m = re.match(r'(\d{2})[-.](\d{2})[-.](\d{4})', v.strip())
        if m: return dt.date(int(m[3]), int(m[2]), int(m[1]))
    return None

def iso(d): return d.isoformat() if d else None

# ------------------------------------------------------------------ comunas (centro urbano, referencial)
COORD = {
 'Rancagua': [-34.1708, -70.7444], 'Machalí': [-34.1856, -70.6486], 'Graneros': [-34.0697, -70.7258],
 'Mostazal': [-33.9806, -70.7075], 'Doñihue': [-34.2167, -70.9667], 'Rengo': [-34.4083, -70.8611],
 'Requínoa': [-34.2894, -70.8197], 'Malloa': [-34.4411, -70.9467], 'Quinta de Tilcoco': [-34.3500, -71.0167],
 'San Vicente': [-34.4372, -71.0764], 'Peumo': [-34.3875, -71.1731], 'Nancagua': [-34.6667, -71.2000],
 'Chimbarongo': [-34.7125, -71.0414], 'San Fernando': [-34.5847, -70.9892], 'Santa Cruz': [-34.6375, -71.3664],
 'Chépica': [-34.7333, -71.2667], 'Pichilemu': [-34.3875, -72.0036], 'Litueche': [-34.1167, -71.7167],
 'Paredones': [-34.6500, -71.9000],
}
COMUNA_FIX = {'MACHALI': 'Machalí', 'REQUINOA': 'Requínoa', 'DONIHUE': 'Doñihue', 'CHEPICA': 'Chépica'}
def comuna(s):
    t = tcase(s)
    t = re.sub(r'\bDe\b', 'de', t)
    k = strip_acc(t).upper()
    return COMUNA_FIX.get(k, t)

# ================================================================== DS49
wb = openpyxl.load_workbook(F49, data_only=True)
ws_adj = [w for w in wb.worksheets if w.title.strip().startswith('Adjudicaciones')][0]
ws_pro = [w for w in wb.worksheets if w.title.strip().startswith('N°Proyectos')][0]
def rows(ws, start=5):
    for r in ws.iter_rows(min_row=start, values_only=True):
        yield r[1:]

def k49(name, com):
    n = norm(name)
    n = re.sub(r'\bSF\b', '', n).strip()
    return (n, norm(com))

proy49 = OrderedDict()
for anio, res, nombre, com, viv, ent_ in rows(ws_pro):
    if not nombre: continue
    nombre, com = str(nombre).strip(), str(com).strip()
    k = k49(nombre, com)
    proy49[k] = dict(nombre=tcase(re.sub(r'\bSF\b', '', nombre).strip()), comuna=comuna(com), viviendas=int(viv),
                     entidad=ent(ent_), anio=int(anio), res_sel=res.strip(), eventos=[])
sum_viv_hoja = sum(p['viviendas'] for p in proy49.values())

adj_rows = 0
sin_ficha = []
for anio, res, fecha, nombre, com, viv, fam, entidad, tip, monto in rows(ws_adj):
    if not nombre: continue
    nombre, com = str(nombre).strip(), str(com).strip()
    k = k49(nombre, com)
    if k not in proy49:
        # proyecto que aparece en la hoja de adjudicaciones pero aún no en la hoja de proyectos
        proy49[k] = dict(nombre=tcase(re.sub(r'\bSF\b', '', nombre).strip()), comuna=comuna(com), viviendas=int(viv),
                         entidad=ent(entidad), anio=int(anio), res_sel=re.sub(r'RES\. EX\. N° ', 'Res. Ex. N° ', res.strip()), eventos=[],
                         nota='No figura en la hoja «N°Proyectos - Casas DS49» del Excel. Las viviendas y la entidad vienen de la hoja de adjudicaciones, y el Excel no informa tipología ni monto base.')
        sin_ficha.append(proy49[k]['nombre'])
    p = proy49[k]
    if int(viv) != p['viviendas']: aviso(f"{nombre} ({com}): viviendas distintas entre hojas ({viv} en adjudicaciones, {p['viviendas']} en proyectos). Uso la hoja de proyectos.")
    if tip: p.setdefault('tipologia', tcase(tip))
    p['eventos'].append(dict(res=re.sub(r'RES\. EX\. N° ', 'Res. Ex. N° ', res.strip()), fecha=iso(fdate(fecha)),
                             familias=int(fam), monto_uf=(float(monto) if monto else None), anio_post=int(anio), tip=(tcase(tip) if tip else None)))
    adj_rows += 1
for p in proy49.values():
    p['eventos'].sort(key=lambda e: e['fecha'])
    p['familias'] = sum(e['familias'] for e in p['eventos'])
    p.setdefault('tipologia', None)
    p['fam_monto'] = sum(e['familias'] for e in p['eventos'] if e['monto_uf'])
    p['uf_aprox'] = round(sum(e['familias'] * e['monto_uf'] for e in p['eventos'] if e['monto_uf'])) if p['fam_monto'] else None
    p['n_res'] = len(p['eventos'])
    p['ultima_res'] = p['eventos'][-1]['res'] if p['eventos'] else None
    p['ultima_fecha'] = p['eventos'][-1]['fecha'] if p['eventos'] else None
    p['primera_fecha'] = p['eventos'][0]['fecha'] if p['eventos'] else None
    p['monto_prom_uf'] = round(p['uf_aprox'] / p['fam_monto'], 1) if p['fam_monto'] else None
sum_fam = sum(p['familias'] for p in proy49.values())
print('DS49 proyectos', len(proy49), '| viviendas', sum_viv_hoja, '| familias', sum_fam, '| filas adjudicación', adj_rows)
for n in sin_ficha: aviso(f'Proyecto «{n}» aparece en adjudicaciones pero no en la hoja de proyectos; uso las viviendas de la hoja de adjudicaciones.')
sum_viv = sum(p['viviendas'] for p in proy49.values())
tot = [r for r in rows(ws_pro) if r[3] and str(r[3]).strip().lower() == 'total']
if tot and int(tot[0][4]) != sum_viv_hoja: aviso(f'La hoja de proyectos dice total {tot[0][4]} viviendas y la suma de filas da {sum_viv_hoja}.')

# ================================================================== DS19
OFICIAL = {   # código: (nombre, comuna, viviendas, entidad)  — nóminas oficiales MINVU (Res. 1420/2024, 1728/2025, 426/2026, 626/2026)
 185245: ('Condominio Parque Los Castaños', 'Rancagua', 200, 'Inmobiliaria e Inversiones Baker SpA'),
 185490: ('San Ramón', 'Rancagua', 296, 'Inmobiliaria Gamero SpA'),
 185009: ('Samuel Román Rojas II', 'Rancagua', 150, 'Inmobiliaria PY S.A.'),
 184844: ("Condominio O'Higgins", 'Rancagua', 219, 'Inmobiliaria Noval S.A.'),
 185132: ('Valles de Rengo III Etapa 2', 'Rengo', 112, 'Desarrollo Inmobiliario Club Catalina PY S.A.'),
 184864: ('Vive La Palma II', 'San Fernando', 149, 'Puerto Capital S.A.'),
 185341: ('Pintora Enriqueta Petit', 'Rengo', 226, 'Conavicoop Sexta Región'),
 184764: ('Condominio Parque Pehuén IV', 'Rancagua', 160, 'Inmobiliaria Monte San Lorenzo SpA'),
 184903: ('Condominio La Rioja', 'Rancagua', 192, 'Inmobiliaria Vías Centro Español SpA'),
 184907: ('Condominio Asturias', 'Rancagua', 226, 'Inmobiliaria Vías Centro Español SpA'),
 185531: ('Condominio Aviadora Margot Duhalde', 'Rancagua', 213, 'Conavicoop Sexta Región'),
 185595: ('Condominio Abogado Eulogio Rojas', 'Rancagua', 282, 'Conavicoop Sexta Región'),
 185536: ('Condominio Compositor José Zapiola', 'Rancagua', 213, 'Conavicoop Sexta Región'),
 184862: ('Vive La Palma I', 'San Fernando', 149, 'Puerto Capital S.A.'),
 185439: ('Condominio Nueva Champagnat', 'San Fernando', 110, 'Constructora e Inmobiliaria Albores Cinco SpA'),
 184917: ('Parque Rosario', 'Rengo', 165, 'Constructora Malpo Ltda.'),
 185385: ('Historiador Mario Góngora del Campo', 'Graneros', 180, 'Conavicoop Sexta Región'),
 185207: ('Valles de Machalí', 'Machalí', 233, 'Inmobiliaria e Inversiones Baker SpA'),
 185158: ('Portal El Abra II, Etapa 2', 'Requínoa', 132, 'Inmobiliaria e Inversiones Baker SpA'),
 185472: ('Condominio Los Boldos', 'Santa Cruz', 115, 'Inmobiliaria Acacios Ltda.'),
 191197: ('Barrio Pinares V', 'Rancagua', 273, 'Inmobiliaria Pocuro Centro SpA'),
 191125: ('Condominio Andalucía', 'Rancagua', 114, 'Inmobiliaria Vías Centro Español SpA'),
 191172: ('Condominio Gran Avenida II', 'Rancagua', 129, 'Inmobiliaria Noval S.A.'),
 191170: ('Condominio Gran Avenida', 'Rancagua', 139, 'Inmobiliaria Noval S.A.'),
 191278: ('La Hacienda I', 'Rengo', 278, 'Inmobiliaria e Inversiones Baker SpA'),
 191243: ('Portal La Compañía', 'Graneros', 192, 'Inmobiliaria Gamero SpA'),
 191130: ('Los Boldos', 'Santa Cruz', 117, 'Inmobiliaria Acacios Ltda.'),
 191054: ('Vive Santa Clara', 'Rancagua', 184, 'Puerto Capital S.A.'),
 191358: ('Olivos de Rengo', 'Rengo', 129, 'IA Ocho SpA'),
 191245: ('Santa María de San Fernando', 'San Fernando', 149, 'EPS Agencia Habitacional S.A.'),
 190983: ('Vive La Palma III', 'San Fernando', 61, 'Puerto Capital S.A.'),
 191287: ('Estación Graneros', 'Graneros', 150, 'IA Nueve SpA'),
 191131: ('La Llanura', 'Pichilemu', 232, 'Inmobiliaria Acacios Ltda.'),
 191240: ('Mirador El Águila Etapa 2', 'Machalí', 199, 'Inmobiliaria e Inversiones Baker SpA'),
 191238: ('Mirador El Águila Etapa 1', 'Machalí', 182, 'Inmobiliaria e Inversiones Baker SpA'),
 195645: ('La Vendimia', 'Nancagua', 127, 'Inmobiliaria Acacios Ltda.'),
 195735: ('Las Mercedes I', 'Requínoa', 167, 'Inmobiliaria e Inversiones Baker SpA'),
 195706: ('Graneros Lote 2A Etapa 1', 'Graneros', 204, 'Inmobiliaria PY S.A.'),
 195841: ('Olivos de Rengo', 'Rengo', 124, 'IA Ocho SpA'),
 195620: ('Vive Doñihue', 'Rancagua', 256, 'Puerto Capital S.A.'),
 195646: ('Vive Santa Clara', 'Rancagua', 184, 'Puerto Capital S.A.'),
 195785: ('Lihuen III', 'Rancagua', 225, 'Inmobiliaria Azapa SpA'),
 195662: ('Santa Ignacia del Abra', 'Requínoa', 154, 'Inmobiliaria Santa Ignacia SpA'),
 195765: ('Don David', 'Machalí', 96, 'Firenze Inmobiliaria SpA'),
 195842: ('Estación Graneros', 'Graneros', 149, 'IA Nueve SpA'),
 # --- Res. Ex. 1991 (14-12-2026), llamado especial nacional 2026 DS19 (Int. 844)
 201288: ('Barrio Pinares VII', 'Rancagua', 154, 'Inmobiliaria Pocuro Centro SpA'),
 201245: ('Barrio Pinares VI', 'Rancagua', 185, 'Inmobiliaria Pocuro Centro SpA'),
 201316: ('Alto Trapiche', 'Rancagua', 252, 'Inmobiliaria San Ignacio SpA'),
 200650: ('Condominio Santa Ignacia de Rengo', 'Rengo', 72, 'Inmobiliaria Santa Ignacia SpA'),
 201271: ('Condominio Parque San José', 'San Fernando', 144, 'Constructora Malpo Ltda.'),
 201325: ('Las Mercedes II', 'Requínoa', 270, 'Inmobiliaria e Inversiones Baker SpA'),
 200439: ('Las Casas de Quinta II', 'Quinta de Tilcoco', 98, 'Inmobiliaria Acacios Ltda.'),
 201197: ('Alto Los Quilos', 'Machalí', 224, 'Inmobiliaria CDI Quillay SpA'),
 200782: ('Condominio Parque Mauque', 'Rancagua', 189, 'Inmobiliaria Monte San Lorenzo SpA'),
 201283: ('Condominio Barrio Mauque', 'Rancagua', 160, 'Inmobiliaria San Andrés Ltda.'),
 201321: ('Samuel Román Rojas II', 'Rancagua', 150, 'Inmobiliaria PY S.A.'),
 201178: ('Vista Cordillera', 'Rancagua', 260, 'Boetsch DO RM 6 SpA'),
 200612: ('Don David', 'Machalí', 96, 'Firenze Inmobiliaria SpA'),
 201330: ('Vive Graneros', 'Graneros', 149, 'IA Nueve SpA'),
 201053: ('Condominio Brisas del Valle', 'Rancagua', 160, 'Inmobiliaria y Constructora ICA26 SpA'),
 201191: ('Lihuen III', 'Rancagua', 225, 'Inmobiliaria Azapa SpA'),
 201182: ('Vista Valle', 'Rancagua', 288, 'Boetsch DO Sur Centro 1 SpA'),
 201348: ('Molino Baquedano', 'Rancagua', 292, 'Maestra Don Bernardo SpA'),
 201461: ('Condominio Los Acacios I', 'Rancagua', 216, 'Inmobiliaria Brio 21 - R6'),
 201165: ('Portal del Valle I', 'Rengo', 205, 'Constructora Malpo Ltda.'),
 201479: ('Escritor Antonio Skarmeta', 'Rengo', 164, 'Conavicoop Sexta Región'),
 201153: ('Santa Catalina II', 'San Fernando', 135, 'Constructora Malpo Ltda.'),
}
# Res. 1991: puntaje final y tipología publicados en la nómina (solo seleccionados y lista de espera)
P1991 = {201288:(460,'Casa'),201245:(460,'Casa'),201316:(435,'Departamento'),200650:(440,'Casa'),201271:(330,'Departamento'),
         201325:(440,'Casa'),200439:(420,'Casa'),201197:(400,'Departamento'),200782:(420,'Departamento'),201283:(420,'Departamento'),
         201321:(370,'Departamento'),201178:(260,'Departamento'),200612:(400,'Departamento'),201330:(360,'Casa')}
# Res. 1991, art. 1°: proyectos a los que se exime de requisitos
EXEN1991 = {'BARRIO PINARES VII': 'La Res. 1991 lo exime de un requisito del Art. 10 N° 4 del DS19 (letra G: distancia a vía de servicio).',
            'LAS MERCEDES II': 'La Res. 1991 lo exime de dos requisitos del Art. 10 del DS19: estar dentro del límite urbano (N° 2) y la factibilidad sanitaria (N° 3).',
            'LAS CASAS DE QUINTA II': 'La Res. 1991 lo exime de dos requisitos del Art. 10 del DS19: estar dentro del límite urbano (N° 2) y la factibilidad sanitaria (N° 3).'}
NOTA1991 = {'VIVE GRANEROS': 'Misma comuna, entidad y N° de viviendas (149) que «Estación Graneros» (código 195842, no seleccionado en la Res. 626). Podría ser el mismo proyecto con otro nombre; la nómina no lo dice, así que se muestran por separado.',
            'SAMUEL ROMAN ROJAS II': 'Ya había sido seleccionado en 2024 (Res. 1592, código 185009). En la Res. 1991 figura en lista de espera con otro código (201321); la base no permite saber si la selección de 2024 sigue vigente.'}
# nombre en tu base (normalizado) -> proyecto canónico (clave) y código de referencia
NAME2PROJ = {   # key canónica: (nombre mostrado, código más reciente conocido)
 'PARQUE LOS CASTANOS': ('Condominio Parque Los Castaños', 185245), 'PARQUE LOS CASTANOS ET II': ('Condominio Parque Los Castaños', 185245),
 'SAN RAMON': ('San Ramón', 185490), 'SAMUEL ROMAN ROJAS B': ('Samuel Román Rojas II', 185009),
 'O HIGGINS': ("Condominio O'Higgins", 184844), 'VALLES DE RENGO ETAPA 2': ('Valles de Rengo III Etapa 2', 185132),
 'VIVE LA PALMA I': ('Vive La Palma I', 184862), 'VIVE LA PALMA II': ('Vive La Palma II', 184864), 'VIVE LA PALMA III': ('Vive La Palma III', 190983),
 'PINTORA ENRIQUETA PETIT': ('Pintora Enriqueta Petit', 185341),
 'PARQUE PEHUEN IV': ('Condominio Parque Pehuén IV', 184764), 'LA RIOJA': ('Condominio La Rioja', 184903), 'ASTURIAS': ('Condominio Asturias', 184907),
 'AVIADORA MARGOT DUHALDE': ('Condominio Aviadora Margot Duhalde', 185531), 'ABOGADO EULOGIO ROJAS': ('Condominio Abogado Eulogio Rojas', 185595),
 'COMPOSITOR JOSE ZAPIOLA': ('Condominio Compositor José Zapiola', 185536),
 'NUEVA CHAMPAGNAT': ('Condominio Nueva Champagnat', 185439), 'NUEVA CHAMPANAT': ('Condominio Nueva Champagnat', 185439),
 'PARQUE ROSARIO': ('Parque Rosario', 184917), 'HISTORIADOR MARIO GONGORA DEL CAMP': ('Historiador Mario Góngora del Campo', 185385),
 'HISTORIADOR MARIO GONGORA DEL CAMPO': ('Historiador Mario Góngora del Campo', 185385),
 'VALLES DE MACHALI': ('Valles de Machalí', 185207), 'PORTAL EL ABRA II ETAPA 2': ('Portal El Abra II, Etapa 2', 185158),
 'LOS BOLDOS': ('Los Boldos', 191130), 'ANDALUCIA': ('Condominio Andalucía', 191125),
 'GRAN AVENIDA': ('Condominio Gran Avenida', 191170), 'GRAN AVENIDA II': ('Condominio Gran Avenida II', 191172),
 'PORTAL LA COMPANIA': ('Portal La Compañía', 191243), 'BARRIO PINARES V': ('Barrio Pinares V', 191197),
 'LA HACIENDA': ('La Hacienda I', 191278), 'LA HACIENDA I': ('La Hacienda I', 191278),
 'VIVE SANTA CLARA': ('Vive Santa Clara', 195646), 'OLIVOS DE RENGO': ('Olivos de Rengo', 195841),
 'SANTA MARIA DE SAN FERNANDO VI REG': ('Santa María de San Fernando', 191245), 'SANTA MARIA DE SAN FERNANDO VI REGION': ('Santa María de San Fernando', 191245), 'SANTA MARIA DE SAN FERNANDO': ('Santa María de San Fernando', 191245),
 'ESTACION GRANEROS': ('Estación Graneros', 195842), 'LA LLANURA': ('La Llanura', 191131),
 'MIRADOR EL AGUILA ETAPA 1': ('Mirador El Águila Etapa 1', 191238), 'MIRADOR EL AGUILA ETAPA 2': ('Mirador El Águila Etapa 2', 191240),
 'LAS MERCEDES I': ('Las Mercedes I', 195735), 'GRANEROS LOTE 2A ETAPA 1': ('Graneros Lote 2A Etapa 1', 195706), 'LA VENDIMIA': ('La Vendimia', 195645),
 'CORREGIDOR ALVARO DE VILAGRA': ('Condominio Corregidor Álvaro de Vilagra', None),
 # Res. 1991
 'BARRIO PINARES VII': ('Barrio Pinares VII', 201288), 'BARRIO PINARES VI': ('Barrio Pinares VI', 201245), 'ALTO TRAPICHE': ('Alto Trapiche', 201316),
 'SANTA IGNACIA DE RENGO': ('Condominio Santa Ignacia de Rengo', 200650), 'PARQUE SAN JOSE': ('Condominio Parque San José', 201271),
 'LAS MERCEDES II': ('Las Mercedes II', 201325), 'LAS CASAS DE QUINTA II': ('Las Casas de Quinta II', 200439), 'ALTO LOS QUILOS': ('Alto Los Quilos', 201197),
 'PARQUE MAUQUE': ('Condominio Parque Mauque', 200782), 'BARRIO MAUQUE': ('Condominio Barrio Mauque', 201283),
 'SAMUEL ROMAN ROJAS II': ('Samuel Román Rojas II', 201321), 'VISTA CORDILLERA': ('Vista Cordillera', 201178), 'DON DAVID': ('Don David', 200612),
 'VIVE GRANEROS': ('Vive Graneros', 201330), 'BRISAS DEL VALLE': ('Condominio Brisas del Valle', 201053),
 'LIHUEN 3': ('Lihuen III', 201191), 'VISTA VALLE': ('Vista Valle', 201182), 'MOLINO BAQUEDANO': ('Molino Baquedano', 201348),
 'LOS ACACIOS I': ('Condominio Los Acacios I', 201461), 'PORTAL DEL VALLE I': ('Portal del Valle I', 201165),
 'ESCRITOR ANTONIO SKARMETA': ('Escritor Antonio Skarmeta', 201479), 'SANTA CATALINA II': ('Santa Catalina II', 201153),
}
UNNAMED626 = {256: 195620, 184: 195646, 225: 195785, 154: 195662, 96: 195765, 149: 195842}

wb = openpyxl.load_workbook(F19, data_only=True)
ws = wb.worksheets[0]
ev19 = []
for i, r in enumerate(ws.iter_rows(min_row=5, max_row=ws.max_row, values_only=True)):
    empresa, nombre, estado, com, cant, anio, nres, fecha, desc, link = r[1:11]
    if not nombre or not estado or cant in (None, ''): continue
    m = re.search(r'(?:Resoluci[oó]n[- ]|RESOL |Res\. Ex\. N° )(\d+)', link or '')
    res = int(m[1]) if m else None
    res_inferida = False
    d = fdate(fecha)
    if res is None and d == dt.date(2025, 11, 17):     # filas sin archivo: son parte de la Res. 1728 (misma fecha, "exímese de condiciones")
        res, res_inferida = 1728, True
    if res == 1967: d = dt.date(2024, 12, 24)           # tu base dice 04-01-2025; la Res. 1967 es del 24-12-2024 (según el Diario Oficial)
    if res == 1728: d = dt.date(2025, 11, 17)          # tu base arrastra fechas 18-25 nov por autollenado
    st = strip_acc(estado).upper()
    if st.startswith('SELECCION'): cat = 'sel'          # incluye «SELECCIONADOS - ANTERIOR RECHAZADOS»
    elif 'ELIMINADO' in st: cat = 'eliminado'
    elif 'ESPERA' in st: cat = 'esp'                    # «LISTA DE ESPERA» (Res. 1991)
    else: cat = 'no_sel'
    ev19.append(dict(i=i, empresa=empresa, nombre=nombre, estado_raw=re.sub(r'\s+', ' ', estado.strip()), com_raw=com.strip(),
                     viv=int(cant), res=res, res_col=nres, fecha=d, cat=cat, link=link, res_inferida=res_inferida,
                     eximido='EXIM' in st, reclamacion=('RECLAM' in st or 'ANTERIOR RECHAZADO' in st)))
print('DS19 eventos', len(ev19))

proj19 = OrderedDict()
for e in ev19:
    n = norm(e['nombre'])
    if n in UNNAMED626.keys() or (e['res'] == 626 and n in ('RANCAGUA', 'REQUINOA', 'MACHALI', 'GRANEROS')):
        code = UNNAMED626[e['viv']]
        disp = OFICIAL[code][0]
        key = norm(disp)
        refcode = code
    else:
        if n in NAME2PROJ: disp, refcode = NAME2PROJ[n]
        else:
            disp, refcode = tcase(e['nombre']), None
            aviso(f'Proyecto nuevo «{disp}» ({e["com_raw"]}, Res. {e["res"]}): no está en la tabla de códigos del generador; se muestra sin código ni correcciones oficiales.')
        key = norm(disp)
    e['key'] = key
    p = proj19.setdefault(key, dict(key=key, nombre=disp, codigo=refcode, eventos=[]))
    if refcode and e['fecha'] and (p.get('_f') is None or e['fecha'] >= p['_f']):
        p['codigo'] = refcode; p['_f'] = e['fecha']      # el código de proyecto cambia entre llamados: vale el de la resolución más reciente
    p['eventos'].append(e)

CORR = []
out19 = []
for key, p in proj19.items():
    evs = sorted(p['eventos'], key=lambda e: (e['fecha'], e['i']))
    last = evs[-1]
    # una «lista de espera» no quita una selección anterior: el proyecto sigue contando como seleccionado hasta que otra resolución diga lo contrario
    if last['cat'] == 'esp' and len(evs) > 1 and evs[-2]['cat'] == 'sel':
        last = evs[-2]
    cod = p['codigo']
    # el código oficial del último evento conocido
    off = OFICIAL.get(cod)
    if last['res'] == 115 and off and last['viv'] != off[2]:
        off = (off[0], off[1], last['viv'], off[3]); cod = None
    nombre = off[0] if off else p['nombre']
    com_ = off[1] if off else None
    ent_ = off[3] if off else ent(last['empresa'])
    viv_ = off[2] if off else last['viv']
    # correcciones frente a tu base
    base_viv = last['viv']; base_ent = ent(last['empresa']); base_com = last['com_raw']
    if off and viv_ != base_viv: CORR.append((nombre, 'viviendas', base_viv, viv_))
    if off and norm(base_ent).replace(' ', '') != norm(ent_).replace(' ', ''):
        CORR.append((nombre, 'entidad', base_ent, ent_))
    if com_ and strip_acc(com_).upper() != strip_acc(base_com).upper() and 'FERNANDO - RENGO' not in strip_acc(base_com).upper() and 'OTRAS' not in strip_acc(base_com).upper():
        CORR.append((nombre, 'comuna', comuna(base_com), com_))
    if off and norm(last['nombre']) != norm(nombre) and norm(last['nombre']) not in ('RANCAGUA', 'REQUINOA', 'MACHALI', 'GRANEROS'):
        CORR.append((nombre, 'nombre', tcase(last['nombre']), nombre))
    if not off: com_ = comuna(base_com) if 'OTRAS' not in strip_acc(base_com).upper() else 'Sin comuna informada'
    tl = []
    for e in evs:
        det = None
        if e['cat'] == 'eliminado':
            det = 'SERVIU solicitó su eliminación por no cumplir el plazo para suscribir convenio (Res. Ex. 426).'
        elif e['reclamacion'] and e['cat'] == 'sel':
            det = 'Selección por reclamación acogida'
        elif e['eximido'] and e['cat'] == 'sel':
            det = 'Seleccionado con exención de requisitos'
        elif e['cat'] == 'esp':
            det = 'Quedó en la lista de espera del llamado especial 2026; todavía no está seleccionado.'
        if e['res'] == 1991 and cod in P1991 and e['cat'] in ('sel', 'esp'):
            det = (det + ' ' if det else '') + f"Puntaje final {P1991[cod][0]}."
        tl.append(dict(fecha=iso(e['fecha']), res=e['res'], estado={'sel': 'Seleccionado', 'no_sel': 'No seleccionado', 'esp': 'Lista de espera', 'eliminado': 'Eliminado de la selección'}[e['cat']],
                       viv=e['viv'], detalle=det, inferida=e['res_inferida']))
    sel_evs = [e for e in evs if e['cat'] == 'sel']
    out19.append(dict(
        id=key.lower().replace(' ', '-'), nombre=nombre, comuna=com_, entidad=ent_, viviendas=viv_, codigo=cod,
        estado={'sel': 'Seleccionado', 'no_sel': 'No seleccionado', 'esp': 'Lista de espera', 'eliminado': 'Eliminado de la selección'}[last['cat']],
        cat=last['cat'], res=last['res'], fecha=iso(last['fecha']),
        anio_sel=(sel_evs[-1]['fecha'].year if (last['cat'] == 'sel' and sel_evs) else None),
        eximido=any(e['eximido'] for e in evs if e['cat'] == 'sel'), timeline=tl))
out19.sort(key=lambda x: (x['cat'] != 'sel', x['comuna'], x['nombre']))

# ---- llamado (año) de las resoluciones de tu base
LLAMADO = {1420: 2024, 1592: 2024, 1967: 2024, 115: 2024, 1728: 2025, 426: 2025, 626: 2025, 1991: 2026}
for p in out19:
    p['llamado'] = LLAMADO.get(p['res']) or int(p['fecha'][:4]); p['hist'] = False
    if p['res'] not in LLAMADO: aviso(f"La resolución {p['res']} no está en la tabla de llamados del generador; para «{p['nombre']}» uso el año de la resolución ({p['llamado']}).")
    nk_ = norm(p['nombre'])
    if nk_ in EXEN1991 and any(e['res'] == 1991 and e['estado'] == 'Seleccionado' for e in p['timeline']): p['nota'] = EXEN1991[nk_]
    if nk_ in NOTA1991: p['nota'] = NOTA1991[nk_]

# ---- proyectos de llamados anteriores (2021-2023) que no estaban en la base
# Fuente: nóminas oficiales MINVU (Res. 1519/2022, Res. 1761/2023 y 2064/2023, nómina post-apelaciones 2021).
# Vigencia/obra: resoluciones Seremi O'Higgins 157 y 248/2025 (inscripción de familias en obras con avance), 928/2025 y 391/2026,
# y la presentación CChC de próximos a término (19-11-2026).
S157 = "Figura en las resoluciones de la Seremi O'Higgins N° 157 y 248 de 2025, que abren inscripción de familias vulnerables en obras con avance."
S928 = "Figura en la resolución de la Seremi O'Higgins N° 928 de 2025, que abre inscripción de familias vulnerables en obras con avance."
Q = lambda f, r, viv, est='Seleccionado', det=None: dict(fecha=f, res=r, estado=est, viv=viv, detalle=det, inferida=False)
D19 = 'Selección publicada en el Diario Oficial el 19-10-2023'
HIST = [
 (172274, 'Parque Los Quilos', 'Machalí', 'Inmobiliaria Gamero SpA', 192, 2022, [Q('2022-11-09', 1519, 192)], 'En obra', S928 + " También figura en la resolución 391 de 2026."),
 (172266, 'Molinos del Abra 2', 'Requínoa', 'Inmobiliaria Gamero SpA', 166, 2022, [Q('2022-11-09', 1519, 166)], 'En obra', S928),
 (172213, 'Jardines del Valle', 'Rancagua', 'Constructora Oval Ltda.', 250, 2022, [Q('2022-11-09', 1519, 250)], 'En obra', S928 + " También figura en la resolución 391 de 2026."),
 (172200, 'Pintor Gustavo Cabello II', 'Rancagua', 'Inmobiliaria PY S.A.', 128, 2022, [Q('2022-11-09', 1519, 128)], 'En obra', S157),
 (177244, 'Parque Los Quilos 2', 'Machalí', 'Inmobiliaria Gamero SpA', 96, 2023, [Q('2023-10-19', 1761, 96, det=D19)], 'En obra', S928),
 (177242, 'Villa Renku II', 'Rengo', 'Constructora Malpo Ltda.', 273, 2023, [Q('2023-10-19', 1761, 273, det=D19)], 'En obra', S928),
 (177241, 'Portal El Abra II', 'Requínoa', 'Inmobiliaria e Inversiones Baker SpA', 181, 2023, [Q('2023-10-19', 1761, 181, det=D19)], 'En obra', S928),
 (177153, 'Parque Pehuén II', 'Rancagua', 'Inmobiliaria Monte San Lorenzo SpA', 140, 2023, [Q('2023-10-19', 1761, 140, det=D19)], 'En obra', S157),
 (177150, 'Parque Pehuén I', 'Rancagua', 'Inmobiliaria Monte San Lorenzo SpA', 140, 2023, [Q('2023-10-19', 1761, 140, det=D19)], None, "Seleccionado en el llamado 2023. No figura en las resoluciones de cupos de la Seremi consultadas, así que no tenemos dato de su avance de obra."),
 (177212, 'Barrio Pinares IV', 'Rancagua', 'Sociedad Constructora de Viviendas Económicas Pocuro SpA', 287, 2023, [Q('2023-10-19', 1761, 287, det=D19)], 'En obra', S157),
 (177250, 'Samuel Román Rojas', 'Rancagua', 'Inmobiliaria PY S.A.', 128, 2023, [Q('2023-10-19', 1761, 128, det=D19)], 'En obra', S157),
 (177234, 'Alto San Martín Etapa 2', 'Rengo', 'Inmobiliaria e Inversiones Baker SpA', 174, 2023, [Q('2023-10-19', 1761, 174, det=D19)], 'En obra', S157),
 (177126, 'Loteo Los Parronales', 'Nancagua', 'Inmobiliaria Acacios Ltda.', 130, 2023, [Q('2023-10-19', 1761, 130, 'No seleccionado'), Q('2023-12-12', 2064, 130, det='Selección por reclamación acogida')], 'En obra', S157),
 (165010, 'Parrones de Baquedano Etapa Norte', 'Rancagua', 'Inmobiliaria San Ramón I SpA', 258, 2021, [dict(fecha='2021-11-23', res=None, res_txt='Nómina post-apelaciones 2021', estado='Seleccionado', viv=258, detalle='Llamado nacional 2021, 1° y 2° cierre', inferida=False)], None, "Seleccionado en el llamado 2021. Figura entre los próximos a término en la presentación del 19-11-2026."),
]
for cod, nom, com, ent_, viv, ll, tl, obra, nota in HIST:
    last = tl[-1]
    out19.append(dict(id=re.sub(r'\W+', '-', norm(nom + ' ' + com)).lower(), nombre=nom, comuna=com, entidad=ent_, viviendas=viv, codigo=cod,
        estado='Seleccionado', cat='sel', res=last['res'], res_txt=last.get('res_txt'), fecha=last['fecha'], anio_sel=int(last['fecha'][:4]), eximido=False,
        timeline=tl, llamado=ll, hist=True, obra=obra, nota=nota))
out19.sort(key=lambda x: (x['cat'] != 'sel', x['comuna'], x['nombre']))
sel = [p for p in out19 if p['cat'] == 'sel']
print('DS19 proyectos', len(out19), '| seleccionados vigentes', len(sel), '| viviendas', sum(p['viviendas'] for p in sel),
      '| no sel', sum(p['cat'] == 'no_sel' for p in out19), '| eliminados', sum(p['cat'] == 'eliminado' for p in out19))

# ================================================================== sin inicio / término
wb = openpyxl.load_workbook(FSI, data_only=True)
PROG = {'FSEV': ('DS49', 'FSEV'), 'PHR': ('DS10', 'PHR'), 'PIST': ('DS19', 'PIST')}
sin = []
for r in wb['Proyectos sin inicio'].iter_rows(min_row=2, values_only=True):
    if not r[0]: continue
    n, prog, com, nom, entd, viv, fini, obs = r[:8]
    sin.append(dict(n=int(n), programa=PROG[prog][0], sigla=prog, comuna=comuna(com), nombre=tcase(nom), entidad=ent(entd), viviendas=int(viv),
                    inicio=iso(fini.date()), obs=re.sub(r'[ \t]+', ' ', obs).strip()))
ter = []
for r in wb['Próximos a término'].iter_rows(min_row=2, values_only=True):
    if not r[0]: continue
    n, prog, nom, entd, com, viv, mes, av, obs = r[:9]
    ter.append(dict(n=int(n), programa=prog, nombre=tcase(nom), entidad=ent(entd), comuna=comuna(com), viviendas=int(viv), mes=mes,
                    avance=round(float(av), 4), obs=obs))
print('sin inicio:', len(sin), 'proyectos,', sum(s['viviendas'] for s in sin), 'viviendas | término:', len(ter), 'proyectos,', sum(t['viviendas'] for t in ter), 'viviendas')

# ---- cruces por nombre + comuna
def link_sin(prog_key, nombre, com):
    return (norm(nombre), norm(com))
idx_sin = {(norm(s['nombre']), norm(s['comuna'])): s for s in sin}
idx_ter = {(norm(t['nombre']), norm(t['comuna'])): t for t in ter}
for p in proy49.values():
    k = (norm(p['nombre']), norm(p['comuna']))
    p['sin_inicio'] = idx_sin.get(k, {}).get('inicio'); p['sin_inicio_viv'] = idx_sin.get(k, {}).get('viviendas')
    t = idx_ter.get(k)
    p['termino'] = dict(mes=t['mes'], avance=t['avance']) if t else None
for p in out19:
    k = (norm(p['nombre']), norm(p['comuna']))
    s = idx_sin.get(k); t = idx_ter.get(k)
    p['sin_inicio'] = s['inicio'] if s and p['cat'] == 'sel' else None
    p['termino'] = dict(mes=t['mes'], avance=t['avance']) if t and p['cat'] == 'sel' else None
for s in sin:
    s['cruce'] = None
for p in out19:
    if p['sin_inicio']: print('cruce DS19→sin inicio:', p['nombre'], p['comuna'], p['sin_inicio'])
    if p['termino']: print('cruce DS19→término:', p['nombre'], p['comuna'], p['termino'])
for p in proy49.values():
    if p['sin_inicio']: print('cruce DS49→sin inicio:', p['nombre'], p['comuna'], p['sin_inicio'], p['sin_inicio_viv'], 'vs', p['viviendas'])
    if p['termino']: print('cruce DS49→término:', p['nombre'], p['comuna'], p['termino'])
for s in sin:
    f19 = any((norm(p['nombre']), norm(p['comuna'])) == (norm(s['nombre']), norm(s['comuna'])) for p in out19)
    f49 = any((norm(p['nombre']), norm(p['comuna'])) == (norm(s['nombre']), norm(s['comuna'])) for p in proy49.values())
    s['en_base'] = 'DS19' if f19 else ('DS49' if f49 else None)
    print('sin inicio', s['programa'], s['nombre'], s['comuna'], '→ en base:', s['en_base'])
for t in ter:
    f19 = any((norm(p['nombre']), norm(p['comuna'])) == (norm(t['nombre']), norm(t['comuna'])) for p in out19)
    f49 = any((norm(p['nombre']), norm(p['comuna'])) == (norm(t['nombre']), norm(t['comuna'])) for p in proy49.values())
    t['en_base'] = 'DS19' if f19 else ('DS49' if f49 else None)

print('\nCORRECCIONES frente a tu base:')
seen = set()
for c in CORR:
    if c in seen: continue
    seen.add(c); print('  ', c)

data = dict(
    meta=dict(actualizado=dt.datetime.now(ZoneInfo('America/Santiago')).date().isoformat(), fuente_sin_inicio='Presentación CChC del 19-11-2026'),
    coord=COORD,
    ds49=dict(proyectos=[dict(id=re.sub(r'\W+', '-', norm(p['nombre'] + ' ' + p['comuna'])).lower(), **p) for p in proy49.values()]),
    ds19=dict(proyectos=out19),
    sin_inicio=sin, termino=ter,
)
d = data

# ================================================================== enlaces, ubicaciones y textos
B='https://www.minvu.gob.cl/wp-content/uploads/2026/03/'
RES={1420:B+'Res.-Ex.-N%C2%B0-1420-DO-26.09.2024.pdf',115:B+'Res.-Ex.-N%C2%B0-115-DO.pdf',
 1728:B+'Res.-Ex.1728-2025_PUBLICACION-D.O._DS.19_SELECCION-LLAMADO-NAC-2025.pdf',
 426:B+'Resex-426-2026-Apelaciones-1er-Cierre.pdf',
 626:B+'D.O.-Res-Ex-N%C2%B0626-Seleccion-2do-Cierre-Llamado-Nac-2026.pdf'}
FALL='https://www.minvu.gob.cl/beneficio/vivienda/subsidio-de-integracion-social-y-territorial-ds19/'
M='https://www.minvu.gob.cl/wp-content/uploads/'
q=urllib.parse.quote
# --- DS19: resoluciones/nóminas con PDF oficial verificado (HTTP 200 + %PDF)
RES.update({1519:M+'2019/05/Resolucion-1519-EXENTA_14-NOV-2022.pdf',
 1761:M+'2026/03/Nominas-para-seleccion-2023-Res-1761.pdf',
 2064:M+'2026/03/Resex-2064-2023-D.O-18-12-2023.pdf',
 'N2021':M+'2021/03/Nominas-Llamado-Nacional-2021-DS-19-Post-Apelaciones.pdf',
 1991:'resoluciones/Res-Ex-1991-DS19-2026.pdf'})  # PDF propio en el repositorio (carpeta resoluciones)
# --- DS49: resoluciones de selección con PDF oficial verificado
U49={763:'2024/03/R-763.pdf',1138:'2024/03/R-1138.pdf',1450:'2024/03/R-1450.pdf',1601:'2024/03/R.-1601.pdf',2024:'2024/03/R-2024.pdf',
 272:'2024/03/R-272.pdf',248:'2024/03/R.-248.pdf',1209:'2025/03/R.-1209.pdf',1210:'2025/03/R.-1210.pdf',1568:'2025/03/R.-1568.pdf',
 2070:'2025/03/R.-2070.pdf',2068:'2025/03/R-2068.pdf',581:'2025/03/R-581.pdf',1343:'2025/03/R.-1343.pdf',1366:'2024/04/1366-R..pdf',
 186:'2024/03/Res-Ex-186-del-03-02-2025-Seleccion-Cierre-de-Diciembre-Llamado-Dos-Fases-RE-320-de-2024.pdf',
 1116:'2025/03/Res-Ex-1116-11-08-2025-Seleccion-Llamado-Dos-Fases-2025-cierre-mayo.pdf',
 1352:'2025/03/Res-Ex-1352-de-24-09-2025-Modifica-Res-249-y-Seleccion-Llamado-Dos-Fases-2025-cierre-julio.pdf',
 1049:'2026/05/R-1049.pdf',1502:'2026/05/R-1502.pdf',1958:'2026/05/R-1958.pdf'}
U49={k:M+q(v,safe='/.-_') for k,v in U49.items()}
WEB=[('Baker','https://ibaker.cl'),('Pocuro','https://pocuro.cl'),('Inmobiliaria PY','https://py.cl'),('Club Catalina PY','https://py.cl'),('PY S.A.','https://py.cl')]

G="Sitio de Gamero: mapa incrustado en la página del proyecto."
OSM="OpenStreetMap (búsqueda por nombre del condominio)."
LOC={172274:(-34.167442,-70.644038,G,'alta'),177244:(-34.167442,-70.644038,G,'alta'),
 172266:(-34.281797,-70.832186,G,'alta'),
 185490:(-34.166543,-70.774477,"Sitio de Gamero (proyecto «Vista Cantilla»).",'probable'),
 177241:(-34.2792496,-70.8210994,OSM,'media'),185158:(-34.2792496,-70.8210994,OSM,'media'),
 177242:(-34.3883465,-70.8549848,OSM,'referencial'),
 177150:(-34.1522095,-70.7050245,OSM,'media'),177153:(-34.1522095,-70.7050245,OSM,'media'),184764:(-34.1522095,-70.7050245,OSM,'media')}
NOTAL={'probable':"Coincidencia probable: el nombre comercial no figura en las nóminas.",'media':"Punto aproximado del condominio.",'referencial':"Punto referencial; verificar en terreno.",'alta':''}
WEBCOD={172274:'https://igamero.cl/parque-los-quilos-machali/',177244:'https://igamero.cl/parque-los-quilos-machali/',
 172266:'https://igamero.cl/molinos-del-abra-requinoa/',185490:'https://igamero.cl/vista-cantilla-rancagua/'}
def sa(s): return ''.join(c for c in unicodedata.normalize('NFD',s) if unicodedata.category(c)!='Mn').upper()
def nk(s): return re.sub(r'[^A-Z0-9]+',' ',sa(s)).strip()
def gsearch(t): return 'https://www.google.com/search?q='+q(t)
ter={(nk(t['nombre']),nk(t['comuna'])):t for t in d['termino']}
for p in d['ds19']['proyectos']:
    p['cat']={'eliminado':'eli'}.get(p['cat'],p['cat'])
    for e in p['timeline']:
        key=e['res'] if e['res'] else 'N2021'
        e['url']=RES.get(key,'')
        e['buscar']=gsearch(f"Resolución exenta {e['res']} Ministerio de Vivienda y Urbanismo DS19 proyectos seleccionados") if e['res'] else ''
    last=p['timeline'][-1]
    p['res_url']=last['url']; p['res_buscar']=last['buscar']
    p['buscar']=gsearch(f"{p['nombre']} {p['comuna']} proyecto vivienda DS19 integración social")
    p['web']=WEBCOD.get(p['codigo'],'')
    if not p['web']:
        for k,u in WEB:
            if k in p['entidad']: p['web']=u; break
    p.setdefault('obra',None); p.setdefault('res_txt',None)
    if p['codigo'] in LOC:
        la,lo,src,cf=LOC[p['codigo']]; p['loc']=dict(lat=la,lng=lo,src=src,conf=cf,nota=NOTAL[cf])
    if p['codigo']==185490:
        p['alias']='La Vista Cantillana / Vista Cantilla'
        p['nota']="Probable nombre comercial: «La Vista Cantillana» (Inmobiliaria Gamero, Rancagua). No aparece con ese nombre en las nóminas; la asociación se basa en el sitio de Gamero y en la comuna y la entidad."
    t=ter.get((nk(p['nombre']),nk(p['comuna'])))
    if t and p['cat']!='sel':
        p['nota']=f"En la base figura como «{p['estado'].lower()}» en su última resolución, pero aparece entre los próximos a término ({t['mes']} 2026). Probablemente fue seleccionado en un llamado anterior; conviene revisarlo."
for p in d['ds49']['proyectos']:
    for e in p['eventos']:
        n=int(re.search(r'(\d+)',e['res'].split('N°')[1])[1])
        e['url']=U49.get(n,'')
        e['buscar']=gsearch(f"Resolución exenta {n} {e['fecha'][:4]} Ministerio de Vivienda y Urbanismo DS49 selección")
    p['buscar']=gsearch(f"{p['nombre']} {p['comuna']} proyecto vivienda DS49")
    p['res_urls']=[ (e['res'].replace('Res. Ex. ',''),e['url'] or e['buscar'],bool(e['url'])) for e in p['eventos']]
# correcciones menores de entidad en la presentación (nómina oficial dice Baker)
for s in d['sin_inicio']:
    if s['entidad']=='Inmobiliaria Baler': s['entidad']='Inmobiliaria Baker'
# ================================================================== salida
payload = json.dumps({k: d[k] for k in ('meta', 'coord', 'ds49', 'ds19', 'sin_inicio', 'termino')}, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
open('datos.js', 'w', encoding='utf-8').write('window.HUB_DATA=' + payload + ';\n')
n49 = d['ds49']['proyectos']
resumen = [f"Datos al {d['meta']['actualizado']}",
           f"DS49: {len(n49)} proyectos, {sum(x['viviendas'] for x in n49)} viviendas, {sum(x['familias'] for x in n49)} familias, {sum(len(x['eventos']) for x in n49)} selecciones",
           f"DS19: {len(d['ds19']['proyectos'])} proyectos en nóminas",
           f"Sin inicio: {len(d['sin_inicio'])} | Próximos a término: {len(d['termino'])}",
           f"Archivos usados: {os.path.basename(F49)} | {os.path.basename(F19)} | {os.path.basename(FSI)}", '']
resumen += ['CORRECCIONES aplicadas frente a los Excel (nombres, entidades, comunas):'] + ['  - ' + ' | '.join(map(str, c)) for c in seen] + ['']
resumen += ['AVISOS:'] + (['  - ' + a for a in AVISOS] if AVISOS else ['  (ninguno)'])
open('registro_actualizacion.txt', 'w', encoding='utf-8').write('\n'.join(resumen) + '\n')
print('\n'.join(resumen))
