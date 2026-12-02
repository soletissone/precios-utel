# -*- coding: utf-8 -*-
"""
Build de la calculadora internacional UTEL.

Toma los 3 CSV de datos_trabajo/ (copiados desde Downloads) y genera, para
cada uno de los 7 paises internacionales, un archivo autocontenido en
internacional/<slug>/index.html con SOLO los datos de ese pais embebidos.

Re-ejecutable: al reemplazar los CSV en datos_trabajo/ y volver a correr
este script, se regeneran los 7 archivos con los datos nuevos.

NO toca Documents/precios-utel/index.html (Mexico, produccion).
"""
import argparse
import csv
import datetime
import json
import os
import re

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATOS_DIR = os.path.join(BASE_DIR, 'datos_trabajo')
TEMPLATE_PATH = os.path.join(BASE_DIR, 'templates', 'internacional_template.html')
OUT_DIR = os.path.join(BASE_DIR, 'internacional')

CONSOLIDADO_CSV = os.path.join(DATOS_DIR, 'consolidado_programas.csv')
RESUMEN_CSV = os.path.join(DATOS_DIR, 'resumen_precios_internacional.csv')
ACCESORIOS_CSV = os.path.join(DATOS_DIR, 'precio_accesorios.csv')
# Fechas de inicio por campus. Se genera desde el Excel "CONFIGURACIÓN DE FECHAS"
# (la misma base de la que salen las fechas de México) con:
#   python scripts/build_internacional.py --fechas "ruta/CONFIGURACIÓN DE FECHAS.xlsx"
FECHAS_CSV = os.path.join(DATOS_DIR, 'fechas_inicio.csv')

BUILD_VERSION = '2026070801'

# slug, nombre para mostrar, clave de acceso, nombre exacto en columna "Pais" del CSV de precios,
# y nombre exacto de columna en el bloque de accesorios (grupo de a 3: Lic/Maestria/Doctorado)
# campus = cod_campus del Excel de fechas (México es UTL)
PAISES = [
    {'slug': 'peru',         'nombre': 'Perú',           'csv_pais': 'Peru',         'campus': 'PER'},
    {'slug': 'colombia',     'nombre': 'Colombia',       'csv_pais': 'Colombia',     'campus': 'COL'},
    {'slug': 'ecuador',      'nombre': 'Ecuador',        'csv_pais': 'Ecuador',      'campus': 'ECU'},
    {'slug': 'r-dominicana', 'nombre': 'República Dominicana', 'csv_pais': 'R.Dominicana', 'campus': 'DOM'},
    {'slug': 'el-salvador',  'nombre': 'El Salvador',    'csv_pais': 'El Salvador',  'campus': 'SAL'},
    {'slug': 'guatemala',    'nombre': 'Guatemala',      'csv_pais': 'Guatemala',    'campus': 'GUA'},
    {'slug': 'usa',          'nombre': 'Estados Unidos', 'csv_pais': 'USA',          'campus': 'USA'},
]

# Orden de columnas en el CSV de accesorios: Mexico, Peru, Colombia, Ecuador,
# Dominicana, Salvador, Guatemala, USA -- en grupos de 3 (Lic, Maestria, Doctorado)
ACCESORIOS_PAIS_ORDEN = ['Mexico', 'Peru', 'Colombia', 'Ecuador', 'Dominicana', 'Salvador', 'Guatemala', 'USA']
CSV_PAIS_TO_ACC_COL = {
    'Peru': 'Peru',
    'Colombia': 'Colombia',
    'Ecuador': 'Ecuador',
    'R.Dominicana': 'Dominicana',
    'El Salvador': 'Salvador',
    'Guatemala': 'Guatemala',
    'USA': 'USA',
}

# Mapeo id interno -> (grupo mostrado, nombre mostrado, nombre de fila en el CSV de accesorios)
ACCESORIOS_DEF = [
    ('tit',                'Titulación',    'Titulación',           'Tit'),
    ('titulo50',           'Titulación',    'Título 50%',           'Título 50%'),
    ('welbe',              'Bienestar',     'Welbe',                'Welbe'),
    ('welbe_premium',      'Bienestar',     'Welbe Premium',        'Welbe Premium'),
    ('asistencia_plus',    'Bienestar',     'Asistencia Plus',      'Asistencia Plus'),
    ('sesiones_ejecutivas','Experiencia',   'Sesiones Ejecutivas',  'Sesiones Ejecutivas'),
    ('hibridas',           'Experiencia',   'Híbridas',             'Híbridas'),
    ('senior_mayor',       'Experiencia',   'Senior/Mayor',         'Senior/Mayor'),
    ('utel_joven',         'Experiencia',   'Utel Jóven',           'Utel Jóven'),
    ('utel_x',             'Plataforma',    'Utel x',               'Utel x'),
    ('ucamp',              'Plataforma',    'U-Camp',               'U generico'),  # ver nota abajo
    ('cambridge',          'Idioma',        'Cambridge',            'Cambridge'),
    ('voxy',               'Idioma',        'Voxy',                 'Voxy'),
    ('duolingo',           'Idioma',        'Duolingo',             'Duolingo'),
    ('utel_ingles',        'Idioma',        'Utel en Inglés',       'Utel en Ingles'),
    ('coursera',           'Certificación', 'Coursera',             'Coursera'),
    ('facebook',           'Certificación', 'Facebook',             'Facebook'),
    ('cifal',              'Certificación', 'Cifal Ciberseguridad', 'Cifal Ciberseguridad'),
    ('microsoft',          'Certificación', 'Microsoft',            'Microsoft'),
    ('tableau',            'Certificación', 'Tableau',              'Tableau'),
    ('gcloud',             'Certificación', 'Google Cloud',         'Google Cloud'),
    ('gads',               'Certificación', 'Google Ads',           'Google Ads'),
    ('legal',              'Certificación', 'Legaltech',            'Legaltech'),
    ('platzi',             'Certificación', 'Platzi',               'Platzi'),
]
# Nota: "U generico" fue reemplazado por "U-Camp" segun Reglas.csv ("U-Camp es el
# unico accesorio de plataforma, se elimino U Generico"). Como el CSV de accesorios
# todavia trae la fila "U generico", la usamos como fuente de precio para U-Camp.

NIVELES_VALIDOS = ('Licenciatura', 'Maestria', 'Doctorado')

UCAMP_PROGRAMAS = [
    "LICENCIATURA EN INGENIERÍA INDUSTRIAL",
    "LICENCIATURA EN INGENIERÍA EN SISTEMAS COMPUTACIONALES",
    "LICENCIATURA EN INGENIERÍA INDUSTRIAL Y ADMINISTRACIÓN",
    "LICENCIATURA EN INGENIERÍA EN LOGÍSTICA Y TRANSPORTE",
    "LICENCIATURA EN INTELIGENCIA ARTIFICIAL",
    "LICENCIATURA EN INGENIERÍA EN ENERGÍAS RENOVABLES",
    "LICENCIATURA EN INGENIERÍA EN DESARROLLO DE SOFTWARE",
    "LICENCIATURA EN SEGURIDAD INFORMÁTICA",
    "LICENCIATURA EN INTELIGENCIA ARTIFICIAL APLICADA A NEGOCIOS, INDUSTRIA Y AUTOMATIZACIÓN",
    "Licenciatura en Ética y Gobernanza de la Inteligencia Artificial",
    "Licenciatura en Ciberseguridad y Riesgos en Inteligencia Artificial",
    "Licenciatura en Innovación y Emprendimiento con Inteligencia Artificial",
    "Licenciatura en Inteligencia Artificial en Educación",
    "Licenciatura en Ingeniería en Ciencias de Datos e Inteligencia Analítica",
    "Licenciatura en Ingeniería en Programación en la Nube",
    "Licenciatura en Software para Entretenimiento Digital",
    "Licenciatura en Ingeniería en Sistemas Inteligentes",
    "Licenciatura en Ingeniería en Tecnología de Videojuegos y Realidad Virtual",
    "Licenciatura en Comercio Electrónico y Negocios Digitales",
    "Licenciatura en Tecnologías Interactivas y Virtuales",
    "Licenciatura en Ingeniería Ambiental",
    "Licenciatura en Ingeniería Robótica",
]
UCAMP_PROGRAMAS_LOWER = set(p.lower() for p in UCAMP_PROGRAMAS)


def norm_nivel(nivel):
    nivel = (nivel or '').strip()
    if nivel in ('Licenciaturas',):
        return 'Licenciatura'
    if nivel in ('Maestrias',):
        return 'Maestria'
    return nivel


def norm_tier(tipo_promo):
    """Normaliza el TIPO DE PROMO a uno de los tiers validos, o None si no aplica."""
    t = (tipo_promo or '').strip()
    t_up = t.upper()
    # normalizar typo Princing -> Pricing
    t_up = t_up.replace('PRINCING', 'PRICING')
    if t_up in ('PRICING ALTO', 'PRICING BAJO', 'PRICING MEDIO'):
        return t_up.title().replace('Alto', 'Alto').replace('Bajo', 'Bajo').replace('Medio', 'Medio')
    return None


def norm_tier_display(t_up):
    mapping = {
        'PRICING ALTO': 'Pricing Alto',
        'PRICING BAJO': 'Pricing Bajo',
        'PRICING MEDIO': 'Pricing Medio',
    }
    return mapping.get(t_up)


# -------------------- 1) LEER CATALOGO DE PROGRAMAS --------------------

def leer_catalogo():
    """Devuelve lista de dicts: {nombre, nivel, tier, ucamp}
    Excluye Diplomado/Especialidad y filas de alianzas especiales (UNICA, UVE,
    UNAG, CECIP, Arquitectura, Ing robotica, Arquitectura de software,
    CIE DAT E IA...) que no tienen precio en la grilla internacional.

    Doctorado es especial: el tier que se usa para el join de precios NO es
    Pricing Alto/Medio/Bajo sino "Doc. Educacion" / "Resto de los Doc."
    (ver TODO abajo, asuncion a confirmar con Sole).
    """
    incluidos = []
    excluidos_total = 0
    excluidos_detalle = {}

    with open(CONSOLIDADO_CSV, encoding='utf-8-sig', newline='') as f:
        reader = csv.reader(f)
        rows = list(reader)

    data_rows = rows[1:]  # fila 0 es encabezado

    for row in data_rows:
        if len(row) < 5:
            continue
        nivel_raw = row[1].strip()
        nombre = row[3].strip()
        tipo_promo_raw = row[4].strip()

        if not nombre:
            continue

        nivel = norm_nivel(nivel_raw)

        if nivel not in NIVELES_VALIDOS:
            excluidos_total += 1
            excluidos_detalle[nivel_raw] = excluidos_detalle.get(nivel_raw, 0) + 1
            continue

        if nivel == 'Doctorado':
            tier_up = (tipo_promo_raw or '').strip().upper().replace('PRINCING', 'PRICING')
            if tier_up not in ('PRICING ALTO', 'PRICING MEDIO', 'PRICING BAJO'):
                # alianzas especiales de doctorado (UNAG, CIE DAT E IA...)
                excluidos_total += 1
                key = 'Doctorado (alianza: %s)' % tipo_promo_raw
                excluidos_detalle[key] = excluidos_detalle.get(key, 0) + 1
                continue
            # TODO confirmar con Sole: "DOCTORADO EN EDUCACIÓN" usa tier
            # "Doc. Educacion"; todos los demas doctorados con tier
            # Alto/Medio/Bajo usan "Resto de los Doc."
            if nombre.strip().upper() == 'DOCTORADO EN EDUCACIÓN':
                tier_final = 'Doc. Educacion'
            else:
                tier_final = 'Resto de los Doc.'
        else:
            tier_final = norm_tier(tipo_promo_raw)
            if tier_final is None:
                excluidos_total += 1
                key = '%s (alianza: %s)' % (nivel, tipo_promo_raw)
                excluidos_detalle[key] = excluidos_detalle.get(key, 0) + 1
                continue

        incluidos.append({
            'nombre': nombre,
            'nivel': nivel,
            'tier': tier_final,
            # pricing Alto/Medio/Bajo del programa; la calculadora lo usa cuando
            # el pais no tiene la categoria de 'tier' (ej. Doc. Educacion)
            'tierBase': norm_tier(tipo_promo_raw),
            # clave de México (ej. UTLLICFFED); sin las 3 letras de campus identifica
            # al programa en el Excel de fechas de cualquier país
            'clave': row[12].strip() if len(row) > 12 else '',
        })

    return incluidos, excluidos_total, excluidos_detalle


# -------------------- 2) LEER GRILLA DE PRECIOS INTERNACIONAL --------------------

def norm_promo_grid(s):
    s = (s or '').strip()
    s_norm = re.sub(r'(?i)princing', 'Pricing', s)
    return s_norm


def parse_money(s):
    s = (s or '').strip()
    if s == '' or s.upper() == 'N/A':
        return None
    s = s.replace('$', '').strip()
    s = s.replace(',', '')
    # En la hoja de accesorios, Colombia usa "." como separador de miles
    # (ej. "$106.900" = 106900, no 106.9). Como en este negocio no hay
    # precios con centavos, cualquier ".XXX" (punto seguido de 3 digitos)
    # se interpreta como separador de miles, no como decimal.
    s = re.sub(r'\.(\d{3})\b', r'\1', s)
    try:
        if '.' in s:
            return float(s)
        return int(s)
    except ValueError:
        return None


def leer_grilla_precios():
    """Devuelve dict: csv_pais -> lista de filas
    {nivel, jornada, tier, antiguedad, pagos:[...], nombrePaquete, precioLista}

    Detecta claves duplicadas (mismo pais+nivel+jornada+tier+antiguedad con
    valores distintos) y las excluye del resultado (se resuelven como
    "no disponible" en la UI en vez de adivinar cual es la correcta).
    """
    with open(RESUMEN_CSV, encoding='utf-8-sig', newline='') as f:
        reader = csv.reader(f)
        rows = list(reader)

    header = rows[1]
    data = rows[2:]

    todos_por_pais = {}
    for row in data:
        if len(row) < 15:
            continue
        pais = row[0].strip()
        if pais not in CSV_PAIS_TO_ACC_COL:
            continue
        nivel = norm_nivel(row[1].strip())
        jornada = row[2].strip()
        tier_raw = norm_promo_grid(row[4])
        tier_up = tier_raw.upper()
        antig = row[5].strip()

        # tier tal cual aparece en la grilla, pero normalizando el typo Princing->Pricing
        # y dejando pasar los tiers especiales de Doctorado / Colombia
        if tier_up in ('PRICING ALTO', 'PRICING MEDIO', 'PRICING BAJO'):
            tier = norm_tier_display(tier_up)
        else:
            tier = tier_raw  # "Doc. Educacion", "Resto de los Doc.", "Pricing Especial", etc.

        pagos_raw = row[6:11]
        pagos = [parse_money(p) for p in pagos_raw]
        if any(p is None for p in pagos):
            # fila incompleta, no se puede armar tabla de pagos confiable
            continue
        nombre_paquete = row[11].strip() if len(row) > 11 else ''
        precio_lista = parse_money(row[14]) if len(row) > 14 else None

        # "EQUSA" = Titulo con equivalencia en USA (confirmado por Sole). Aparece
        # como un fragmento dentro del codigo de "Nombre paquete" (no hay columna
        # propia). Se trata como una dimension mas del join, igual que Jornada o
        # Antiguedad: si para una misma combinacion existen ambas variantes
        # (con y sin EQUSA), la UI ofrece un selector; si solo existe una, se usa
        # directo sin preguntar.
        equsa = 'EQUSA' in nombre_paquete.upper()

        key = (nivel, jornada, tier, antig, equsa)
        todos_por_pais.setdefault(pais, {}).setdefault(key, []).append({
            'nivel': nivel,
            'jornada': jornada,
            'tier': tier,
            'antiguedad': antig,
            'equsa': equsa,
            'pagos': pagos,
            'nombrePaquete': nombre_paquete,
            'nombreEscalonado': row[12].strip() if len(row) > 12 else '',
            # col T "Nombre escalonado con titulo": variante del escalonado cuando se suma Titulacion
            'escalonadoConTitulo': row[19].strip() if len(row) > 19 else '',
            'precioLista': precio_lista,
        })

    resultado = {}
    ambiguas_por_pais = {}
    for pais, grupos in todos_por_pais.items():
        filas_ok = []
        ambiguas = 0
        for key, filas in grupos.items():
            if len(filas) == 1:
                filas_ok.append(filas[0])
            else:
                # combinacion ambigua en la fuente (mismo join key, precios
                # distintos) -> no se adivina, se omite. La UI mostrara
                # "No disponible para esta combinacion" para esta llave.
                ambiguas += 1
        resultado[pais] = filas_ok
        ambiguas_por_pais[pais] = ambiguas

    return resultado, ambiguas_por_pais


# -------------------- 3) LEER ACCESORIOS --------------------

def leer_accesorios():
    """Devuelve dict: csv_pais -> lista de accesorios con precio (id, grupo,
    nombre, precios:{nivel: valor}). Si TODOS los valores de un pais estan
    vacios, la lista queda vacia (la UI mostrara "proximamente")."""
    with open(ACCESORIOS_CSV, encoding='utf-8-sig', newline='') as f:
        reader = csv.reader(f)
        rows = list(reader)

    # fila 0: nombres de pais cada 3 columnas (col 2 = inicio Mexico, etc.)
    fila_paises = rows[0]
    fila_niveles = rows[1]  # Licenciatura/Maestria/Doctorado repetido

    # localizar el rango de columnas de cada pais
    col_ranges = {}  # pais -> (col_lic, col_mae, col_doc)
    i = 2
    idx_pais = 0
    while i < len(fila_paises) and idx_pais < len(ACCESORIOS_PAIS_ORDEN):
        pais_nombre = ACCESORIOS_PAIS_ORDEN[idx_pais]
        col_ranges[pais_nombre] = (i, i + 1, i + 2)
        i += 3
        idx_pais += 1

    # indexar filas de accesorios por nombre-de-fila (columna 1)
    filas_por_nombre = {}
    for row in rows[2:]:
        if len(row) < 2:
            continue
        nombre_fila = row[1].strip()
        if not nombre_fila:
            continue
        filas_por_nombre[nombre_fila] = row

    resultado = {}
    for csv_pais, acc_col_name in CSV_PAIS_TO_ACC_COL.items():
        col_lic, col_mae, col_doc = col_ranges[acc_col_name]
        lista = []
        for (acc_id, grupo, nombre, nombre_fila_csv) in ACCESORIOS_DEF:
            row = filas_por_nombre.get(nombre_fila_csv)
            if row is None:
                continue
            precios = {}
            for nivel, col in (('Licenciatura', col_lic), ('Maestria', col_mae), ('Doctorado', col_doc)):
                val = None
                if col < len(row):
                    val = parse_money(row[col])
                # "N/A" (o celda vacia) = no se ofrece ese accesorio para ese
                # pais+nivel -> no se agrega la clave, y la UI no muestra el
                # boton (igual que Mexico trata sus "N/A"). Solo se guarda si
                # hay un valor real (incluido $0, ej. Voxy gratis).
                if val is not None:
                    precios[nivel] = val
            lista.append({
                'id': acc_id,
                'grupo': grupo,
                'nombre': nombre,
                'precios': precios,
                # Incluidos en todos los paquetes internacionales: no se cobran aparte.
                # Voxy (ver Reglas.csv), Platzi y Asistencia Plus.
                'incluido': acc_id in ('voxy', 'platzi', 'asistencia_plus'),
                # Titulacion ya esta dentro del precio internacional: arranca seleccionada
                # sin sumar, y si el asesor la quita se resta de todos los pagos.
                'enPrecio': acc_id == 'tit',
                # Por ahora la titulacion es obligatoria: no se puede quitar. Poner False
                # para que el asesor pueda destildarla (y se reste de los pagos).
                'obligatorio': acc_id == 'tit',
                })
        resultado[csv_pais] = lista

    return resultado


# -------------------- 4) FECHAS DE INICIO --------------------

def generar_fechas_csv(xlsx_path):
    """Lee el Excel de configuracion de fechas (columnas: cod_campus, cod_nivel,
    cod_programa, periodo, parte periodo, nombre campus, nivel, nombre programa,
    fecha inicio, fecha fin) y guarda en FECHAS_CSV las fechas de inicio futuras
    de los campus internacionales, por programa sin prefijo de campus."""
    import openpyxl
    campus = set(p['campus'] for p in PAISES)
    hoy = datetime.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    fechas = {}
    ws = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True).worksheets[0]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if len(r) < 9 or r[0] not in campus or not r[2]:
            continue
        f = r[8]
        if not isinstance(f, datetime.datetime) or f < hoy:
            continue
        fechas.setdefault((r[0], str(r[2])[3:]), set()).add(f.date())
    with open(FECHAS_CSV, 'w', encoding='utf-8', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(['campus', 'programa', 'fecha_inicio'])
        for (c, prog) in sorted(fechas):
            for d in sorted(fechas[(c, prog)]):
                w.writerow([c, prog, d.strftime('%d/%m/%Y')])
    print('Fechas de inicio:', sum(len(v) for v in fechas.values()), 'filas ->', FECHAS_CSV)


def leer_fechas():
    """campus -> {programa sin prefijo: [dd/mm/aaaa, ...]}"""
    out = {}
    if not os.path.exists(FECHAS_CSV):
        return out
    with open(FECHAS_CSV, encoding='utf-8', newline='') as fh:
        for row in csv.DictReader(fh):
            out.setdefault(row['campus'], {}).setdefault(row['programa'], []).append(row['fecha_inicio'])
    return out


# -------------------- 5) CLAVES Y CIFRADO --------------------

# Las claves NO van en el repo (es publico). Se leen de este archivo local,
# que esta en .gitignore. Formato: {"peru": "...", "colombia": "...", ...}
# (ver claves_internacional.example.json).
CLAVES_PATH = os.path.join(BASE_DIR, 'claves_internacional.json')
SHELL_TEMPLATE_PATH = os.path.join(BASE_DIR, 'templates', 'internacional_shell.html')
ITERACIONES = 200000  # igual que Mexico (scripts/enc.py) y que la pantalla de acceso


def leer_claves():
    if not os.path.exists(CLAVES_PATH):
        raise SystemExit('Falta %s. Copiá claves_internacional.example.json con ese nombre '
                         'y poné una clave por pais.' % CLAVES_PATH)
    with open(CLAVES_PATH, encoding='utf-8') as f:
        claves = json.load(f)
    faltan = [p['slug'] for p in PAISES if not str(claves.get(p['slug']) or '').strip()]
    if faltan:
        raise SystemExit('Faltan claves para: %s' % ', '.join(faltan))
    valores = [claves[p['slug']] for p in PAISES]
    if len(set(valores)) != len(valores):
        raise SystemExit('Hay paises con la misma clave; cada uno tiene que tener la suya.')
    return claves


def cifrar(texto, clave):
    """AES-256-GCM con clave derivada por PBKDF2-SHA256. Devuelve base64 de
    salt(16) + iv(12) + texto cifrado, el formato que lee la pantalla de acceso."""
    import base64
    import hashlib
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    salt, iv = os.urandom(16), os.urandom(12)
    key = hashlib.pbkdf2_hmac('sha256', clave.strip().encode('utf-8'), salt, ITERACIONES, 32)
    ct = AESGCM(key).encrypt(iv, texto.encode('utf-8'), None)
    return base64.b64encode(salt + iv + ct).decode('ascii')


# -------------------- 6) GENERAR PAGINAS --------------------

def build():
    catalogo, excluidos_total, excluidos_detalle = leer_catalogo()
    grilla_por_pais, ambiguas_por_pais = leer_grilla_precios()
    accesorios_por_pais = leer_accesorios()
    fechas_por_campus = leer_fechas()
    claves_catalogo = set(p['clave'][3:] for p in catalogo if len(p['clave']) > 3)

    claves = leer_claves()

    with open(TEMPLATE_PATH, encoding='utf-8') as f:
        template = f.read()
    with open(SHELL_TEMPLATE_PATH, encoding='utf-8') as f:
        shell = f.read()
    ex_css, ex_html, ex_js = extras_mexico()
    template = (template.replace('__EXTRAS_CSS__', ex_css)
                .replace('__EXTRAS_JS__', ex_js)
                .replace('__DATOS_MX_JS__', datos_mexico_js()))
    logo = logo_utel_svg(template, 40)
    template = template.replace('__UTEL_LOGO__', logo)
    shell = shell.replace('__UTEL_LOGO__', logo)

    catalogo_json = json.dumps(catalogo, ensure_ascii=False)

    conteo_por_nivel = {}
    for p in catalogo:
        conteo_por_nivel[p['nivel']] = conteo_por_nivel.get(p['nivel'], 0) + 1

    os.makedirs(OUT_DIR, exist_ok=True)

    reporte = []
    for pais_cfg in PAISES:
        slug = pais_cfg['slug']
        csv_pais = pais_cfg['csv_pais']
        precios_pais = grilla_por_pais.get(csv_pais, [])
        accesorios_pais = accesorios_por_pais.get(csv_pais, [])

        html = template
        html = html.replace('__PAIS_NOMBRE__', pais_cfg['nombre'])
        html = html.replace('__PAIS_BANDERA__', bandera_svg(slug))
        links = LINKS_PAIS[slug]
        html = html.replace('__EXTRAS_HTML__', ex_html.replace('__LINK_COPILOTO__', links.get('copiloto', '')))
        html = html.replace('__LINKS_JSON__', json.dumps(links, ensure_ascii=False))
        html = html.replace('__COMPLEMENTO_JSON__', json.dumps(COMPLEMENTO_PAIS[slug], ensure_ascii=False))
        # La clave ya se pide en la pantalla de acceso que descifra la pagina;
        # adentro no hay un segundo login (PWD=null lo desactiva).
        html = html.replace("var PWD='__PAIS_CLAVE__'", 'var PWD=null')
        html = html.replace('__BUILD_VERSION__', BUILD_VERSION)
        html = html.replace('__CATALOGO_JSON__', catalogo_json)
        html = html.replace('__PRECIOS_JSON__', json.dumps(precios_pais, ensure_ascii=False))
        html = html.replace('__ACCESORIOS_JSON__', json.dumps(accesorios_pais, ensure_ascii=False))
        inicios_pais = {k: v for k, v in fechas_por_campus.get(pais_cfg['campus'], {}).items() if k in claves_catalogo}
        html = html.replace('__INICIOS_JSON__', json.dumps(inicios_pais, ensure_ascii=False))

        out_dir_pais = os.path.join(OUT_DIR, slug)
        os.makedirs(out_dir_pais, exist_ok=True)
        # Se publica solo la pantalla de acceso (index.html) y la calculadora
        # cifrada con la clave del pais (app.enc), igual que Mexico.
        with open(os.path.join(out_dir_pais, 'app.enc'), 'w', encoding='ascii') as f:
            f.write(cifrar(html, claves[slug]))
        out_path = os.path.join(out_dir_pais, 'index.html')
        with open(out_path, 'w', encoding='utf-8') as f:
            f.write(shell.replace('__PAIS_NOMBRE__', pais_cfg['nombre'])
                         .replace('__PAIS_BANDERA__', bandera_svg(slug)))

        reporte.append({
            'pais': pais_cfg['nombre'],
            'slug': slug,
            'filas_precio': len(precios_pais),
            'combinaciones_ambiguas_omitidas': ambiguas_por_pais.get(csv_pais, 0),
            'accesorios_con_precio': len(accesorios_pais),
            'programas_con_fechas': len(inicios_pais),
            'path': out_path,
        })

    generar_menu(reporte, logo)

    print('=== CATALOGO ===')
    print('Incluidos:', len(catalogo), conteo_por_nivel)
    print('Excluidos:', excluidos_total, excluidos_detalle)
    print()
    print('=== PAGINAS GENERADAS ===')
    for r in reporte:
        print(r)


MENU_TEMPLATE_PATH = os.path.join(BASE_DIR, 'templates', 'internacional_menu.html')
EXTRAS_PATH = os.path.join(BASE_DIR, 'templates', 'internacional_extras.html')
MEXICO_PATH = os.path.join(BASE_DIR, 'index_original.html')

# Links de los botones flotantes por pais. Vacio = el boton no se muestra.
COPILOTO = 'https://www.chatbase.co/chatbot-iframe/0PP3_Utrwkr_FZBE8_v_w'  # el mismo de Mexico
REFERIDOS = 'https://referidos.utel.edu.mx/auth-colaborador'  # el mismo para todos los paises
LINKS_PAIS = {p['slug']: {'referidos': REFERIDOS, 'ras': '', 'docente': '', 'copiloto': COPILOTO} for p in PAISES}

# RAS · Sales Manager. El Salvador y Guatemala no tienen RAS propio: usan ROLA (resto de LATAM).
_RAS = 'https://salesmanager.s4learning.com/RAS/%s/vista/iniciar-sesion.html'
for _slug, _ras in {'peru': 'peru', 'colombia': 'colombia', 'ecuador': 'ecuador', 'usa': 'usa',
                    'r-dominicana': 'dominicana', 'el-salvador': 'rola', 'guatemala': 'rola'}.items():
    LINKS_PAIS[_slug]['ras'] = _RAS % _ras

# Complemento de colegiatura por pais y nivel, en moneda local. Vacio = no se muestra.
# Ej.: COMPLEMENTO_PAIS['peru'] = {'Licenciatura': {'monto': 100, 'cada_n_meses': 4}, ...}
COMPLEMENTO_PAIS = {p['slug']: {} for p in PAISES}
# Rep. Dominicana: "Costo reincorporacion cuatrimestral" de Calendario Promociones 2026 LATAM (Nov-26)
COMPLEMENTO_PAIS['r-dominicana'] = {
    'Licenciatura': {'monto': 2855, 'cada_n_meses': 4},
    'Maestria': {'monto': 3141, 'cada_n_meses': 4},
    'Doctorado': {'monto': 3141, 'cada_n_meses': 4},
}


def _bloque(texto, inicio, fin):
    """Devuelve texto desde 'inicio' (incluido) hasta 'fin' (excluido)."""
    a = texto.index(inicio)
    b = texto.index(fin, a + len(inicio))
    return texto[a:b]


def datos_mexico_js():
    """Toma de la calculadora de Mexico los datos de recursos (fichas tecnicas, rutas
    Platzi, galeria) y las funciones que los muestran, para que internacional use
    siempre la misma version. Las rutas se ajustan porque las paginas internacionales
    estan dos carpetas mas abajo (internacional/<pais>/)."""
    mx = open(MEXICO_PATH, encoding='utf-8').read()
    partes = [
        re.search(r'var PROG_CODE_BY_PROG = \{.*?\};', mx, re.S).group(0),
        _bloque(mx, 'var PROG_PDF_MAP={', '\n};') + '\n};',
        'var _galData=' + re.search(r'var _galData=(\[.*?\]);', mx).group(1) + ';',
        _bloque(mx, 'function _normRec(s){', 'var _driveFichaMap='),
        _bloque(mx, 'var PLATZI_FILES=[', 'function getDuracion('),
    ]
    js = '\n'.join(partes)
    return js.replace("'pdfs/'", "'../../pdfs/'").replace('assets/platzi/', '../../assets/platzi/')


def extras_mexico():
    """CSS, HTML y JS de templates/internacional_extras.html (visor, botones flotantes,
    speeches y copiloto)."""
    s = open(EXTRAS_PATH, encoding='utf-8').read()
    css = s.split('<!--CSS-->')[1].split('<!--HTML-->')[0]
    html = s.split('<!--HTML-->')[1].split('<!--JS-->')[0]
    js = s.split('<!--JS-->')[1]
    return css, html, js

# Banderas en SVG (3:2). Simplificadas: sin escudos, solo el diseño de franjas
# y un emblema central donde hace falta para distinguirlas.
BANDERAS = {
    'peru': '<rect width="10" height="20" fill="#D91023"/><rect x="10" width="10" height="20" fill="#fff"/><rect x="20" width="10" height="20" fill="#D91023"/>',
    'colombia': '<rect width="30" height="10" fill="#FCD116"/><rect y="10" width="30" height="5" fill="#003893"/><rect y="15" width="30" height="5" fill="#CE1126"/>',
    'ecuador': '<rect width="30" height="10" fill="#FFDD00"/><rect y="10" width="30" height="5" fill="#034EA2"/><rect y="15" width="30" height="5" fill="#ED1C24"/><ellipse cx="15" cy="10" rx="2.6" ry="3.2" fill="#6C8EBF" stroke="#7A4A12" stroke-width=".8"/>',
    'r-dominicana': '<rect width="30" height="20" fill="#fff"/><rect width="13" height="8.5" fill="#002D62"/><rect x="17" width="13" height="8.5" fill="#CE1126"/><rect y="11.5" width="13" height="8.5" fill="#CE1126"/><rect x="17" y="11.5" width="13" height="8.5" fill="#002D62"/><circle cx="15" cy="10" r="1.3" fill="#1C7A3E"/>',
    'el-salvador': '<rect width="30" height="20" fill="#fff"/><rect width="30" height="6.67" fill="#0047AB"/><rect y="13.33" width="30" height="6.67" fill="#0047AB"/><circle cx="15" cy="10" r="2.2" fill="none" stroke="#D4A017" stroke-width=".9"/>',
    'guatemala': '<rect width="30" height="20" fill="#fff"/><rect width="10" height="20" fill="#4997D0"/><rect x="20" width="10" height="20" fill="#4997D0"/><circle cx="15" cy="10" r="2.4" fill="none" stroke="#3E8E41" stroke-width="1"/>',
    'usa': '<rect width="30" height="20" fill="#B22234"/>' + ''.join(
        '<rect y="%.3f" width="30" height="1.538" fill="#fff"/>' % (1.538 * (2 * i + 1)) for i in range(6))
        + '<rect width="12" height="10.77" fill="#3C3B6E"/>' + ''.join(
        '<circle cx="%.1f" cy="%.1f" r=".45" fill="#fff"/>' % (1.5 + 2.25 * x, 1.4 + 2 * y) for y in range(5) for x in range(5)),
}


def bandera_svg(slug):
    return ('<svg viewBox="0 0 30 20" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Bandera">'
            + BANDERAS[slug] + '</svg>')


def logo_utel_svg(template, alto):
    """Toma el logo blanco de UTEL que ya usa la plantilla (UTEL_LOGO_SVG)."""
    m = re.search(r"var UTEL_LOGO_SVG = '(<svg.*?</svg>)';", template, re.S)
    return m.group(1).replace('__H__', str(alto)) if m else 'UTEL'


def generar_menu(reporte, logo):
    """Genera internacional/index.html: menu con una tarjeta por pais.
    No muestra claves; cada calculadora pide la suya."""
    with open(MENU_TEMPLATE_PATH, encoding='utf-8') as f:
        menu = f.read().replace('__UTEL_LOGO__', logo)
    por_slug = {r['slug']: r for r in reporte}
    tarjetas = []
    for p in sorted(PAISES, key=lambda x: x['nombre']):
        r = por_slug.get(p['slug'], {})
        tarjetas.append(
            '    <a class="card" href="%s/"><span class="flag">%s</span>'
            '<span><span class="name">%s</span><span class="meta" style="display:block">%d programas con fechas de inicio</span></span>'
            '<span class="arrow">&rsaquo;</span></a>'
            % (p['slug'], bandera_svg(p['slug']), p['nombre'], r.get('programas_con_fechas', 0)))
    menu = menu.replace('__PAISES_HTML__', '\n'.join(tarjetas))
    menu = menu.replace('__FECHA_BUILD__', datetime.date.today().strftime('%d/%m/%Y'))
    with open(os.path.join(OUT_DIR, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(menu)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='Genera las calculadoras internacionales.')
    ap.add_argument('--fechas', help='Excel "CONFIGURACIÓN DE FECHAS" para actualizar las fechas de inicio antes de armar')
    args = ap.parse_args()
    if args.fechas:
        generar_fechas_csv(args.fechas)
    build()
