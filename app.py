"""
Nutrienti - Sistema de Pedidos Web
Permite a los clientes (restaurantes) hacer pedidos que se guardan
automaticamente en una Google Sheet, y luego confirmar la recepcion de esos
pedidos para poder medir el tiempo de entrega.
"""
import streamlit as st
import gspread
from gspread.utils import rowcol_to_a1
from google.oauth2.credentials import Credentials as UserCredentials
from google.oauth2.service_account import Credentials as SACredentials
from google.auth.transport.requests import Request
from googleapiclient.discovery import build as build_drive_service
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
import difflib
import re
import unicodedata
import uuid
import csv as csv_module
import os
import io
import openpyxl
import time
from collections import Counter
from supabase import create_client as _create_supabase_client

# Streamlit Community Cloud corre los servidores en UTC -- sin esto,
# "Fecha y Hora de Registro" quedaria con la hora de UTC en vez de la hora
# real de Colombia, que es lo que le sirve al negocio.
BOGOTA_TZ = ZoneInfo("America/Bogota")

# --------------------------------------------------------------------------
# Configuracion
# --------------------------------------------------------------------------
st.set_page_config(
    page_title="Nutrienti | Ordenes de Cosecha",
    page_icon="🥬",
    layout="centered",
    initial_sidebar_state="collapsed",
)

CLIENTS_SHEET_ID = "1LGjtIWTwrWSUw3LKC8jTmj-NMlwhygbAelD_C3hL-tQ"
CLIENTS_TAB_CANDIDATES = ["Datos", "DATOS", "datos"]

PRODUCTS_SHEET_ID = "11oSUTlnB-FZvpQcTxnk2lndeJZt5nRNne3PCv6MJgsE"
PRODUCTS_TAB_CANDIDATES = ["Hoja 1", "Sheet1", "Productos"]

DEST_SHEET_ID = "1WKkqvaM27VDxCviwNPWKEI5xKblDH-vgQEi9_5oiQNY"

# Tabla fija de dias de despacho segun el dia de la semana en que se hace
# la solicitud (reemplaza la version anterior del 2026-10-26, que solo
# buscaba "la proxima fecha martes/jueves/sabado" sin mas -- eso daba,
# por ejemplo, miercoles -> jueves, que el negocio NO quiere). Pedido
# explicito del cliente final de Nutrienti (via WhatsApp, reenviado por
# el usuario), 2026-10-27:
#
#     Lunes     -> Jueves
#     Martes    -> Jueves
#     Miercoles -> Sabado
#     Jueves    -> Sabado
#     Viernes   -> Martes (de la semana siguiente)
#     Sabado    -> Martes
#     Domingo   -> Martes
#
# date.weekday() de Python: lunes=0, martes=1, miercoles=2, jueves=3,
# viernes=4, sabado=5, domingo=6. El valor de cada entrada es cuantos
# dias hay que sumarle a la fecha de solicitud para llegar al despacho.
DIAS_HASTA_DESPACHO = {
    0: 3,  # Lunes -> Jueves
    1: 2,  # Martes -> Jueves
    2: 3,  # Miercoles -> Sabado
    3: 2,  # Jueves -> Sabado
    4: 4,  # Viernes -> Martes
    5: 3,  # Sabado -> Martes
    6: 2,  # Domingo -> Martes
}


def fecha_despacho_segun_dia_solicitud(fecha_solicitud):
    """Fecha de despacho sugerida segun el dia de la semana de la fecha de
    solicitud, siguiendo la tabla fija DIAS_HASTA_DESPACHO de arriba."""
    return fecha_solicitud + timedelta(days=DIAS_HASTA_DESPACHO[fecha_solicitud.weekday()])


# Dias de la semana en los que SI hay despacho (Martes, Jueves, Sabado) --
# son, literalmente, los unicos valores que puede tomar fecha_solicitud +
# DIAS_HASTA_DESPACHO[...] arriba. Se usan para restringir el selector de
# "Fecha de despacho deseada" a solo esos dias -- antes era un st.date_input
# libre, y varios clientes estaban escogiendo cualquier dia del calendario;
# la app lo guardaba igual y generaba pedidos con fechas de despacho que no
# correspondian a ningun dia real de reparto. Agregado 2026-11-02 a raiz de
# ese reporte.
DIAS_DESPACHO_VALIDOS = {1, 3, 5}  # martes=1, jueves=3, sabado=5

_DIAS_SEMANA_ES = ["Lunes", "Martes", "Miercoles", "Jueves", "Viernes", "Sabado", "Domingo"]


def proximas_fechas_despacho_validas(desde, cantidad=6):
    """Devuelve una lista ascendente de `cantidad` fechas (a partir de
    `desde`, inclusive) que caen en un dia valido de despacho segun
    DIAS_DESPACHO_VALIDOS. Se usa como las unicas opciones seleccionables
    en el formulario, para que sea imposible escoger un dia sin despacho."""
    fechas = []
    cursor = desde
    while len(fechas) < cantidad:
        if cursor.weekday() in DIAS_DESPACHO_VALIDOS:
            fechas.append(cursor)
        cursor += timedelta(days=1)
    return fechas

# "RAZONES SOCIALES - NOMBRES COMERCIALES": fuente de verdad para resolver
# el nombre del punto (nombre comercial) cuando no se parece en nada a la
# razon social / nombre de cadena (ej. "Astoria" es un punto de "ALTAS
# VISTAS SAS"). El matching de este archivo (match_nombre_comercial) viene
# portado de facturacion_repo/lib/matching.py, donde ya se probo con datos
# reales -- ver README para mas contexto.
RAZONES_SOCIALES_SHEET_ID = "1_IbW0IhpSxiCVL9Xn97XsIe5wE4AWnWMjG8szdoWSNI"
UMBRAL_NOMBRE_COMERCIAL = 0.72

# "BASE DE DATOS CLIENTES ACTIVOS.xlsx": base de clientes de World Office
# (archivo Office subido a Drive -- se descarga con la API de Drive y se lee
# con openpyxl, la API de Sheets no puede leerlo directamente). De aca sale
# la razon social OFICIAL y el NIT de cada cliente, para mostrarlos en la
# hoja de pedidos. Portado de facturacion_repo/lib/data.py (load_client_master)
# y lib/matching.py (find_client_master_by_razon), donde ya se uso con datos
# reales -- ver README para mas contexto.
CLIENTS_MASTER_FILE_ID = "16GFApKVxoQ1mVURvCpgbDGNmwjCGbeka"
UMBRAL_CLIENTE_MASTER = 0.60

# Sufijos legales comunes en razones sociales colombianas, para poder
# comparar "LA BIFERIA S A" contra "La biferia" ignorando el tipo societario.
LEGAL_SUFFIXES = {
    "s.a.s", "sas", "s.a", "sa", "s a", "ltda", "cia", "compania", "compania.",
    "e.u", "eu", "y cia", "and cia",
}

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# --------------------------------------------------------------------------
# Estilos - branding de negocio de vegetales / restaurantes
# --------------------------------------------------------------------------
st.markdown(
    """
    <style>
    .nutrienti-header {
        background: linear-gradient(135deg, #2E7D32 0%, #66BB6A 100%);
        padding: 1.6rem 1.4rem;
        border-radius: 14px;
        color: white;
        margin-bottom: 1.4rem;
    }
    .nutrienti-header h1 {
        margin: 0;
        font-size: 1.6rem;
    }
    div[data-testid="stForm"] {
        border: 1px solid #E0E0E0;
        border-radius: 12px;
        padding: 1.2rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="nutrienti-header">
        <h1>🥬 Nutrienti - Ordenes de Cosecha</h1>
    </div>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------
# Conexion a Google Sheets
#
# Soporta dos formas de autenticacion (se usa la primera que encuentre en
# st.secrets):
#   1. gcp_oauth: credenciales OAuth de usuario (client_id/client_secret +
#      refresh_token). Util cuando la organizacion bloquea la creacion de
#      llaves de cuentas de servicio (politica iam.disableServiceAccountKeyCreation).
#      Autentica como el usuario que autorizo el refresh_token, asi que ese
#      usuario debe ser dueno (o tener acceso de editor) de las 3 hojas.
#   2. gcp_service_account: cuenta de servicio clasica (requiere compartir
#      cada hoja con el correo de la cuenta de servicio).
# --------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def get_gspread_client():
    if "gcp_oauth" in st.secrets:
        o = st.secrets["gcp_oauth"]
        creds = UserCredentials(
            token=None,
            refresh_token=o["refresh_token"],
            token_uri=o.get("token_uri", "https://oauth2.googleapis.com/token"),
            client_id=o["client_id"],
            client_secret=o["client_secret"],
            scopes=SCOPES,
        )
        creds.refresh(Request())
        return gspread.authorize(creds)

    if "gcp_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds = SACredentials.from_service_account_info(creds_dict, scopes=SCOPES)
        return gspread.authorize(creds)

    return None


@st.cache_resource(show_spinner=False)
def get_supabase_client():
    """Cliente de Supabase -- fuente de verdad de los pedidos desde
    2026-11-30 (ver seccion de migracion en el doc del proyecto). Usa la
    Secret key (no la Publishable), porque la app entera corre del lado
    del servidor y necesita poder leer/escribir sin restricciones de
    Row Level Security."""
    cfg = st.secrets["supabase"]
    return _create_supabase_client(cfg["url"], cfg["key"])


@st.cache_resource(show_spinner=False)
def get_drive_service():
    """Cliente de la API de Drive (distinto del cliente de gspread/Sheets),
    necesario solo para descargar BASE DE DATOS CLIENTES ACTIVOS.xlsx, que es
    un archivo Office y la API de Sheets no puede leerlo directamente. Usa
    las mismas credenciales OAuth / cuenta de servicio que get_gspread_client."""
    if "gcp_oauth" in st.secrets:
        o = st.secrets["gcp_oauth"]
        creds = UserCredentials(
            token=None,
            refresh_token=o["refresh_token"],
            token_uri=o.get("token_uri", "https://oauth2.googleapis.com/token"),
            client_id=o["client_id"],
            client_secret=o["client_secret"],
            scopes=SCOPES,
        )
        creds.refresh(Request())
        return build_drive_service("drive", "v3", credentials=creds, cache_discovery=False)

    if "gcp_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds = SACredentials.from_service_account_info(creds_dict, scopes=SCOPES)
        return build_drive_service("drive", "v3", credentials=creds, cache_discovery=False)

    return None


def _find_worksheet(sh, candidates):
    titles = {ws.title.strip().lower(): ws for ws in sh.worksheets()}
    for c in candidates:
        if c.strip().lower() in titles:
            return titles[c.strip().lower()]
    return sh.sheet1


def best_client_match(typed, choices):
    """Sugiere el cliente conocido mas parecido al texto que el usuario
    escribio, comparando directo contra la lista de clientes (difflib,
    libreria estandar de Python). Es el metodo de respaldo cuando el mapa
    de nombres comerciales (resolve_cliente, mas abajo) no encuentra nada
    confiable. Nunca se muestra la lista completa de clientes al usuario;
    solo se usa para sugerir, en la hoja de destino, cual cliente
    registrado probablemente quiso decir.
    """
    typed_norm = " ".join((typed or "").strip().split())
    if not typed_norm or not choices:
        return "", 0.0
    matches = difflib.get_close_matches(typed_norm, choices, n=1, cutoff=0.0)
    if not matches:
        return "", 0.0
    best = matches[0]
    score = difflib.SequenceMatcher(None, typed_norm.lower(), best.lower()).ratio()
    return best, round(score * 100, 1)


# --------------------------------------------------------------------------
# Resolucion de "nombre del punto" contra el mapa Razon Social / Nombre
# Comercial (fuente de verdad, ver nota en RAZONES_SOCIALES_SHEET_ID mas
# arriba). Portado de facturacion_repo/lib/matching.py y lib/data.py
# (match_nombre_comercial / load_nombre_comercial_map), donde ya se probo
# con datos reales -- evita el bug documentado ahi: nombres de punto que no
# se parecen en nada a la cadena/razon social (ej. "Astoria"/"Bombay"/"Sexy
# Seoul" -> "ALTAS VISTAS SAS"; "Osaki"/"Sorella" -> "TAKAMI SA") terminaban
# sugiriendo un cliente equivocado con el matching plano anterior.
# --------------------------------------------------------------------------
def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def normalize(s):
    s = strip_accents(str(s or "")).lower()
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _similarity(a, b):
    if not a or not b:
        return 0.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def strip_legal_suffix(name_norm):
    """Quita sufijos societarios (SAS, S.A., LTDA, ...) del final de una
    razon social ya normalizada, para poder comparar 'LA BIFERIA S A'
    contra 'La biferia' sin que el tipo societario estorbe."""
    words = name_norm.split()
    while words and words[-1] in LEGAL_SUFFIXES:
        words.pop()
    while len(words) >= 2 and " ".join(words[-2:]) in LEGAL_SUFFIXES:
        words = words[:-2]
    return " ".join(words)


@st.cache_data(ttl=300, show_spinner=False)
def load_nombre_comercial_map():
    """Carga "RAZONES SOCIALES - NOMBRES COMERCIALES". Devuelve lista de
    dicts {razon_social, nombre_comercial}."""
    gc = get_gspread_client()
    ws = gc.open_by_key(RAZONES_SOCIALES_SHEET_ID).sheet1
    records = ws.get_all_records()
    rows = []
    for r in records:
        # Las llaves de get_all_records() vienen tal cual el encabezado de
        # la hoja (espacios inconsistentes) -- se buscan de forma robusta.
        razon = ""
        nombre_comercial = ""
        for k, v in r.items():
            key_norm = str(k or "").strip().lower()
            if key_norm == "razon social":
                razon = str(v or "").strip()
            elif key_norm == "nombre comercial":
                nombre_comercial = str(v or "").strip()
        if not nombre_comercial:
            continue
        rows.append({"razon_social": razon or nombre_comercial, "nombre_comercial": nombre_comercial})
    return rows


def match_nombre_comercial(candidatos, nc_rows):
    """candidatos: string o lista de strings (ej. texto ingresado y una
    sugerencia previa) -- se prueban todos. nc_rows: lista de dicts
    razon_social/nombre_comercial (ver load_nombre_comercial_map).
    Devuelve (razon_social_o_None, nombre_comercial_o_None, score_0_a_100).
    """
    if not nc_rows:
        return None, None, 0.0
    if isinstance(candidatos, str):
        candidatos = [candidatos]
    candidatos_norm = [normalize(c) for c in candidatos]
    candidatos_norm = [c for c in candidatos_norm if c]
    if not candidatos_norm:
        return None, None, 0.0

    best_row = None
    best_score = 0.0
    for row in nc_rows:
        nc_norm = normalize(row.get("nombre_comercial", ""))
        if not nc_norm:
            continue
        for text_norm in candidatos_norm:
            if text_norm == nc_norm:
                score = 1.0
            elif text_norm.startswith(nc_norm) or nc_norm.startswith(text_norm):
                shorter = min(len(text_norm), len(nc_norm))
                longer = max(len(text_norm), len(nc_norm))
                score = 0.85 + 0.15 * (shorter / longer)
            else:
                score = _similarity(text_norm, nc_norm)
            if score > best_score:
                best_score = score
                best_row = row

    if best_row is not None and best_score >= UMBRAL_NOMBRE_COMERCIAL:
        razon = (best_row.get("razon_social") or "").strip() or None
        nc = (best_row.get("nombre_comercial") or "").strip() or None
        return razon, nc, round(best_score * 100, 1)
    return None, None, round(best_score * 100, 1)


def resolve_cliente(cliente_texto, clients, nc_rows):
    """Resuelve el nombre del punto a su version canonica, en dos pasos:
    1) mapa Razon Social/Nombre Comercial (fuente de verdad) -- resuelve
       puntos que no se parecen en nada a su razon social.
    2) si el mapa no tiene un match confiable (sheet no cargo, punto nuevo
       que aun no esta en el mapa, etc.), respaldo: comparar directo contra
       la lista de clientes conocidos (best_client_match).
    Devuelve (cliente_sugerido, similitud_0_a_100, fuente, razon_social)
    donde fuente es "mapa" o "lista" (para trazabilidad si hace falta
    depurar) y razon_social es la razon social del mapa cuando fuente ==
    "mapa" (None en el caso de respaldo -- ahi no tenemos de donde sacarla).
    """
    razon_social, nombre_comercial, score_mapa = match_nombre_comercial(cliente_texto, nc_rows)
    if nombre_comercial:
        return nombre_comercial, score_mapa, "mapa", razon_social
    sugerido, similitud = best_client_match(cliente_texto, clients)
    return sugerido, similitud, "lista", None


# --------------------------------------------------------------------------
# Razon social OFICIAL + NIT, a partir de la razon social del mapa de
# nombres comerciales (resolve_cliente, arriba). Portado de
# facturacion_repo/lib/data.py (load_client_master) y lib/matching.py
# (find_client_master_by_razon), donde ya se uso con datos reales.
# --------------------------------------------------------------------------
_CLIENT_COLS = {
    "razon_social": "Primer Nombre ó Razon Social",
    "nit": "Identificación",
}


@st.cache_data(ttl=300, show_spinner=False)
def load_client_master():
    """Descarga BASE DE DATOS CLIENTES ACTIVOS.xlsx y extrae razon social +
    NIT de cada cliente."""
    drive_service = get_drive_service()
    request = drive_service.files().get_media(fileId=CLIENTS_MASTER_FILE_ID)
    raw = request.execute()
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))
    header = [str(h or "").strip() for h in all_rows[0]]
    idx = {h: i for i, h in enumerate(header)}

    def col(row, key):
        header_name = _CLIENT_COLS[key]
        i = idx.get(header_name)
        if i is None or i >= len(row):
            return ""
        v = row[i]
        return str(v).strip() if v is not None else ""

    rows = []
    for row in all_rows[1:]:
        razon = col(row, "razon_social")
        if not razon:
            continue
        rows.append({k: col(row, k) for k in _CLIENT_COLS})
    return rows


def find_client_master_by_razon(razon_social, client_rows):
    """Busca en la base de clientes activos la fila cuya razon social
    corresponde (ignorando sufijos societarios como SAS/S.A./LTDA) a
    razon_social, tal como viene resuelta por match_nombre_comercial.
    Devuelve el dict de la fila (razon_social, nit), o None."""
    if not razon_social or not client_rows:
        return None
    target_norm = strip_legal_suffix(normalize(razon_social))
    if not target_norm:
        return None

    best = None
    best_score = 0.0
    for row in client_rows:
        razon_norm = strip_legal_suffix(normalize(row.get("razon_social", "")))
        if not razon_norm:
            continue
        if razon_norm == target_norm:
            return row
        score = _similarity(razon_norm, target_norm)
        if score > best_score:
            best_score = score
            best = row

    if best is not None and best_score >= UMBRAL_CLIENTE_MASTER:
        return best
    return None


def resolve_nit(razon_social_mapeada, client_master_rows):
    """A partir de la razon social resuelta por resolve_cliente (fuente
    "mapa"), busca el cliente en la base de clientes activos y devuelve
    (razon_social_oficial, nit). Si no hay razon social del mapa, o no se
    encuentra en la base de clientes, devuelve ("", "") -- no se arriesga a
    adivinar el NIT de otro cliente."""
    if not razon_social_mapeada:
        return "", ""
    row = find_client_master_by_razon(razon_social_mapeada, client_master_rows)
    if not row:
        return "", ""
    return row.get("razon_social") or razon_social_mapeada, row.get("nit", "")


@st.cache_data(ttl=300, show_spinner="Cargando lista de clientes...")
def load_clients():
    gc = get_gspread_client()
    sh = gc.open_by_key(CLIENTS_SHEET_ID)
    ws = _find_worksheet(sh, CLIENTS_TAB_CANDIDATES)
    col = ws.col_values(1)
    names = []
    seen = set()
    for v in col[1:]:
        v = " ".join(str(v).split())
        if v and v.lower() not in seen:
            seen.add(v.lower())
            names.append(v)
    names.sort(key=lambda s: s.lower())
    return names


@st.cache_data(ttl=300, show_spinner="Cargando lista de productos...")
def load_products():
    # Lee de una hoja de Google Sheets nativa (Codigo, Producto, Unidad,
    # Precio) que se genero a partir de "BASE DE DATOS PRODUCTOS
    # ACTIVOS.xlsx" -- ese archivo original es un Excel subido a Drive, y la
    # API de Sheets no puede leer archivos de Office directamente, por eso
    # se uso esta copia simplificada en formato nativo de Google Sheets.
    # La columna Codigo se agrego 2026-10-09 (viene de la columna "Código"
    # del Excel original, ej. CET01, LB014).
    gc = get_gspread_client()
    sh = gc.open_by_key(PRODUCTS_SHEET_ID)
    ws = _find_worksheet(sh, PRODUCTS_TAB_CANDIDATES)
    values = ws.get_all_values()
    products = []
    for row in values[1:]:
        if len(row) < 4:
            continue
        codigo = row[0].strip()
        desc = row[1].strip()
        unidad = row[2].strip()
        precio_raw = row[3].strip()
        if not desc:
            continue
        try:
            precio = float(precio_raw.replace(",", ".")) if precio_raw else 0
        except ValueError:
            precio = 0
        if precio > 0:
            products.append(
                {"codigo": codigo, "producto": desc, "unidad": unidad or "und", "precio": precio}
            )
    products.sort(key=lambda p: p["producto"].lower())
    return products


DEST_HEADERS = [
    "Fecha Solicitud",
    "Fecha Despacho Deseada",
    "Cliente (texto ingresado)",
    "Cliente (sugerencia automatica)",
    "Similitud (%)",
    "Producto",
    "Unidad",
    "Cantidad",
    "Codigo Pedido",
    "Estado",
    "Fecha Recepcion",
    "Observaciones",
    "Cliente (Razon Social)",
    "NIT",
    "Codigo Producto",
    "Fecha y Hora de Registro",
]

ESTADO_PENDIENTE = "Pendiente"
ESTADO_RECIBIDO = "Recibido"

# Suficientemente ancho para cubrir encabezados viejos con mas o menos
# columnas que la version actual, y dejar las que sobran en blanco.
_DEST_HEADER_CLEAR_RANGE = "A1:Z1"


@st.cache_resource(show_spinner=False)
def ensure_dest_headers():
    """Se asegura de que la hoja de destino tenga el encabezado esperado.
    No toca ninguna fila de datos ya existente -- solo escribe la fila 1 si
    hace falta, y limpia columnas de encabezado viejas que ya no se usan.
    @st.cache_resource hace que esto corra una sola vez por proceso.
    """
    gc = get_gspread_client()
    sh = gc.open_by_key(DEST_SHEET_ID)
    ws = sh.sheet1
    current = ws.row_values(1)
    if current != DEST_HEADERS:
        ws.batch_clear([_DEST_HEADER_CLEAR_RANGE])
        ws.update("A1", [DEST_HEADERS])
    return True


def _con_reintentos(fn, *args, intentos=3, espera_inicial=1.5, **kwargs):
    """Ejecuta `fn` reintentando hasta `intentos` veces (con espera
    creciente entre cada uno) antes de darse por vencido. Se usa para el
    guardado del pedido en la hoja de destino -- la escritura mas critica
    de toda la app -- porque antes un error transitorio de la API de
    Google (ya se vio un caso similar con el warning de "base de clientes
    activos", 2026-11-05) hacia que el pedido se perdiera directo en el
    primer intento fallido, sin ninguna segunda oportunidad. Agregado
    2026-11-27 a raiz de un reporte de pedidos que no llegaban a la hoja.
    Cada intento fallido se imprime a los logs del hosting (Render:
    pestaña "Logs") para poder diagnosticar la causa real si se repite."""
    ultimo_error = None
    for intento in range(1, intentos + 1):
        try:
            return fn(*args, **kwargs)
        except Exception as e:
            ultimo_error = e
            print(
                f"[reintento {intento}/{intentos}] {fn.__name__} fallo: {e!r}"
            )
            if intento < intentos:
                time.sleep(espera_inicial * (2 ** (intento - 1)))
    raise ultimo_error


def append_order_to_sheet(
    codigo_pedido,
    fecha_solicitud,
    fecha_despacho,
    cliente,
    cliente_sugerido,
    similitud,
    items,
    razon_social="",
    nit="",
):
    """Guarda el pedido en Supabase (fuente de verdad desde 2026-11-30).

    El nombre de la funcion se mantiene igual (en vez de renombrarla) a
    proposito: la llama `_con_reintentos` desde el handler de confirmar
    pedido, y mantener el nombre evita tener que tocar esa parte. Ya NO
    escribe directo a Google Sheets -- eso lo hace por separado el job
    `sync_to_sheets.py` (Render Cron Job), que copia lo nuevo hacia la
    hoja cada cierto tiempo. Ver seccion de migracion a Supabase en el
    doc del proyecto para el porque de este cambio (la escritura directa
    a Sheets fallaba de forma intermitente y, durante dias, hasta total,
    sin dejar rastro aprovechable).
    """
    sb = get_supabase_client()
    # Momento real en que se confirmo el pedido en el sistema (hora de
    # Colombia, no la del selector de fecha de "Fecha Solicitud", que no
    # tiene hora) -- pedido explicito del cliente, 2026-10-26. Una sola
    # marca de tiempo para todas las filas de este pedido.
    fecha_hora_registro = datetime.now(BOGOTA_TZ).isoformat()
    rows = []
    for it in items:
        rows.append(
            {
                "codigo_pedido": codigo_pedido,
                "fecha_solicitud": fecha_solicitud.strftime("%Y-%m-%d"),
                "fecha_despacho": fecha_despacho.strftime("%Y-%m-%d"),
                "cliente_texto": cliente,
                "cliente_sugerido": cliente_sugerido,
                "similitud": similitud,
                "producto": it["producto"],
                "unidad": it["unidad"],
                "cantidad": it["cantidad"],
                "codigo_producto": it.get("codigo", ""),
                "estado": ESTADO_PENDIENTE,
                "razon_social": razon_social,
                "nit": nit,
                "fecha_hora_registro": fecha_hora_registro,
            }
        )
    # .insert() de Supabase es una sola llamada HTTP a Postgres -- no
    # depende de la cuota compartida de la API de Google ni de un token
    # OAuth que pueda expirar, que fueron las dos causas sospechosas de
    # los fallos de guardado directo a Sheets.
    sb.table("pedidos").insert(rows).execute()


# --------------------------------------------------------------------------
# Confirmacion de recepcion ("Mis Pedidos")
#
# Cada pedido queda repartido en varias filas (una por producto) que
# comparten el mismo "Codigo Pedido". Para mostrar los pedidos pendientes
# de un punto, se agrupan las filas por codigo; al confirmar recepcion se
# actualizan TODAS las filas de ese codigo de una vez (Estado, Fecha
# Recepcion, Observaciones).
# --------------------------------------------------------------------------
@st.cache_data(ttl=15, show_spinner=False)
def _pedidos_pendientes_rows(cliente_sugerido):
    """Lee de Supabase (fuente de verdad desde 2026-11-30) las filas en
    Estado=Pendiente de un cliente puntual. TTL corto (15s) porque el
    estado cambia con cada confirmacion y varias personas pueden estar
    consultando a la vez. Antes esto leia la hoja de Google Sheets
    completa (`load_pedidos_rows`); ahora es una consulta indexada en
    Supabase, mucho mas rapida y sin depender de la API de Google."""
    sb = get_supabase_client()
    resp = (
        sb.table("pedidos")
        .select("codigo_pedido, fecha_solicitud, fecha_despacho, producto, unidad, cantidad")
        .ilike("cliente_sugerido", cliente_sugerido)
        .eq("estado", ESTADO_PENDIENTE)
        .execute()
    )
    return resp.data


def pedidos_pendientes_para(cliente_sugerido):
    """Devuelve un dict {codigo_pedido: {fecha_solicitud, fecha_despacho,
    items: [...]}} con los pedidos en Estado=Pendiente de ese cliente
    (comparando contra "cliente_sugerido", la version canonica guardada en
    el pedido, no el texto libre)."""
    objetivo = (cliente_sugerido or "").strip()
    if not objetivo:
        return {}
    pedidos = {}
    for r in _pedidos_pendientes_rows(objetivo):
        codigo = str(r.get("codigo_pedido", "")).strip()
        if not codigo:
            continue
        pedido = pedidos.setdefault(
            codigo,
            {
                "fecha_solicitud": r.get("fecha_solicitud", ""),
                "fecha_despacho": r.get("fecha_despacho", ""),
                "items": [],
            },
        )
        pedido["items"].append(
            {
                "producto": r.get("producto", ""),
                "unidad": r.get("unidad", ""),
                "cantidad": r.get("cantidad", ""),
            }
        )
    return pedidos


def marcar_pedido_recibido(codigo_pedido, observaciones):
    """Actualiza Estado/Fecha Recepcion/Observaciones en Supabase para
    todas las filas que compartan codigo_pedido. Devuelve cuantas filas
    se actualizaron. Tambien marca `estado_actualizado_en_sheets = False`
    para que el job de sincronizacion (`sync_to_sheets.py`) sepa que debe
    reflejar este cambio en la hoja de Google Sheets en su proxima
    corrida -- la hoja ya no se actualiza en vivo desde aqui."""
    sb = get_supabase_client()
    fecha_hora = datetime.now(BOGOTA_TZ).strftime("%Y-%m-%d %H:%M")
    resp = (
        sb.table("pedidos")
        .update(
            {
                "estado": ESTADO_RECIBIDO,
                "fecha_recepcion": fecha_hora,
                "observaciones": observaciones or "",
                "estado_actualizado_en_sheets": False,
            }
        )
        .eq("codigo_pedido", codigo_pedido)
        .execute()
    )
    _pedidos_pendientes_rows.clear()
    return len(resp.data)


# --------------------------------------------------------------------------
# Confirmacion del pedido por parte de la empresa (panel admin con PIN)
#
# Agregado 2026-12-01: algunos clientes reclamaron que la pantalla de exito
# al enviar un pedido no garantiza nada por si sola (ya paso que un pedido
# mostro "exito" y no quedo bien registrado -- ver investigacion 2026-11-28/30
# en el doc del proyecto). En vez de confiar solo en esa pantalla, una
# persona de Nutrienti revisa aca, en vivo contra Supabase (sin esperar los
# 15 min del sync a Sheets), que el pedido si llego al sistema, y recien ahi
# el punto puede ver -- en la pestaña "Verificación de Pedido" -- que su
# pedido quedo confirmado. Es independiente del campo `estado`
# (Pendiente/Recibido, que sigue siendo sobre la entrega fisica): un pedido
# puede estar confirmado por la empresa y seguir Pendiente de entrega al
# mismo tiempo.
# --------------------------------------------------------------------------
@st.cache_data(ttl=15, show_spinner=False)
def _pedidos_sin_confirmar_rows():
    """Filas de Supabase con confirmado_empresa = false, para el panel
    admin. TTL corto porque varias personas de Nutrienti pueden estar
    revisando a la vez."""
    sb = get_supabase_client()
    resp = (
        sb.table("pedidos")
        .select(
            "codigo_pedido, cliente_texto, cliente_sugerido, fecha_solicitud, "
            "fecha_despacho, producto, unidad, cantidad, fecha_hora_registro, "
            "razon_social, nit"
        )
        .eq("confirmado_empresa", False)
        .order("fecha_hora_registro")
        .execute()
    )
    return resp.data


def pedidos_sin_confirmar():
    """Agrupa por codigo_pedido las filas sin confirmar, de mas viejo a
    mas nuevo (FIFO, para que el panel se procese en orden de llegada).
    Devuelve una lista de (codigo_pedido, info) en vez de un dict, para
    conservar ese orden."""
    pedidos = {}
    orden = []
    for r in _pedidos_sin_confirmar_rows():
        codigo = str(r.get("codigo_pedido", "")).strip()
        if not codigo:
            continue
        if codigo not in pedidos:
            pedidos[codigo] = {
                "cliente_texto": r.get("cliente_texto", ""),
                "cliente_sugerido": r.get("cliente_sugerido", ""),
                "fecha_solicitud": r.get("fecha_solicitud", ""),
                "fecha_despacho": r.get("fecha_despacho", ""),
                "fecha_hora_registro": r.get("fecha_hora_registro", ""),
                "razon_social": r.get("razon_social", ""),
                "nit": r.get("nit", ""),
                "items": [],
            }
            orden.append(codigo)
        pedidos[codigo]["items"].append(
            {
                "producto": r.get("producto", ""),
                "unidad": r.get("unidad", ""),
                "cantidad": r.get("cantidad", ""),
            }
        )
    return [(c, pedidos[c]) for c in orden]


def confirmar_pedido_empresa(codigo_pedido):
    """Marca confirmado_empresa = true para todas las filas de ese pedido.
    A partir de aca el punto ya puede verlo confirmado en la pestaña
    'Verificación de Pedido'."""
    sb = get_supabase_client()
    resp = (
        sb.table("pedidos")
        .update({"confirmado_empresa": True})
        .eq("codigo_pedido", codigo_pedido)
        .execute()
    )
    _pedidos_sin_confirmar_rows.clear()
    _confirmacion_pedidos_rows.clear()
    return len(resp.data)


@st.cache_data(ttl=15, show_spinner=False)
def _confirmacion_pedidos_rows(cliente_sugerido):
    """Pedidos de los ultimos 30 dias de un punto, con su estado de
    confirmacion por parte de la empresa -- para la pestaña publica
    'Verificación de Pedido'."""
    sb = get_supabase_client()
    desde = (date.today() - timedelta(days=30)).strftime("%Y-%m-%d")
    resp = (
        sb.table("pedidos")
        .select("codigo_pedido, fecha_solicitud, confirmado_empresa, fecha_hora_registro")
        .ilike("cliente_sugerido", cliente_sugerido)
        .gte("fecha_solicitud", desde)
        .execute()
    )
    return resp.data


def confirmaciones_para(cliente_sugerido):
    """Devuelve una lista de (codigo_pedido, {fecha_solicitud, confirmado})
    para ese punto, de mas reciente a mas viejo. Como todas las filas de un
    mismo codigo_pedido comparten el mismo confirmado_empresa (se marca de
    una sola vez), basta con quedarse con el ultimo valor visto por codigo."""
    objetivo = (cliente_sugerido or "").strip()
    if not objetivo:
        return []
    pedidos = {}
    for r in _confirmacion_pedidos_rows(objetivo):
        codigo = str(r.get("codigo_pedido", "")).strip()
        if not codigo:
            continue
        pedidos[codigo] = {
            "fecha_solicitud": r.get("fecha_solicitud", ""),
            "confirmado": bool(r.get("confirmado_empresa")),
            "fecha_hora_registro": r.get("fecha_hora_registro", ""),
        }
    return sorted(pedidos.items(), key=lambda kv: kv[1]["fecha_hora_registro"], reverse=True)


# --------------------------------------------------------------------------
# Matriz de precios por cliente (admin, en pausa)
#
# "precios_por_cliente.csv" contiene precios REALES conocidos por cliente,
# extraidos de las listas de precios de "BASE DE DATOS PRODUCTOS ACTIVOS.xlsx"
# (columnas Nombre/Valor Lista Precios 1-6), ya cruzados contra la lista
# oficial de clientes. "precios_sin_resolver.csv" son precios de esa misma
# fuente que NO se pudieron asignar con confianza a un cliente exacto (nombre
# ambiguo o cliente no encontrado) -- quedan pendientes de revision manual.
#
# build_price_matrix() crea/reconstruye la pestaña "matriz precios" en la
# hoja de productos: una fila por cliente, una columna por producto. Cada
# celda usa el precio real del cliente si se conoce (resaltada en verde); si
# no, usa el precio mas comun (moda) entre los demas clientes para ese
# producto. NOTA: esta funcionalidad de precios esta en pausa (ver README) y
# no esta conectada al formulario de pedido -- se deja el codigo listo por
# si se reactiva mas adelante.
# --------------------------------------------------------------------------
MATRIX_TAB_NAME = "matriz precios"
CLIENT_PRICES_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "precios_por_cliente.csv")
UNRESOLVED_PRICES_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "precios_sin_resolver.csv")

REAL_PRICE_COLOR = {"red": 0.80, "green": 0.94, "blue": 0.80}  # verde claro
HEADER_COLOR = {"red": 0.88, "green": 0.88, "blue": 0.88}


def _read_csv_rows(path):
    if not os.path.exists(path):
        return []
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv_module.DictReader(f))


@st.cache_data(ttl=60, show_spinner=False)
def load_client_prices():
    """Devuelve lista de (cliente, producto, precio) con precios reales
    conocidos por cliente."""
    out = []
    for row in _read_csv_rows(CLIENT_PRICES_CSV):
        try:
            precio = float(row["Precio"])
        except (KeyError, ValueError, TypeError):
            continue
        cliente = (row.get("Cliente") or "").strip()
        producto = (row.get("Producto") or "").strip()
        if cliente and producto:
            out.append((cliente, producto, precio))
    return out


@st.cache_data(ttl=60, show_spinner=False)
def load_unresolved_prices():
    """Precios de la fuente original que no se pudieron asignar a un cliente
    exacto -- para revision manual, no se usan en la matriz."""
    return _read_csv_rows(UNRESOLVED_PRICES_CSV)


def get_pricing_data():
    """Devuelve (known, fallback):
    - known: dict {(cliente, producto): precio} con los precios reales
      conocidos por cliente (de precios_por_cliente.csv).
    - fallback: dict {producto: precio} con el precio a usar cuando no hay
      precio real conocido para un cliente -- el mas comun (moda) entre los
      demas clientes para ese producto, o el precio general de la hoja de
      productos si ningun cliente tiene precio conocido.
    Se recalcula (barato, son ~46 productos / ~280 precios conocidos) cada
    vez que se llama; no se cachea aca porque depende de `products`, que ya
    esta cacheado por separado con `load_products()`.
    """
    client_prices = load_client_prices()
    known = {}
    prices_by_product = {}
    for cliente, producto, precio in client_prices:
        known[(cliente, producto)] = precio
        prices_by_product.setdefault(producto, []).append(precio)

    flat_price = {p["producto"]: p["precio"] for p in products}

    fallback = {}
    for p in product_names:
        vals = prices_by_product.get(p)
        fallback[p] = Counter(vals).most_common(1)[0][0] if vals else flat_price.get(p, 0)

    return known, fallback


# Umbral de similitud (mismo criterio que best_client_match) a partir del
# cual se confia en el nombre escrito por el cliente para buscarle SU precio
# real. Por debajo de esto, se usa el precio de respaldo (moda) en vez de
# arriesgarse a cobrarle el precio negociado de otro cliente distinto.
CLIENT_PRICE_MATCH_THRESHOLD = 85.0


def price_for_client(cliente_texto, producto, clients):
    """Precio que le corresponde a `producto` para el cliente que escribio
    `cliente_texto`. Usa el precio real del cliente mas parecido si la
    similitud supera CLIENT_PRICE_MATCH_THRESHOLD; si no, usa el precio de
    respaldo (moda entre los demas clientes) para ese producto."""
    known, fallback = get_pricing_data()
    sugerido, similitud = best_client_match(cliente_texto, clients)
    if sugerido and similitud >= CLIENT_PRICE_MATCH_THRESHOLD:
        precio_real = known.get((sugerido, producto))
        if precio_real is not None:
            return precio_real
    return fallback.get(producto, 0)


def build_price_matrix():
    """Construye o reconstruye la pestaña 'matriz precios'. Devuelve un
    diccionario con estadisticas (clientes, productos, celdas reales,
    celdas de respaldo) para mostrar en pantalla."""
    gc = get_gspread_client()
    sh = gc.open_by_key(PRODUCTS_SHEET_ID)

    known, fallback = get_pricing_data()

    try:
        ws = sh.worksheet(MATRIX_TAB_NAME)
        sh.del_worksheet(ws)
    except gspread.exceptions.WorksheetNotFound:
        pass
    ws = sh.add_worksheet(title=MATRIX_TAB_NAME, rows=len(clients) + 1, cols=len(product_names) + 1)

    header = ["Cliente"] + product_names
    data_rows = []
    real_cells = []  # (fila, columna) 1-based, tal como aparecen en la hoja
    for r, cliente in enumerate(clients, start=2):
        row = [cliente]
        for c, producto in enumerate(product_names, start=2):
            precio_real = known.get((cliente, producto))
            if precio_real is not None:
                row.append(precio_real)
                real_cells.append((r, c))
            else:
                row.append(fallback[producto])
        data_rows.append(row)

    ws.update("A1", [header] + data_rows, value_input_option="USER_ENTERED")

    requests = [
        {
            "updateSheetProperties": {
                "properties": {
                    "sheetId": ws.id,
                    "gridProperties": {"frozenRowCount": 1, "frozenColumnCount": 1},
                },
                "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount",
            }
        },
        {
            "repeatCell": {
                "range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1},
                "cell": {"userEnteredFormat": {"backgroundColor": HEADER_COLOR, "textFormat": {"bold": True}}},
                "fields": "userEnteredFormat(backgroundColor,textFormat)",
            }
        },
    ]
    for (r, c) in real_cells:
        requests.append(
            {
                "repeatCell": {
                    "range": {
                        "sheetId": ws.id,
                        "startRowIndex": r - 1,
                        "endRowIndex": r,
                        "startColumnIndex": c - 1,
                        "endColumnIndex": c,
                    },
                    "cell": {"userEnteredFormat": {"backgroundColor": REAL_PRICE_COLOR}},
                    "fields": "userEnteredFormat.backgroundColor",
                }
            }
        )

    CHUNK = 400
    for i in range(0, len(requests), CHUNK):
        sh.batch_update({"requests": requests[i : i + CHUNK]})

    total_cells = len(clients) * len(product_names)
    return {
        "clientes": len(clients),
        "productos": len(product_names),
        "celdas_reales": len(real_cells),
        "celdas_fallback": total_cells - len(real_cells),
    }


# --------------------------------------------------------------------------
# Estado de sesion
# --------------------------------------------------------------------------
if "cart" not in st.session_state:
    st.session_state.cart = []
if "step" not in st.session_state:
    st.session_state.step = "form"
if "last_codigo_pedido" not in st.session_state:
    st.session_state.last_codigo_pedido = None
# Fecha de despacho deseada: por defecto, segun la tabla fija
# DIAS_HASTA_DESPACHO de arriba (lunes/martes->jueves,
# miercoles/jueves->sabado, viernes/sabado/domingo->martes) -- ajustado
# 2026-10-27 a partir de la version anterior (2026-10-26), que buscaba
# "la proxima martes/jueves/sabado" sin mas y por eso no coincidia con
# esta tabla en casos como miercoles (antes daba jueves, el negocio
# siempre quiso sabado). Se inicializan aca -- junto al resto del estado
# de sesion -- y se sincronizan con el callback _sync_fecha_despacho de
# mas abajo cada vez que cambia la fecha de solicitud; el usuario puede
# corregir la fecha de despacho a mano despues sin que se le sobreescriba
# solo.
if "fecha_solicitud_input" not in st.session_state:
    st.session_state.fecha_solicitud_input = date.today()
if "fecha_despacho_input" not in st.session_state:
    st.session_state.fecha_despacho_input = fecha_despacho_segun_dia_solicitud(date.today())


def _sync_fecha_despacho():
    """Callback de on_change del date_input de 'Fecha de la solicitud':
    recalcula la fecha de despacho sugerida segun la tabla fija
    DIAS_HASTA_DESPACHO, a partir de la nueva fecha de solicitud. Como
    corre antes del rerun y escribe directo en session_state (no via el
    parametro value= del widget), es el patron recomendado por Streamlit
    para sincronizar dos widgets sin chocar con el valor que el usuario ya
    haya escrito."""
    st.session_state.fecha_despacho_input = fecha_despacho_segun_dia_solicitud(
        st.session_state.fecha_solicitud_input
    )


gc = get_gspread_client()
if gc is None:
    st.error(
        "No se encontraron credenciales de Google en `st.secrets`. Copia "
        "`.streamlit/secrets.toml.example` a `.streamlit/secrets.toml` y completa "
        "la seccion `[gcp_oauth]` (o `[gcp_service_account]`) — ver README.md."
    )
    st.stop()

try:
    clients = load_clients()
    products = load_products()
    # Desde 2026-11-30 ya no se asegura el encabezado de la hoja de
    # destino aqui -- la app ya no escribe esa hoja directamente (ver
    # append_order_to_sheet/marcar_pedido_recibido). Esa responsabilidad
    # pasa a sync_to_sheets.py, que corre aparte como Render Cron Job.
except Exception as e:
    st.error(f"No se pudo conectar con Google Sheets: {e}")
    st.stop()

# El mapa de nombres comerciales es un "nice to have": si por lo que sea no
# se puede leer (permisos, hoja movida, etc.), la app sigue funcionando con
# el matching de respaldo en vez de detenerse.
try:
    nc_rows = load_nombre_comercial_map()
except Exception as e:
    nc_rows = []
    # Se imprime el error real a los logs de Streamlit Cloud (Manage app ->
    # Logs) -- antes el except lo descartaba por completo y no quedaba
    # registro de la causa real cuando aparecia el warning. Agregado
    # 2026-11-05 a raiz de un reporte de este mismo tipo de warning en
    # load_client_master (ver abajo).
    print(f"[nc_rows] No se pudo leer el mapa de Razon Social/Nombre Comercial: {e!r}")
    st.warning(
        "No se pudo leer el mapa de Razon Social/Nombre Comercial -- se usa "
        "el matching de respaldo (lista de clientes) mientras tanto.",
        icon="⚠️",
    )

# Igual que el mapa de nombres comerciales: la base de clientes activos
# (razon social oficial + NIT) es un "nice to have" para completar esas dos
# columnas en la hoja de destino -- si falla, el pedido se sigue guardando
# normalmente, solo sin razon social/NIT.
try:
    client_master_rows = load_client_master()
except Exception as e:
    client_master_rows = []
    # Idem arriba: se imprime el error real a los logs de Streamlit Cloud
    # para poder diagnosticar la causa la proxima vez que aparezca este
    # warning, en vez de quedarnos solo con el mensaje generico.
    print(f"[client_master_rows] No se pudo leer la base de clientes activos: {e!r}")
    st.warning(
        "No se pudo leer la base de clientes activos -- el pedido se "
        "guardara sin Razon Social/NIT.",
        icon="⚠️",
    )

if not clients:
    st.warning("No se encontraron clientes en la hoja de origen.")
if not products:
    st.warning("No se encontraron productos con precio en la hoja de origen.")

product_names = [p["producto"] for p in products]
product_by_name = {p["producto"]: p for p in products}


tab_pedido, tab_verificacion, tab_estado = st.tabs(
    ["📦 Hacer Pedido", "📨 Verificación de Pedido", "✅ Confirmar Recepción"]
)

# ==========================================================================
# TAB 1: Hacer pedido
# ==========================================================================
with tab_pedido:
    # ----------------------------------------------------------------------
    # PASO 1: formulario de pedido
    # ----------------------------------------------------------------------
    if st.session_state.step == "form":
        col1, col2 = st.columns(2)
        with col1:
            fecha_solicitud = st.date_input(
                "Fecha de la solicitud",
                key="fecha_solicitud_input",
                on_change=_sync_fecha_despacho,
            )
        with col2:
            opciones_despacho = proximas_fechas_despacho_validas(
                st.session_state.fecha_solicitud_input, cantidad=6
            )
            fecha_despacho = st.selectbox(
                "Fecha de despacho deseada",
                options=opciones_despacho,
                format_func=lambda d: f"{d.strftime('%Y-%m-%d')} ({_DIAS_SEMANA_ES[d.weekday()]})",
                key="fecha_despacho_input",
                help="Solo se puede despachar martes, jueves o sabado.",
            )

        cliente = st.text_input(
            "Nombre de Punto",
            placeholder="Escribe el nombre de tu punto...",
            help="Escribe el nombre tal como lo conoces. No mostramos la lista de otros puntos.",
        )

        st.divider()
        st.subheader("Agregar productos")

        with st.form("add_item_form", clear_on_submit=True):
            c1, c2 = st.columns([2, 1])
            with c1:
                producto_sel = st.selectbox(
                    "Producto",
                    options=product_names,
                    index=None,
                    placeholder="Selecciona un producto...",
                )
            with c2:
                cantidad = st.number_input("Cantidad", min_value=0.0, value=1.0, step=0.5)

            add_clicked = st.form_submit_button("➕ Agregar al pedido", use_container_width=True)

            if add_clicked:
                if not producto_sel:
                    st.warning("Selecciona un producto antes de agregarlo.")
                elif cantidad <= 0:
                    st.warning("La cantidad debe ser mayor a 0.")
                else:
                    p = product_by_name[producto_sel]
                    st.session_state.cart.append(
                        {
                            "producto": p["producto"],
                            "unidad": p["unidad"],
                            "cantidad": cantidad,
                            "codigo": p.get("codigo", ""),
                        }
                    )
                    st.rerun()

        # Carrito actual
        if st.session_state.cart:
            st.subheader("Tu pedido")
            for idx, it in enumerate(st.session_state.cart):
                cc1, cc2, cc3 = st.columns([3, 1.5, 0.6])
                cc1.write(it["producto"])
                cc2.write(f"{it['cantidad']:g} {it['unidad']}")
                if cc3.button("🗑️", key=f"del_{idx}"):
                    st.session_state.cart.pop(idx)
                    st.rerun()

            st.write("")
            if st.button("Revisar y confirmar pedido ➜", type="primary", use_container_width=True):
                if not cliente or not cliente.strip():
                    st.warning("Escribe el nombre de tu punto antes de continuar.")
                elif not st.session_state.cart:
                    st.warning("Agrega al menos un producto antes de continuar.")
                else:
                    sugerido, similitud, _fuente, razon_social_mapa = resolve_cliente(cliente, clients, nc_rows)
                    razon_social, nit = resolve_nit(razon_social_mapa, client_master_rows)
                    st.session_state.review_data = {
                        "cliente": cliente.strip(),
                        "cliente_sugerido": sugerido,
                        "similitud": similitud,
                        "fecha_solicitud": fecha_solicitud,
                        "fecha_despacho": fecha_despacho,
                        "razon_social": razon_social,
                        "nit": nit,
                    }
                    st.session_state.step = "review"
                    st.rerun()
        else:
            st.info("Aun no has agregado productos a tu pedido.")

    # ----------------------------------------------------------------------
    # PASO 2: revision y confirmacion
    # ----------------------------------------------------------------------
    elif st.session_state.step == "review":
        data = st.session_state.review_data
        st.subheader("Revisa tu pedido antes de enviarlo")

        r1, r2, r3 = st.columns(3)
        r1.metric("Punto", data["cliente"])
        r2.metric("Fecha solicitud", data["fecha_solicitud"].strftime("%Y-%m-%d"))
        r3.metric("Fecha despacho", data["fecha_despacho"].strftime("%Y-%m-%d"))

        if data.get("razon_social"):
            st.caption(
                f"Facturacion: **{data['razon_social']}**"
                + (f" · NIT {data['nit']}" if data.get("nit") else " · NIT no encontrado")
            )

        st.write("")
        for it in st.session_state.cart:
            cc1, cc2 = st.columns([3, 1.5])
            cc1.write(f"**{it['producto']}**")
            cc2.write(f"{it['cantidad']:g} {it['unidad']}")

        st.write("")
        b1, b2 = st.columns(2)
        if b1.button("← Corregir pedido", use_container_width=True):
            st.session_state.step = "form"
            st.rerun()

        if b2.button("✅ Confirmar y enviar pedido", type="primary", use_container_width=True):
            if data["fecha_despacho"].weekday() not in DIAS_DESPACHO_VALIDOS:
                # Respaldo por si llega una fecha invalida por cualquier via
                # distinta al selector (p.ej. un valor viejo en session_state)
                # -- nunca deberia guardarse un pedido con un dia sin despacho.
                st.error(
                    "La fecha de despacho debe caer en martes, jueves o "
                    "sabado. Vuelve a 'Corregir pedido' y elige una fecha valida."
                )
                st.stop()
            codigo_pedido = f"{datetime.now():%y%m%d}-{uuid.uuid4().hex[:5].upper()}"
            # Log de inicio: queda constancia de que el servidor SI llego a
            # intentar este guardado (util para distinguir un fallo real de
            # guardado de un caso donde el navegador del punto muestra la
            # pantalla de exito sin que el servidor haya corrido este bloque
            # -- p.ej. por una reconexion de WebSocket a mitad de la accion).
            print(
                f"[PEDIDO INICIO] codigo={codigo_pedido} "
                f"cliente={data['cliente']!r} items={len(st.session_state.cart)}"
            )
            try:
                _con_reintentos(
                    append_order_to_sheet,
                    codigo_pedido=codigo_pedido,
                    fecha_solicitud=data["fecha_solicitud"],
                    fecha_despacho=data["fecha_despacho"],
                    cliente=data["cliente"],
                    cliente_sugerido=data["cliente_sugerido"],
                    similitud=data["similitud"],
                    items=st.session_state.cart,
                    razon_social=data.get("razon_social", ""),
                    nit=data.get("nit", ""),
                )
                print(f"[PEDIDO OK] codigo={codigo_pedido} cliente={data['cliente']!r}")
                _pedidos_pendientes_rows.clear()
                st.session_state.last_codigo_pedido = codigo_pedido
                st.session_state.step = "done"
                st.rerun()
            except Exception as e:
                # Se agoto los reintentos -- este si es un pedido realmente
                # perdido. Se imprime TODO el contexto a los logs (codigo,
                # cliente, items) para poder reconstruirlo a mano si hace
                # falta, y se le pide explicitamente al punto que no asuma
                # que quedo guardado.
                print(
                    f"[PEDIDO PERDIDO] codigo={codigo_pedido} "
                    f"cliente={data['cliente']!r} "
                    f"items={st.session_state.cart!r} error={e!r}"
                )
                st.error(
                    f"⚠️ No se pudo enviar el pedido (codigo de referencia: "
                    f"{codigo_pedido}). **No quedo guardado.** Por favor "
                    "espera un momento e intenta de nuevo con el boton "
                    "'Confirmar y enviar pedido'. Si te vuelve a fallar, "
                    "avisale directamente a Nutrienti con este codigo de "
                    "referencia."
                )

    # ----------------------------------------------------------------------
    # PASO 3: confirmacion final
    # ----------------------------------------------------------------------
    elif st.session_state.step == "done":
        st.success("🎉 ¡Tu pedido fue enviado con exito!")
        if st.session_state.last_codigo_pedido:
            st.write(f"Codigo de tu pedido: **{st.session_state.last_codigo_pedido}**")
        st.write(
            "Nuestro equipo va a verificar que el pedido quedo registrado "
            "correctamente -- puedes revisar ese estado en la pestaña "
            "**📨 Verificación de Pedido**. Cuando recibas la mercancia, "
            "confirma la recepcion en la pestaña **Confirmar Recepción**."
        )

        if st.button("Hacer otro pedido"):
            st.session_state.cart = []
            st.session_state.step = "form"
            # Se recalculan a mano en vez de dejar que los widgets "recuerden"
            # su valor solo: el selectbox de fecha de despacho no se renderiza
            # mientras step == "done", y se vio en produccion (2026-11-06) que
            # al volver a "form" caia en la primera opcion de la lista (el
            # mismo dia de la solicitud) en vez de mantener la sugerencia
            # correcta de la tabla DIAS_HASTA_DESPACHO. Forzar ambos valores
            # aca garantiza el default correcto en cada pedido nuevo, sin
            # depender de ese comportamiento del widget.
            st.session_state.fecha_solicitud_input = date.today()
            st.session_state.fecha_despacho_input = fecha_despacho_segun_dia_solicitud(
                date.today()
            )
            st.rerun()

# ==========================================================================
# TAB 2: Verificacion de pedido (confirmacion por parte de la empresa)
# ==========================================================================
with tab_verificacion:
    st.subheader("Verifica si tu pedido ya fue confirmado por Nutrienti")
    st.caption(
        "Cuando envias un pedido, nuestro equipo revisa que haya quedado "
        "registrado correctamente antes de darlo por confirmado. Aca puedes "
        "ver el estado de tus pedidos de los ultimos 30 dias."
    )
    busqueda_verificacion = st.text_input(
        "Nombre de Punto",
        placeholder="Escribe el nombre de tu punto...",
        help="Escribe el nombre tal como lo conoces. No mostramos la lista de otros puntos.",
        key="busqueda_punto_verificacion",
    )

    if busqueda_verificacion and busqueda_verificacion.strip():
        sug_v, sim_v, _fuente_v, _razon_v = resolve_cliente(busqueda_verificacion, clients, nc_rows)
        if not sug_v or sim_v < 60:
            st.info("No encontramos un punto que coincida con ese nombre.")
        else:
            items_verificacion = confirmaciones_para(sug_v)
            if not items_verificacion:
                st.info(f"**{sug_v}** no tiene pedidos registrados en los ultimos 30 dias.")
            else:
                st.caption(f"Pedidos de **{sug_v}**:")
                for codigo, info in items_verificacion:
                    with st.container(border=True):
                        c1, c2 = st.columns([3, 2])
                        c1.markdown(f"**Pedido {codigo}**  \nFecha solicitud: {info['fecha_solicitud']}")
                        if info["confirmado"]:
                            c2.success("✅ Confirmado")
                        else:
                            c2.warning("⏳ Pendiente de confirmar")
    else:
        st.info("Escribe el nombre de tu punto para ver el estado de tus pedidos.")

# ==========================================================================
# TAB 3: Confirmar recepcion ("Mis Pedidos")
# ==========================================================================
with tab_estado:
    st.subheader("Consulta y confirma tus pedidos pendientes")
    busqueda = st.text_input(
        "Nombre de Punto",
        placeholder="Escribe el nombre de tu punto...",
        help="Escribe el nombre tal como lo conoces. No mostramos la lista de otros puntos.",
        key="busqueda_punto",
    )

    if busqueda and busqueda.strip():
        sugerido, similitud, _fuente, _razon_social_mapa = resolve_cliente(busqueda, clients, nc_rows)
        if not sugerido or similitud < 60:
            st.info("No encontramos un punto que coincida con ese nombre.")
        else:
            pedidos = pedidos_pendientes_para(sugerido)
            if not pedidos:
                st.success(f"**{sugerido}** no tiene pedidos pendientes por confirmar. 🎉")
            else:
                st.caption(f"Pedidos pendientes de **{sugerido}**:")
                for codigo, pedido in pedidos.items():
                    with st.container(border=True):
                        st.markdown(f"**Pedido {codigo}**")
                        c1, c2 = st.columns(2)
                        c1.write(f"Fecha solicitud: {pedido['fecha_solicitud']}")
                        c2.write(f"Fecha despacho: {pedido['fecha_despacho']}")
                        for it in pedido["items"]:
                            st.write(f"- {it['producto']}: {it['cantidad']} {it['unidad']}")

                        obs_key = f"obs_{codigo}"
                        st.text_area(
                            "Observaciones",
                            key=obs_key,
                            placeholder="Ej: llego todo completo, o falto/vino mal 1kg de...",
                        )
                        if st.button("✅ Pedido Recibido", key=f"recibido_{codigo}", type="primary"):
                            n = marcar_pedido_recibido(codigo, st.session_state.get(obs_key, ""))
                            if n:
                                st.success(f"¡Gracias! Marcamos el pedido {codigo} como recibido.")
                                st.rerun()
                            else:
                                st.error("No se pudo actualizar el pedido, intenta de nuevo.")
    else:
        st.info("Escribe el nombre de tu punto para ver tus pedidos pendientes.")

# --------------------------------------------------------------------------
# Admin oculto: construir/actualizar la matriz de precios por cliente.
# Solo aparece si la URL de la app incluye ?admin=matriz -- un cliente
# normal nunca ve ni activa esto por accidente.
# --------------------------------------------------------------------------
try:
    _query_params = dict(st.query_params)
except Exception:
    _raw_qp = st.experimental_get_query_params()
    _query_params = {k: (v[0] if isinstance(v, list) else v) for k, v in _raw_qp.items()}

if _query_params.get("admin") == "matriz":
    st.divider()
    st.subheader("🔧 Admin: matriz de precios por cliente")
    st.caption(
        "Crea o actualiza la pestaña 'matriz precios' en la hoja de productos "
        "(una fila por cliente, una columna por producto). Las celdas en "
        "verde son precios reales conocidos para ese cliente -- esos mismos "
        "productos son, en general, los que ese cliente pide habitualmente. "
        "El resto de celdas usa el precio mas comun entre los demas clientes."
    )
    if st.button("Construir / actualizar matriz de precios"):
        with st.spinner("Construyendo matriz..."):
            try:
                stats = build_price_matrix()
                st.success(
                    f"Listo: {stats['clientes']} clientes x {stats['productos']} productos. "
                    f"{stats['celdas_reales']} celdas con precio real (resaltadas en verde), "
                    f"{stats['celdas_fallback']} con precio de respaldo."
                )
            except Exception as e:
                st.error(f"No se pudo construir la matriz: {e}")

    _unresolved = load_unresolved_prices()
    if _unresolved:
        with st.expander(
            f"⚠️ {len(_unresolved)} precios de la fuente original que no se pudieron "
            "asignar a un cliente exacto (no estan en la matriz, revisar manualmente)"
        ):
            st.dataframe(_unresolved, use_container_width=True)

# --------------------------------------------------------------------------
# Admin oculto: confirmar pedidos recibidos (panel con PIN).
# Solo aparece si la URL de la app incluye ?admin=pedidos -- un punto
# normal nunca ve ni activa esto por accidente. Agregado 2026-12-01, ver
# seccion "Confirmacion del pedido por parte de la empresa" mas arriba.
# --------------------------------------------------------------------------
if _query_params.get("admin") == "pedidos":
    st.divider()
    st.subheader("🔒 Panel Nutrienti: confirmar pedidos recibidos")

    PIN_ADMIN_PEDIDOS = "246810"
    if "pin_pedidos_ok" not in st.session_state:
        st.session_state.pin_pedidos_ok = False

    if not st.session_state.pin_pedidos_ok:
        pin_input = st.text_input("PIN", type="password", key="pin_pedidos_input")
        if st.button("Entrar", key="pin_pedidos_entrar"):
            if pin_input == PIN_ADMIN_PEDIDOS:
                st.session_state.pin_pedidos_ok = True
                st.rerun()
            else:
                st.error("PIN incorrecto.")
    else:
        st.caption(
            "Pedidos que llegaron al sistema (Supabase, en vivo -- sin el "
            "rezago de la hoja de Google Sheets) y que aun no han sido "
            "confirmados. Al marcar 'Confirmado', el punto podra verlo en su "
            "pestaña **Verificación de Pedido**."
        )
        pendientes_confirmar = pedidos_sin_confirmar()
        if not pendientes_confirmar:
            st.success("No hay pedidos pendientes de confirmar. 🎉")
        else:
            st.caption(f"{len(pendientes_confirmar)} pedido(s) pendiente(s), del mas viejo al mas nuevo:")
            for codigo, info in pendientes_confirmar:
                with st.container(border=True):
                    nombre_mostrar = info.get("cliente_sugerido") or info.get("cliente_texto") or "(sin nombre)"
                    st.markdown(f"**Pedido {codigo}** — {nombre_mostrar}")
                    st.caption(
                        f"Solicitud: {info['fecha_solicitud']} · Despacho: {info['fecha_despacho']} "
                        f"· Registrado: {info['fecha_hora_registro']}"
                    )
                    if info.get("razon_social"):
                        st.caption(f"Facturacion: {info['razon_social']} · NIT {info.get('nit') or 'no encontrado'}")
                    for it in info["items"]:
                        st.write(f"- {it['producto']}: {it['cantidad']} {it['unidad']}")
                    if st.button("✅ Marcar confirmado", key=f"confirmar_empresa_{codigo}", type="primary"):
                        n = confirmar_pedido_empresa(codigo)
                        if n:
                            st.success(f"Pedido {codigo} confirmado.")
                            st.rerun()
                        else:
                            st.error("No se pudo confirmar, intenta de nuevo.")
