"""
Nutrienti - Sincronizacion Supabase -> Google Sheets

Desde 2026-11-30, Supabase (tabla `pedidos`) es la fuente de verdad: el
formulario (app.py) escribe ahi directo, no en Google Sheets. Este script
aparte copia lo nuevo/actualizado hacia la hoja de Google Sheets de
destino, para que el equipo de Nutrienti la siga viendo como siempre.

Pensado para correr como un Render "Cron Job" (servicio aparte del web
service), cada 15-60 minutos (el que se elija al crearlo). Usa los mismos
secrets que app.py (st.secrets via .streamlit/secrets.toml), asi que debe
tener el mismo Secret File agregado en su configuracion de Render.

Uso manual (para probar localmente o a mano):
    python sync_to_sheets.py
"""
import streamlit as st
import gspread
from gspread.utils import rowcol_to_a1
from google.oauth2.credentials import Credentials as UserCredentials
from google.auth.transport.requests import Request
from supabase import create_client

DEST_SHEET_ID = "1WKkqvaM27VDxCviwNPWKEI5xKblDH-vgQEi9_5oiQNY"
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
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


def get_gspread_client():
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


def get_supabase_client():
    cfg = st.secrets["supabase"]
    return create_client(cfg["url"], cfg["key"])


def ensure_dest_headers(ws):
    current = ws.row_values(1)
    if current != DEST_HEADERS:
        ws.batch_clear(["A1:Z1"])
        ws.update("A1", [DEST_HEADERS])


def fila_desde_pedido(p):
    return [
        p.get("fecha_solicitud", "") or "",
        p.get("fecha_despacho", "") or "",
        p.get("cliente_texto", "") or "",
        p.get("cliente_sugerido", "") or "",
        p.get("similitud", "") if p.get("similitud") is not None else "",
        p.get("producto", "") or "",
        p.get("unidad", "") or "",
        p.get("cantidad", "") if p.get("cantidad") is not None else "",
        p.get("codigo_pedido", "") or "",
        p.get("estado", "") or "",
        p.get("fecha_recepcion", "") or "",
        p.get("observaciones", "") or "",
        p.get("razon_social", "") or "",
        p.get("nit", "") or "",
        p.get("codigo_producto", "") or "",
        p.get("fecha_hora_registro", "") or "",
    ]


def sincronizar_nuevos(sb, ws):
    """Agrega a la hoja los pedidos que nunca se han escrito ahi
    (synced_to_sheets = false). Usa append_rows (endpoint seguro para
    escrituras concurrentes, aunque aqui solo corre este script, no hay
    concurrencia real)."""
    resp = sb.table("pedidos").select("*").eq("synced_to_sheets", False).execute()
    nuevos = resp.data
    if not nuevos:
        print("[SYNC] sin pedidos nuevos por agregar")
        return

    filas = [fila_desde_pedido(p) for p in nuevos]
    ws.append_rows(filas, value_input_option="USER_ENTERED")

    ids = [p["id"] for p in nuevos]
    sb.table("pedidos").update({"synced_to_sheets": True}).in_("id", ids).execute()
    print(f"[SYNC] {len(nuevos)} pedidos nuevos agregados a la hoja (ids={ids})")


def sincronizar_actualizaciones(sb, ws):
    """Refleja en la hoja los cambios de Estado/Fecha Recepcion/
    Observaciones de pedidos que ya estaban sincronizados (p.ej. alguien
    le dio 'Pedido Recibido' despues de que el pedido ya estaba en la
    hoja). Busca las filas por Codigo Pedido, igual que antes lo hacia
    `marcar_pedido_recibido` directo en app.py."""
    resp = (
        sb.table("pedidos")
        .select("*")
        .eq("synced_to_sheets", True)
        .eq("estado_actualizado_en_sheets", False)
        .execute()
    )
    actualizados = resp.data
    if not actualizados:
        print("[SYNC] sin actualizaciones de estado por reflejar")
        return

    headers = ws.row_values(1)
    col_codigo = headers.index("Codigo Pedido") + 1
    col_estado = headers.index("Estado") + 1
    col_fecha_recepcion = headers.index("Fecha Recepcion") + 1
    col_obs = headers.index("Observaciones") + 1

    updates = []
    ids_ok = []
    for p in actualizados:
        cells = ws.findall(p["codigo_pedido"], in_column=col_codigo)
        if not cells:
            # El pedido dice que ya esta sincronizado pero no se
            # encuentra en la hoja por codigo -- no debería pasar, se
            # deja sin marcar para reintentar en la proxima corrida y
            # que quede rastro en vez de darlo por hecho silenciosamente.
            print(
                f"[SYNC] aviso: codigo {p['codigo_pedido']!r} marcado "
                "sincronizado pero no encontrado en la hoja -- se "
                "reintenta en la proxima corrida"
            )
            continue
        for cell in cells:
            updates.append(
                {"range": rowcol_to_a1(cell.row, col_estado), "values": [[p.get("estado", "")]]}
            )
            updates.append(
                {
                    "range": rowcol_to_a1(cell.row, col_fecha_recepcion),
                    "values": [[p.get("fecha_recepcion", "") or ""]],
                }
            )
            updates.append(
                {
                    "range": rowcol_to_a1(cell.row, col_obs),
                    "values": [[p.get("observaciones", "") or ""]],
                }
            )
        ids_ok.append(p["id"])

    if updates:
        ws.batch_update(updates, value_input_option="USER_ENTERED")
    if ids_ok:
        sb.table("pedidos").update({"estado_actualizado_en_sheets": True}).in_(
            "id", ids_ok
        ).execute()
    print(f"[SYNC] {len(ids_ok)} pedidos actualizados (Estado) en la hoja")


def main():
    sb = get_supabase_client()
    gc = get_gspread_client()
    ws = gc.open_by_key(DEST_SHEET_ID).sheet1
    ensure_dest_headers(ws)
    sincronizar_nuevos(sb, ws)
    sincronizar_actualizaciones(sb, ws)


if __name__ == "__main__":
    main()
