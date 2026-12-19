from datetime import datetime
import io
import os
import re
import urllib.request
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="P0004 v1.2 | Cotizador Interactivo - DP World",
    page_icon="🚢",
    layout="wide",
)

ARCHIVOS_EXCEL = [
    "Cotizador_Interactivo_DPWorld_GISSAT_conPerfil vs0.xlsx",
]

# Enlace de compartir del archivo en Google Drive (vs0 con perfiles y Core seleccionable)
DRIVE_EXCEL_URL = "https://docs.google.com/spreadsheets/d/1MsF_8xOJ5FUZ8XCir86MCxbDCpSFnom9IyQTlE_5qTw/edit?gid=1663093620#gid=1663093620"


def _extraer_url_descarga_drive(url_o_id: str):
    if not url_o_id:
        return None
    s = url_o_id.strip()
    if "docs.google.com/spreadsheets/d/" in s:
        m_gs = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", s)
        if m_gs:
            return f"https://docs.google.com/spreadsheets/d/{m_gs.group(1)}/export?format=xlsx"
    if re.fullmatch(r"[A-Za-z0-9_-]{20,}", s):
        return f"https://drive.google.com/uc?export=download&id={s}"
    m = re.search(r"/d/([A-Za-z0-9_-]+)", s) or re.search(r"[?&]id=([A-Za-z0-9_-]+)", s)
    if m:
        return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    return s


@st.cache_data(ttl=60, show_spinner=False)
def _descargar_excel_drive(url_descarga: str):
    req = urllib.request.Request(url_descarga, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        data = resp.read()
    # Evita leer páginas HTML de confirmación/login de Google Drive si el archivo no es público
    if data[:2] == b"PK":
        return data
    return None


def resolver_archivo_excel():
    url_cfg = os.getenv("DRIVE_EXCEL_URL", "")
    if not url_cfg:
        try:
            url_cfg = st.secrets.get("DRIVE_EXCEL_URL", "")
        except Exception:
            url_cfg = ""
    if not url_cfg:
        url_cfg = DRIVE_EXCEL_URL
    url_dl = _extraer_url_descarga_drive(url_cfg)
    if url_dl:
        try:
            contenido = _descargar_excel_drive(url_dl)
            if contenido:
                # Se lee directo en memoria (BytesIO) para evitar Cotizador_Drive_Cache.xlsx en disco
                return io.BytesIO(contenido)
        except Exception:
            pass
    for f in ARCHIVOS_EXCEL:
        if os.path.exists(f):
            return f
    return ARCHIVOS_EXCEL[-1]


def _abrir_excel_file(fuente):
    if isinstance(fuente, io.BytesIO):
        fuente.seek(0)
        return pd.ExcelFile(fuente)
    return pd.ExcelFile(fuente)


def _leer_hoja_excel(fuente, sheet_name, header=None):
    if isinstance(fuente, io.BytesIO):
        fuente.seek(0)
        return pd.read_excel(fuente, sheet_name=sheet_name, header=header)
    return pd.read_excel(fuente, sheet_name=sheet_name, header=header)


def es_numero(val):
    try:
        if pd.isna(val):
            return False
        float(val)
        return True
    except Exception:
        return False


ARCHIVO_EXCEL = resolver_archivo_excel()


def cargar_dias_fases_cronograma(default_f0=2.0, default_f4=2.0):
    """Lee Duración Total (Días) de Fase 0 y Fase 4 desde la hoja Cronograma_v3."""
    f0_tec, f0_gest = 1.0, 1.0
    f4_tec, f4_gest = 0.0, 2.0
    f0_dur, f4_dur = None, None
    try:
        xl = _abrir_excel_file(ARCHIVO_EXCEL)
        hoja_crono = next((h for h in xl.sheet_names if "crono" in h.lower()), None)
        if hoja_crono:
            df_c = _leer_hoja_excel(ARCHIVO_EXCEL, sheet_name=hoja_crono, header=None)
            for r in range(len(df_c)):
                fase_lbl = str(df_c.iloc[r, 1]).strip().lower() if len(df_c.columns) > 1 and pd.notna(df_c.iloc[r, 1]) else ""
                if fase_lbl in ("fase 0", "fase 4"):
                    d_tec = float(df_c.iloc[r, 3]) if len(df_c.columns) > 3 and es_numero(df_c.iloc[r, 3]) else None
                    d_ges = float(df_c.iloc[r, 4]) if len(df_c.columns) > 4 and es_numero(df_c.iloc[r, 4]) else None
                    d_dur = float(df_c.iloc[r, 5]) if len(df_c.columns) > 5 and es_numero(df_c.iloc[r, 5]) else None
                    calc_dur = d_dur if d_dur is not None else (
                        ((d_tec or 0.0) + (d_ges or 0.0)) if (d_tec is not None or d_ges is not None) else None
                    )
                    if fase_lbl == "fase 0":
                        if d_tec is not None:
                            f0_tec = d_tec
                        if d_ges is not None:
                            f0_gest = d_ges
                        if calc_dur is not None:
                            f0_dur = calc_dur
                    elif fase_lbl == "fase 4":
                        if d_tec is not None:
                            f4_tec = d_tec
                        if d_ges is not None:
                            f4_gest = d_ges
                        if calc_dur is not None:
                            f4_dur = calc_dur
    except Exception:
        pass
    dias_f0 = f0_dur if f0_dur is not None else default_f0
    dias_f4 = f4_dur if f4_dur is not None else default_f4
    dias_gest_extra = max(0.0, (dias_f0 - f0_tec) + (dias_f4 - f4_tec))
    return dias_f0, dias_f4, dias_gest_extra


def cargar_estilos_excel():
    estilos = {
        "TITULO_GENERAL": {"fondo": "#F4F7F9", "letra": "#1B365D", "sombra": "2px 2px 4px rgba(0,0,0,0.15)"},
        "SECCION_1_FIJO": {"fondo": "#1B365D", "letra": "#FFFFFF", "sombra": "0 4px 8px rgba(27,54,93,0.25)"},
        "SECCION_2_EXTRACCION": {"fondo": "#0F766E", "letra": "#FFFFFF", "sombra": "0 4px 8px rgba(15,118,110,0.25)"},
        "SECCION_3_VISUALIZACION": {"fondo": "#334155", "letra": "#FFFFFF", "sombra": "0 4px 8px rgba(51,65,85,0.25)"},
        "TARJETA_RESUMEN": {"fondo": "#FFFFFF", "letra": "#1B365D", "sombra": "0 4px 12px rgba(0,0,0,0.08)"},
        "TABLA_COMPARATIVA": {"fondo": "#F1F5F9", "letra": "#0F172A", "sombra": "0 4px 10px rgba(0,0,0,0.08)"},
    }
    try:
        xl = _abrir_excel_file(ARCHIVO_EXCEL)
        hoja_vis = next((h for h in xl.sheet_names if "visual" in h.lower() or "color" in h.lower()), None)
        if hoja_vis:
            df_vis = _leer_hoja_excel(ARCHIVO_EXCEL, sheet_name=hoja_vis, header=0)
            for _, row in df_vis.iterrows():
                clave = str(row.iloc[0]).strip().upper()
                if clave in estilos:
                    if pd.notna(row.iloc[1]) and str(row.iloc[1]).strip():
                        estilos[clave]["fondo"] = str(row.iloc[1]).strip()
                    if pd.notna(row.iloc[2]) and str(row.iloc[2]).strip():
                        estilos[clave]["letra"] = str(row.iloc[2]).strip()
                    if len(row) > 3 and pd.notna(row.iloc[3]) and str(row.iloc[3]).strip():
                        estilos[clave]["sombra"] = str(row.iloc[3]).strip()
    except Exception:
        pass
    return estilos


est = cargar_estilos_excel()
c_bg = est["TITULO_GENERAL"]["fondo"]
c_h1 = est["TITULO_GENERAL"]["letra"]
s_h1 = est["TITULO_GENERAL"]["sombra"]
c_s1_bg = est["SECCION_1_FIJO"]["fondo"]
c_s1_fg = est["SECCION_1_FIJO"]["letra"]
s_s1 = est["SECCION_1_FIJO"]["sombra"]
c_s2_bg = est["SECCION_2_EXTRACCION"]["fondo"]
c_s2_fg = est["SECCION_2_EXTRACCION"]["letra"]
s_s2 = est["SECCION_2_EXTRACCION"]["sombra"]
c_s3_bg = est["SECCION_3_VISUALIZACION"]["fondo"]
c_s3_fg = est["SECCION_3_VISUALIZACION"]["letra"]
s_s3 = est["SECCION_3_VISUALIZACION"]["sombra"]
c_tr_bg = est["TARJETA_RESUMEN"]["fondo"]
c_tr_fg = est["TARJETA_RESUMEN"]["letra"]
s_tr = est["TARJETA_RESUMEN"]["sombra"]
c_tc_bg = est["TABLA_COMPARATIVA"]["fondo"]
c_tc_fg = est["TABLA_COMPARATIVA"]["letra"]
s_tc = est["TABLA_COMPARATIVA"]["sombra"]

css_lines = [
    "<style>",
    ".main { background-color: " + c_bg + "; }",
    "h1 { color: " + c_h1 + " !important; text-shadow: " + s_h1 + "; }",
    ".sec-1 { background-color: " + c_s1_bg + "; color: " + c_s1_fg + "; box-shadow: " + s_s1 + "; padding: 10px 16px; border-radius: 8px; font-weight: 700; font-size: 15px; margin: 0 0 10px 0; }",
    ".sec-2 { background-color: " + c_s2_bg + "; color: " + c_s2_fg + "; box-shadow: " + s_s2 + "; padding: 10px 16px; border-radius: 8px; font-weight: 700; font-size: 15px; margin: 14px 0 10px 0; }",
    ".sec-3 { background-color: " + c_s3_bg + "; color: " + c_s3_fg + "; box-shadow: " + s_s3 + "; padding: 10px 16px; border-radius: 8px; font-weight: 700; font-size: 15px; margin: 14px 0 10px 0; }",
    "div.stButton > button { width: 100%; text-align: left; padding: 12px 16px; border-radius: 10px; border: 1.5px solid #CBD5E0; background-color: #FFFFFF; color: #1A202C; font-weight: 500; white-space: normal; height: auto; line-height: 1.4; cursor: pointer; }",
    "div.stButton > button:hover { border-color: #2B6CB0; background-color: #EBF8FF; }",
    'div.stButton > button[kind="primary"] { border: 2px solid ' + c_s2_bg + "; background-color: #EBF4FF; color: " + c_s2_bg + "; font-weight: 700; }",
    ".resumen-header { background-color: " + c_tr_bg + "; color: " + c_tr_fg + "; border-top: 6px solid " + c_tr_fg + "; border-radius: 10px; padding: 14px 18px; margin-bottom: 12px; box-shadow: " + s_tr + "; font-size: 20px; font-weight: 700; }",
    ".badge-fijo { background-color: #FEFCBF; color: #744210; padding: 12px 16px; border-radius: 8px; border-left: 5px solid #D69E2E; font-size: 14px; margin-bottom: 12px; }",
    ".flujo-box { background-color: " + c_s2_bg + "; color: #FFFFFF; padding: 12px; border-radius: 8px; font-family: monospace; font-size: 13px; text-align: center; margin: 12px 0; }",
    ".comp-banner { background-color: #EBF8FF; border: 1.5px solid #3182CE; border-radius: 10px; padding: 12px 16px; margin-bottom: 12px; color: #1A365D; }",
    ".propuesta-formal { display: none; background-color: #FFFFFF; color: #1A202C; border: 1px solid #CBD5E0; border-top: 6px solid #1B365D; border-radius: 10px; padding: 20px 24px; font-size: 12.5px; }",
    ".pf-head { display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2px solid #1B365D; padding-bottom: 10px; margin-bottom: 12px; }",
    ".pf-grid-head { display: grid; grid-template-columns: 3.0fr 0.7fr 1.2fr 1.1fr; background-color: #1B365D; color: #FFFFFF; font-weight: 700; padding: 8px 12px; border-radius: 6px 6px 0 0; font-size: 12.5px; }",
    ".pf-grid-row { display: grid; grid-template-columns: 3.0fr 0.7fr 1.2fr 1.1fr; padding: 9px 12px; border-bottom: 1px solid #E2E8F0; align-items: center; }",
    ".pf-grid-row:nth-child(even) { background-color: #F8FAFC; }",
    ".pf-num { text-align: right; white-space: nowrap; }",
    ".pf-total-line { display: flex; justify-content: flex-end; gap: 24px; padding: 7px 12px; border-bottom: 1px solid #E2E8F0; }",
    ".pf-grand-total { display: flex; justify-content: flex-end; gap: 24px; padding: 10px 12px; background-color: #EBF8FF; color: #1B365D; font-weight: 700; font-size: 14.5px; border-radius: 0 0 6px 6px; }",
    "@media screen { .propuesta-formal { display: none !important; } }",
    "@media print {",
    "  @page { size: A4 portrait; margin: 1cm; }",
    '  html, body, #root, [data-testid="stAppViewContainer"], [data-testid="stApp"], .main, .block-container { overflow: visible !important; height: auto !important; min-height: 0 !important; position: static !important; }',
    "  body > *:not(.propuesta-print-only) { display: none !important; }",
    "  .propuesta-formal { display: block !important; position: static !important; width: 100% !important; max-width: 100% !important; margin: 0 !important; box-shadow: none !important; border: 1px solid #CBD5E0 !important; page-break-inside: avoid !important; break-inside: avoid !important; }",
    "}",
    '[data-testid="stDataFrame"] th, [data-testid="stDataFrame"] [role="columnheader"] { background-color: #CBD5E0 !important; color: #0F172A !important; font-weight: 700 !important; border-bottom: 2px solid #64748B !important; }',
    "</style>",
]
st.markdown(chr(10).join(css_lines), unsafe_allow_html=True)


def cargar_datos_excel():
    xl = _abrir_excel_file(ARCHIVO_EXCEL)
    hoja_portada = xl.sheet_names[0]
    hoja_tarifas = next((h for h in xl.sheet_names if "tarifa" in h.lower() or "admin" in h.lower()), xl.sheet_names[1])
    df_portada = _leer_hoja_excel(ARCHIVO_EXCEL, sheet_name=hoja_portada, header=None)
    df_raw = _leer_hoja_excel(ARCHIVO_EXCEL, sheet_name=hoja_tarifas, header=None)

    titulo_web = "COTIZADOR - MONITOREO ACÚSTICO (GISSAT ➔ DP WORLD)"
    subtitulo_web = "Selecciona las opciones de la izquierda para armar la arquitectura, días y presupuesto al instante."
    for r in range(min(5, len(df_portada))):
        for c in range(len(df_portada.columns)):
            val = str(df_portada.iloc[r, c]).strip() if pd.notna(df_portada.iloc[r, c]) else ""
            if "COTIZADOR" in val.upper():
                titulo_web = val
            elif "SELECCIONA" in val.upper():
                subtitulo_web = val

    tipo_cambio = 3.48
    igv_pct = 0.18
    for r in range(len(df_raw)):
        for c in range(len(df_raw.columns)):
            val = str(df_raw.iloc[r, c]).lower()
            if ("tipo de cambio" in val or val.strip() == "tc") and c + 1 < len(df_raw.columns):
                if es_numero(df_raw.iloc[r, c + 1]) and float(df_raw.iloc[r, c + 1]) > 0:
                    tipo_cambio = float(df_raw.iloc[r, c + 1])
            if "igv" in val and c + 1 < len(df_raw.columns):
                if es_numero(df_raw.iloc[r, c + 1]) and float(df_raw.iloc[r, c + 1]) > 0:
                    igv_pct = float(df_raw.iloc[r, c + 1])

    modulos = []
    for r in range(len(df_raw)):
        if len(df_raw.columns) >= 10:
            nombre = df_raw.iloc[r, 1]       # Col B
            desc = df_raw.iloc[r, 3]         # Col D
            d_tec = df_raw.iloc[r, 4]        # Col E: Días Técnicos
            d_ges = df_raw.iloc[r, 5]        # Col F: Días Gestión / UAT
            t_tec = df_raw.iloc[r, 6]        # Col G: Tarifa Técnica USD
            t_ges = df_raw.iloc[r, 7]        # Col H: Tarifa Gestión USD
            sub_usd_col = df_raw.iloc[r, 8]  # Col I: Subtotal USD
            sub_pen_col = df_raw.iloc[r, 9]  # Col J: Subtotal PEN
            riesgo = df_raw.iloc[r, 10] if len(df_raw.columns) > 10 else ""
            condicion = df_raw.iloc[r, 11] if len(df_raw.columns) > 11 else ""
            if pd.notna(nombre) and es_numero(d_tec) and es_numero(t_tec):
                dt = float(d_tec)
                dg = float(d_ges) if es_numero(d_ges) else 0.0
                tt = float(t_tec)
                tg = float(t_ges) if es_numero(t_ges) else tt
                sub_usd = float(sub_usd_col) if es_numero(sub_usd_col) else round(dt * tt + dg * tg, 2)
                sub_pen = float(sub_pen_col) if es_numero(sub_pen_col) else round(sub_usd * tipo_cambio, 2)
                modulos.append({
                    "nombre": str(nombre).strip(),
                    "dias": dt + dg,
                    "dias_tec": dt,
                    "dias_gest": dg,
                    "tarifa_usd": tt,
                    "tarifa_gest_usd": tg,
                    "tarifa_pen": round(tt * tipo_cambio, 2),
                    "tarifa_gest_pen": round(tg * tipo_cambio, 2),
                    "subtotal_usd": round(sub_usd, 2),
                    "subtotal_pen": round(sub_pen, 2),
                    "desc": str(desc).strip() if pd.notna(desc) else "",
                    "riesgo": str(riesgo).strip() if pd.notna(riesgo) else "",
                    "condicion": str(condicion).strip() if pd.notna(condicion) else "",
                })

    # 2 cores (Medallón / Data Mart), 4 extracciones, 2 visualizaciones, opcionalmente Fase 0 y Fase 4
    if len(modulos) >= 8:
        cores = modulos[0:2]
        extracciones = modulos[2:6]
        vistas = modulos[6:8]
        fases_fijas = modulos[8:10] if len(modulos) >= 10 else []
        return titulo_web, subtitulo_web, tipo_cambio, igv_pct, cores, extracciones, vistas, fases_fijas
    raise ValueError("No se pudieron leer los módulos (2 cores + 4 extracciones + 2 vistas) desde Admin_Tarifas.")


def construir_fases_con_precios(core_mod, ext_mod, vis_mod, es_usd_flag, fases_fijas=None):
    """Devuelve la lista unificada de fases (0, 1, 2, 3, 4) con cálculo por perfil (Técnico + Gestión/UAT)."""
    def _sub(m):
        return m["subtotal_usd"] if es_usd_flag else m["subtotal_pen"]

    def _tar_label(m):
        tt = m["tarifa_usd"] if es_usd_flag else m["tarifa_pen"]
        tg = m.get("tarifa_gest_usd", m["tarifa_usd"]) if es_usd_flag else m.get("tarifa_gest_pen", m["tarifa_pen"])
        if m.get("dias_gest", 0) > 0 and m.get("dias_tec", 0) > 0:
            return f"Téc: {tt:,.0f} / Gest: {tg:,.0f}"
        if m.get("dias_gest", 0) > 0 and m.get("dias_tec", 0) == 0:
            return f"Gest: {tg:,.2f}"
        return f"{tt:,.2f}"

    if fases_fijas and len(fases_fijas) >= 2:
        f0, f4 = fases_fijas[0], fases_fijas[1]
        f0_dias, f0_sub, f0_tar = f0["dias"], _sub(f0), _tar_label(f0)
        f4_dias, f4_sub, f4_tar = f4["dias"], _sub(f4), _tar_label(f4)
        f0_tec, f0_gest = f0["dias_tec"], f0["dias_gest"]
        f4_tec, f4_gest = f4["dias_tec"], f4["dias_gest"]
    else:
        tar_ref = core_mod["tarifa_usd"] if es_usd_flag else core_mod["tarifa_pen"]
        f0_dias, f0_sub, f0_tar = DIAS_FASE_0, DIAS_FASE_0 * tar_ref, f"{tar_ref:,.2f}"
        f4_dias, f4_sub, f4_tar = DIAS_FASE_4, DIAS_FASE_4 * tar_ref, f"{tar_ref:,.2f}"
        f0_tec, f0_gest = f0_dias, 0.0
        f4_tec, f4_gest = f4_dias, 0.0

    fases_raw = [
        ("Fase 0", "Kick-off, plantillas/reglas Leq y accesos (SQL / GISSAT)", f0_dias, f0_tar, f0_sub, "Control inicial"),
        ("Fase 1", f"Extracción GISSAT: {ext_mod['nombre']}", ext_mod["dias"], _tar_label(ext_mod), _sub(ext_mod), "Extracción"),
        ("Fase 2", f"Core Base: {core_mod['nombre']}", core_mod["dias"], _tar_label(core_mod), _sub(core_mod), "Core"),
        ("Fase 3", f"Visualización: {vis_mod['nombre']}", vis_mod["dias"], _tar_label(vis_mod), _sub(vis_mod), "Visualización"),
        ("Fase 4", "Automatización en servidor, pruebas UAT y entrega documental", f4_dias, f4_tar, f4_sub, "Cierre / UAT"),
    ]
    fases = [
        {
            "codigo": cod,
            "actividad": act,
            "dias": d,
            "tarifa_txt": tt,
            "subtotal": round(s, 2),
            "nota": n,
        }
        for cod, act, d, tt, s, n in fases_raw
    ]
    dias_tecnicos = f0_tec + ext_mod["dias_tec"] + core_mod["dias_tec"] + vis_mod["dias_tec"] + f4_tec
    dias_gestion_uat = f0_gest + ext_mod["dias_gest"] + core_mod["dias_gest"] + vis_mod["dias_gest"] + f4_gest
    dias_totales_est = dias_tecnicos + dias_gestion_uat
    return fases, dias_tecnicos, dias_gestion_uat, dias_totales_est


titulo_web, subtitulo_web, tc, igv_pct, cores, extracciones, vistas, fases_fijas = cargar_datos_excel()
DIAS_FASE_0, DIAS_FASE_4, DIAS_GESTION_EXTRA = cargar_dias_fases_cronograma()

if "core_idx" not in st.session_state:
    st.session_state.core_idx = 0
if "ext_idx" not in st.session_state:
    st.session_state.ext_idx = 2
if "vis_idx" not in st.session_state:
    st.session_state.vis_idx = 1

st.title(f"🚢 {titulo_web}")
st.caption(f"**Código:** P0004 - v1.2  |  {subtitulo_web}")
st.divider()

if "modo_comparar" not in st.session_state:
    st.session_state.modo_comparar = False
if "slot_activo" not in st.session_state:
    st.session_state.slot_activo = "A"
if "prop_a" not in st.session_state:
    st.session_state.prop_a = {
        "core_idx": st.session_state.core_idx,
        "ext_idx": st.session_state.ext_idx,
        "vis_idx": st.session_state.vis_idx,
    }
if "prop_b" not in st.session_state:
    st.session_state.prop_b = {"core_idx": 1 if len(cores) > 1 else 0, "ext_idx": 0, "vis_idx": 0}


def calcular_propuesta(core_mod, ext_mod, vis_mod, es_usd_flag, incluir_igv_str, tc_val, igv_val):
    fases_p, dias_tec, dias_gest, dias_crono = construir_fases_con_precios(core_mod, ext_mod, vis_mod, es_usd_flag, fases_fijas)
    sub_tot = sum(f["subtotal"] for f in fases_p)
    igv_tot = round(sub_tot * igv_val, 2) if "Más IGV" in incluir_igv_str else 0.0
    final_tot = round(sub_tot + igv_tot, 2)
    return {
        "core": core_mod,
        "ext": ext_mod,
        "vis": vis_mod,
        "fases": fases_p,
        "dias": dias_tec,
        "dias_gestion": dias_gest,
        "dias_cronograma": dias_crono,
        "subtotal": round(sub_tot, 2),
        "igv": igv_tot,
        "total": final_tot,
        "flujo": f"{ext_mod['nombre']} ➔ {core_mod['nombre']} ➔ {vis_mod['nombre']}",
    }


def sync_comp_to_widgets():
    st.session_state["sb_ca"] = st.session_state.prop_a["core_idx"]
    st.session_state["sb_ea"] = st.session_state.prop_a["ext_idx"]
    st.session_state["sb_va"] = st.session_state.prop_a["vis_idx"]
    st.session_state["sb_cb"] = st.session_state.prop_b["core_idx"]
    st.session_state["sb_eb"] = st.session_state.prop_b["ext_idx"]
    st.session_state["sb_vb"] = st.session_state.prop_b["vis_idx"]


def on_change_ca():
    st.session_state.prop_a["core_idx"] = st.session_state["sb_ca"]
    if st.session_state.slot_activo == "A":
        st.session_state.core_idx = st.session_state["sb_ca"]


def on_change_ea():
    st.session_state.prop_a["ext_idx"] = st.session_state["sb_ea"]
    if st.session_state.slot_activo == "A":
        st.session_state.ext_idx = st.session_state["sb_ea"]


def on_change_va():
    st.session_state.prop_a["vis_idx"] = st.session_state["sb_va"]
    if st.session_state.slot_activo == "A":
        st.session_state.vis_idx = st.session_state["sb_va"]


def on_change_cb():
    st.session_state.prop_b["core_idx"] = st.session_state["sb_cb"]
    if st.session_state.slot_activo == "B":
        st.session_state.core_idx = st.session_state["sb_cb"]


def on_change_eb():
    st.session_state.prop_b["ext_idx"] = st.session_state["sb_eb"]
    if st.session_state.slot_activo == "B":
        st.session_state.ext_idx = st.session_state["sb_eb"]


def on_change_vb():
    st.session_state.prop_b["vis_idx"] = st.session_state["sb_vb"]
    if st.session_state.slot_activo == "B":
        st.session_state.vis_idx = st.session_state["sb_vb"]


col_izq, col_der = st.columns([1.15, 1.35], gap="large")

with col_izq:
    c_mon, c_igv = st.columns([1.0, 1.0], vertical_alignment="bottom")
    with c_mon:
        moneda = st.radio("💱 Moneda de Cotización:", ["USD ($)", "PEN (S/)"], horizontal=True)
    with c_igv:
        incluir_igv = st.radio("🧾 Impuestos:", [f"Más IGV ({igv_pct*100:.0f}%)", "Sin IGV (Subtotal)"], horizontal=True)

    c_comp_btn, c_comp_slot = st.columns([1.15, 1.15], vertical_alignment="center")
    with c_comp_btn:
        lbl_comp = "📊 Cerrar Comparador" if st.session_state.modo_comparar else "📊 Comparar 2 Propuestas"
        if st.button(lbl_comp, key="btn_toggle_comp"):
            st.session_state.modo_comparar = not st.session_state.modo_comparar
            if st.session_state.modo_comparar:
                st.session_state.prop_a = {
                    "core_idx": st.session_state.core_idx,
                    "ext_idx": st.session_state.ext_idx,
                    "vis_idx": st.session_state.vis_idx,
                }
                sync_comp_to_widgets()
            st.rerun()
    with c_comp_slot:
        if st.session_state.modo_comparar:
            idx_slot = 0 if st.session_state.slot_activo == "A" else 1
            sel_slot = st.radio("Editar al clicar módulos:", ["A", "B"], index=idx_slot, horizontal=True, key="slot_radio")
            st.session_state.slot_activo = sel_slot

    es_usd = "USD" in moneda
    simbolo = "$" if es_usd else "S/"

    st.markdown('<div class="sec-2">I. VÍA DE EXTRACCIÓN DESDE GISSAT</div>', unsafe_allow_html=True)
    ext_mark = (
        (st.session_state.prop_a["ext_idx"] if st.session_state.slot_activo == "A" else st.session_state.prop_b["ext_idx"])
        if st.session_state.modo_comparar
        else st.session_state.ext_idx
    )
    for idx, item in enumerate(extracciones):
        sub_item = item["subtotal_usd"] if es_usd else item["subtotal_pen"]
        seleccionado = idx == ext_mark
        icono = "✅" if seleccionado else "⚪"
        tag = ""
        if st.session_state.modo_comparar:
            tags = []
            if st.session_state.prop_a["ext_idx"] == idx:
                tags.append("A")
            if st.session_state.prop_b["ext_idx"] == idx:
                tags.append("B")
            if tags:
                tag = " [" + "/".join(tags) + "]"
        etiqueta = f"{icono} {item['nombre']}{tag}  —  (+{item['dias']:g}d | {simbolo} {sub_item:,.2f})"
        if st.button(etiqueta, key=f"ext_{idx}", type="primary" if seleccionado else "secondary"):
            st.session_state.ext_idx = idx
            if st.session_state.modo_comparar:
                if st.session_state.slot_activo == "A":
                    st.session_state.prop_a["ext_idx"] = idx
                else:
                    st.session_state.prop_b["ext_idx"] = idx
                sync_comp_to_widgets()
            st.rerun()

    st.markdown('<div class="sec-1">II. NÚCLEO / CORE BASE (SELECCIONABLE)</div>', unsafe_allow_html=True)
    core_mark = (
        (st.session_state.prop_a["core_idx"] if st.session_state.slot_activo == "A" else st.session_state.prop_b["core_idx"])
        if st.session_state.modo_comparar
        else st.session_state.core_idx
    )
    for idx, item in enumerate(cores):
        sub_item = item["subtotal_usd"] if es_usd else item["subtotal_pen"]
        seleccionado = idx == core_mark
        icono = "✅" if seleccionado else "⚪"
        tag = ""
        if st.session_state.modo_comparar:
            tags = []
            if st.session_state.prop_a["core_idx"] == idx:
                tags.append("A")
            if st.session_state.prop_b["core_idx"] == idx:
                tags.append("B")
            if tags:
                tag = " [" + "/".join(tags) + "]"
        etiqueta = f"{icono} {item['nombre']}{tag}  —  (+{item['dias']:g}d | {simbolo} {sub_item:,.2f})"
        if st.button(etiqueta, key=f"core_{idx}", type="primary" if seleccionado else "secondary"):
            st.session_state.core_idx = idx
            if st.session_state.modo_comparar:
                if st.session_state.slot_activo == "A":
                    st.session_state.prop_a["core_idx"] = idx
                else:
                    st.session_state.prop_b["core_idx"] = idx
                sync_comp_to_widgets()
            st.rerun()

    st.markdown('<div class="sec-3">III. CAPA DE VISUALIZACIÓN (MAPA DE CALOR)</div>', unsafe_allow_html=True)
    vis_mark = (
        (st.session_state.prop_a["vis_idx"] if st.session_state.slot_activo == "A" else st.session_state.prop_b["vis_idx"])
        if st.session_state.modo_comparar
        else st.session_state.vis_idx
    )
    for idx, item in enumerate(vistas):
        sub_item = item["subtotal_usd"] if es_usd else item["subtotal_pen"]
        seleccionado = idx == vis_mark
        icono = "✅" if seleccionado else "⚪"
        tag = ""
        if st.session_state.modo_comparar:
            tags = []
            if st.session_state.prop_a["vis_idx"] == idx:
                tags.append("A")
            if st.session_state.prop_b["vis_idx"] == idx:
                tags.append("B")
            if tags:
                tag = " [" + "/".join(tags) + "]"
        etiqueta = f"{icono} {item['nombre']}{tag}  —  (+{item['dias']:g}d | {simbolo} {sub_item:,.2f})"
        if st.button(etiqueta, key=f"vis_{idx}", type="primary" if seleccionado else "secondary"):
            st.session_state.vis_idx = idx
            if st.session_state.modo_comparar:
                if st.session_state.slot_activo == "A":
                    st.session_state.prop_a["vis_idx"] = idx
                else:
                    st.session_state.prop_b["vis_idx"] = idx
                sync_comp_to_widgets()
            st.rerun()

base = cores[st.session_state.core_idx]
ext_sel = extracciones[st.session_state.ext_idx]
vis_sel = vistas[st.session_state.vis_idx]
fases_sel, total_dias, dias_gestion_sel, dias_cronograma_sel = construir_fases_con_precios(base, ext_sel, vis_sel, es_usd, fases_fijas)
subtotal = sum(f["subtotal"] for f in fases_sel)
igv = subtotal * igv_pct if "Más IGV" in incluir_igv else 0.0
total_final = subtotal + igv
fecha_hoy = datetime.now().strftime("%d/%m/%Y")

core_print = base
ext_print = ext_sel
vis_print = vis_sel
dias_print = total_dias
dias_gest_print = dias_gestion_sel
dias_crono_print = dias_cronograma_sel
fases_print = fases_sel
sub_print = subtotal
igv_print = igv
final_print = total_final
btn_imprimir = False

with col_der:
    if not st.session_state.modo_comparar:
        _pad_l, _pad_r = st.columns([3.4, 1.0], vertical_alignment="center")
        with _pad_r:
            btn_imprimir = st.button("🖨️ Imprimir / PDF", key="btn_imprimir_propuesta", type="primary")
        with st.container(border=True):
            st.markdown('<div class="resumen-header">📋 Resumen Ejecutivo de Propuesta (P0004)</div>', unsafe_allow_html=True)
            st.markdown(
                f'<div class="flujo-box">{ext_sel["nombre"]} ➔ {base["nombre"]} ➔ {vis_sel["nombre"]}</div>',
                unsafe_allow_html=True,
            )
            m1, m2, m3 = st.columns(3)
            m1.metric("🛠️ Días Técnicos", f"{total_dias:g} días")
            m2.metric("📅 Plazo Total Est.", f"{dias_cronograma_sel:g} días hábiles", delta=f"+{dias_gestion_sel:g}d gestión/UAT")
            m3.metric(
                "💰 Inversión Total",
                f"{simbolo} {total_final:,.2f}",
                delta=f"T.C. Ref: {tc:.2f}" if not es_usd else "Moneda Base USD",
            )
            st.divider()
            st.markdown("**Cronograma y Presupuesto por Fases (Incluye Fase 0, Core, Extracción, Visualización y Fase 4):**")
            tabla_fases = pd.DataFrame([
                {
                    "Fase": f"{f['codigo']} — {f['actividad']}",
                    "Días": f"{f['dias']:g}",
                    "Tarifa/Día": f"{simbolo} {f['tarifa_txt']}" if f["tarifa_txt"] else "—",
                    "Subtotal": f"{simbolo} {f['subtotal']:,.2f}" if f["subtotal"] > 0 else f["nota"],
                }
                for f in fases_sel
            ])
            st.dataframe(tabla_fases, use_container_width=True, hide_index=True)

            st.write(f"**Subtotal Proyecto:** {simbolo} {subtotal:,.2f}")
            if igv > 0:
                st.write(f"**IGV ({igv_pct*100:.0f}%):** {simbolo} {igv:,.2f}")
            st.markdown(f"### Total Proyecto: {simbolo} {total_final:,.2f}")
            st.info("📌 **Detalle Técnico / Entregables:**")
            st.markdown(f"- **Core Base:** {base['desc']}")
            st.markdown(f"- **Extracción:** {ext_sel['desc']}")
            st.markdown(f"- **Visualización:** {vis_sel['desc']}")
    else:
        pa_init = calcular_propuesta(
            cores[st.session_state.prop_a["core_idx"]],
            extracciones[st.session_state.prop_a["ext_idx"]],
            vistas[st.session_state.prop_a["vis_idx"]],
            es_usd, incluir_igv, tc, igv_pct
        )
        pb_init = calcular_propuesta(
            cores[st.session_state.prop_b["core_idx"]],
            extracciones[st.session_state.prop_b["ext_idx"]],
            vistas[st.session_state.prop_b["vis_idx"]],
            es_usd, incluir_igv, tc, igv_pct
        )
        dm_init = round(pb_init["total"] - pa_init["total"], 2)
        dd_init = pb_init["dias_cronograma"] - pa_init["dias_cronograma"]
        sm_init = "+" if dm_init > 0 else ""
        sd_init = "+" if dd_init > 0 else ""
        st.markdown(
            f'<div class="comp-banner"><b>⚖️ Comparativa Lado a Lado: Propuesta A vs. Propuesta B</b><br>'
            f"Diferencia B frente a A: <b>{sm_init}{simbolo} {dm_init:,.2f}</b> · "
            f"Plazo Total (c/UAT): <b>{sd_init}{dd_init:g} días hábiles</b> · "
            f"Selección activa en panel izquierdo: <b>Propuesta {st.session_state.slot_activo}</b></div>",
            unsafe_allow_html=True,
        )
        c_a, c_b = st.columns(2, gap="medium")
        with c_a:
            with st.container(border=True):
                st.markdown('<div class="resumen-header" style="font-size:16px;padding:10px 14px;">🅰️ Propuesta A</div>', unsafe_allow_html=True)
                ca = st.selectbox("Core Base A:", options=list(range(len(cores))), index=st.session_state.prop_a["core_idx"], format_func=lambda i: cores[i]["nombre"], key="sb_ca", on_change=on_change_ca)
                ea = st.selectbox("Extracción A:", options=list(range(len(extracciones))), index=st.session_state.prop_a["ext_idx"], format_func=lambda i: extracciones[i]["nombre"], key="sb_ea", on_change=on_change_ea)
                va = st.selectbox("Visualización A:", options=list(range(len(vistas))), index=st.session_state.prop_a["vis_idx"], format_func=lambda i: vistas[i]["nombre"], key="sb_va", on_change=on_change_va)
                st.session_state.prop_a = {"core_idx": ca, "ext_idx": ea, "vis_idx": va}
                pa = calcular_propuesta(cores[ca], extracciones[ea], vistas[va], es_usd, incluir_igv, tc, igv_pct)
                st.markdown(f'<div class="flujo-box" style="font-size:11.5px;padding:8px;">{pa["flujo"]}</div>', unsafe_allow_html=True)
                st.metric("📅 Plazo Total Est.", f"{pa['dias_cronograma']:g} días hábiles", delta=f"{pa['dias']:g}d técnicos + {pa['dias_gestion']:g}d UAT/gestión")
                st.metric("💰 Total Propuesta A", f"{simbolo} {pa['total']:,.2f}", delta=f"Subt: {simbolo} {pa['subtotal']:,.2f}")
                st.caption(f"Core: {pa['core']['desc']}")
                st.caption(f"Extracción: {pa['ext']['desc']}")
                st.caption(f"Visualización: {pa['vis']['desc']}")
        with c_b:
            with st.container(border=True):
                st.markdown('<div class="resumen-header" style="font-size:16px;padding:10px 14px;">🅱️ Propuesta B</div>', unsafe_allow_html=True)
                cb = st.selectbox("Core Base B:", options=list(range(len(cores))), index=st.session_state.prop_b["core_idx"], format_func=lambda i: cores[i]["nombre"], key="sb_cb", on_change=on_change_cb)
                eb = st.selectbox("Extracción B:", options=list(range(len(extracciones))), index=st.session_state.prop_b["ext_idx"], format_func=lambda i: extracciones[i]["nombre"], key="sb_eb", on_change=on_change_eb)
                vb = st.selectbox("Visualización B:", options=list(range(len(vistas))), index=st.session_state.prop_b["vis_idx"], format_func=lambda i: vistas[i]["nombre"], key="sb_vb", on_change=on_change_vb)
                st.session_state.prop_b = {"core_idx": cb, "ext_idx": eb, "vis_idx": vb}
                pb = calcular_propuesta(cores[cb], extracciones[eb], vistas[vb], es_usd, incluir_igv, tc, igv_pct)
                st.markdown(f'<div class="flujo-box" style="font-size:11.5px;padding:8px;">{pb["flujo"]}</div>', unsafe_allow_html=True)
                d_dias_b = pb["dias_cronograma"] - pa["dias_cronograma"]
                d_tot_b = round(pb["total"] - pa["total"], 2)
                s_db = "+" if d_dias_b > 0 else ""
                s_tb = "+" if d_tot_b > 0 else ""
                st.metric("📅 Plazo Total Est.", f"{pb['dias_cronograma']:g} días hábiles", delta=f"{s_db}{d_dias_b:g} días vs A ({pb['dias']:g}d téc.)")
                st.metric("💰 Total Propuesta B", f"{simbolo} {pb['total']:,.2f}", delta=f"{s_tb}{simbolo} {d_tot_b:,.2f} vs A")
                st.caption(f"Core: {pb['core']['desc']}")
                st.caption(f"Extracción: {pb['ext']['desc']}")
                st.caption(f"Visualización: {pb['vis']['desc']}")

        st.divider()
        st.markdown("**Tabla Comparativa Directa:**")
        sub_core_a = pa["fases"][2]["subtotal"]
        sub_core_b = pb["fases"][2]["subtotal"]
        sub_ext_a = pa["fases"][1]["subtotal"]
        sub_ext_b = pb["fases"][1]["subtotal"]
        sub_vis_a = pa["fases"][3]["subtotal"]
        sub_vis_b = pb["fases"][3]["subtotal"]
        f0_a, f0_b = pa["fases"][0], pb["fases"][0]
        f4_a, f4_b = pa["fases"][4], pb["fases"][4]

        tabla_comp_html = f"""
        <div style="overflow-x:auto; border-radius:8px; box-shadow:{s_tc}; border:1px solid #CBD5E0; margin-top:6px;">
          <table style="width:100%; border-collapse:collapse; font-size:13px; background-color:#FFFFFF;">
            <thead>
              <tr style="background-color:{c_tc_bg}; color:{c_tc_fg}; text-align:left;">
                <th style="padding:10px 12px; border-bottom:2px solid #94A3B8;">Concepto</th>
                <th style="padding:10px 12px; border-bottom:2px solid #94A3B8;">Propuesta A</th>
                <th style="padding:10px 12px; border-bottom:2px solid #94A3B8; text-align:right;">Monto A</th>
                <th style="padding:10px 12px; border-bottom:2px solid #94A3B8;">Propuesta B</th>
                <th style="padding:10px 12px; border-bottom:2px solid #94A3B8; text-align:right;">Monto B</th>
              </tr>
            </thead>
            <tbody>
              <tr style="border-bottom:1px solid #E2E8F0;">
                <td style="padding:9px 12px; font-weight:600;">Fase 0 · Kick-off</td>
                <td style="padding:9px 12px;">Kick-off, plantillas/reglas Leq y accesos ({f0_a['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {f0_a['subtotal']:,.2f}</td>
                <td style="padding:9px 12px;">Kick-off, plantillas/reglas Leq y accesos ({f0_b['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {f0_b['subtotal']:,.2f}</td>
              </tr>
              <tr style="border-bottom:1px solid #E2E8F0; background-color:#F8FAFC;">
                <td style="padding:9px 12px; font-weight:600;">Fase 1 · Extracción</td>
                <td style="padding:9px 12px;">{pa['ext']['nombre']} ({pa['ext']['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {sub_ext_a:,.2f}</td>
                <td style="padding:9px 12px;">{pb['ext']['nombre']} ({pb['ext']['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {sub_ext_b:,.2f}</td>
              </tr>
              <tr style="border-bottom:1px solid #E2E8F0;">
                <td style="padding:9px 12px; font-weight:600;">Fase 2 · Core Base</td>
                <td style="padding:9px 12px;">{pa['core']['nombre']} ({pa['core']['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {sub_core_a:,.2f}</td>
                <td style="padding:9px 12px;">{pb['core']['nombre']} ({pb['core']['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {sub_core_b:,.2f}</td>
              </tr>
              <tr style="border-bottom:1px solid #E2E8F0; background-color:#F8FAFC;">
                <td style="padding:9px 12px; font-weight:600;">Fase 3 · Visualización</td>
                <td style="padding:9px 12px;">{pa['vis']['nombre']} ({pa['vis']['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {sub_vis_a:,.2f}</td>
                <td style="padding:9px 12px;">{pb['vis']['nombre']} ({pb['vis']['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {sub_vis_b:,.2f}</td>
              </tr>
              <tr style="border-bottom:1px solid #E2E8F0;">
                <td style="padding:9px 12px; font-weight:600;">Fase 4 · Auto / UAT / Cierre</td>
                <td style="padding:9px 12px;">Automatización en servidor, pruebas UAT y entrega ({f4_a['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {f4_a['subtotal']:,.2f}</td>
                <td style="padding:9px 12px;">Automatización en servidor, pruebas UAT y entrega ({f4_b['dias']:g}d)</td>
                <td style="padding:9px 12px; text-align:right; white-space:nowrap;">{simbolo} {f4_b['subtotal']:,.2f}</td>
              </tr>
              <tr style="border-bottom:1px solid #E2E8F0;">
                <td style="padding:9px 12px; font-weight:600;">Plazo Total Estimado</td>
                <td style="padding:9px 12px;"><b>{pa['dias_cronograma']:g} días</b> ({pa['dias']:g}d téc. + {pa['dias_gestion']:g}d gest.)</td>
                <td style="padding:9px 12px; text-align:right;">—</td>
                <td style="padding:9px 12px;"><b>{pb['dias_cronograma']:g} días</b> ({pb['dias']:g}d téc. + {pb['dias_gestion']:g}d gest.)</td>
                <td style="padding:9px 12px; text-align:right;">—</td>
              </tr>
              <tr style="border-bottom:1px solid #E2E8F0; background-color:#F8FAFC;">
                <td style="padding:9px 12px; font-weight:600;">Subtotal</td>
                <td style="padding:9px 12px;">Subtotal A</td>
                <td style="padding:9px 12px; text-align:right; font-weight:600; white-space:nowrap;">{simbolo} {pa['subtotal']:,.2f}</td>
                <td style="padding:9px 12px;">Subtotal B</td>
                <td style="padding:9px 12px; text-align:right; font-weight:600; white-space:nowrap;">{simbolo} {pb['subtotal']:,.2f}</td>
              </tr>
              <tr style="background-color:#EBF8FF; font-weight:700;">
                <td style="padding:10px 12px;">Total Final</td>
                <td style="padding:10px 12px;">Total Final A</td>
                <td style="padding:10px 12px; text-align:right; white-space:nowrap;">{simbolo} {pa['total']:,.2f}</td>
                <td style="padding:10px 12px;">Total Final B</td>
                <td style="padding:10px 12px; text-align:right; white-space:nowrap;">{simbolo} {pb['total']:,.2f}</td>
              </tr>
            </tbody>
          </table>
        </div>
        """
        st.markdown(tabla_comp_html, unsafe_allow_html=True)
        if st.session_state.slot_activo == "A":
            core_print, ext_print, vis_print = pa["core"], pa["ext"], pa["vis"]
            dias_print, dias_gest_print, dias_crono_print = pa["dias"], pa["dias_gestion"], pa["dias_cronograma"]
            fases_print, sub_print, igv_print, final_print = pa["fases"], pa["subtotal"], pa["igv"], pa["total"]
        else:
            core_print, ext_print, vis_print = pb["core"], pb["ext"], pb["vis"]
            dias_print, dias_gest_print, dias_crono_print = pb["dias"], pb["dias_gestion"], pb["dias_cronograma"]
            fases_print, sub_print, igv_print, final_print = pb["fases"], pb["subtotal"], pb["igv"], pb["total"]

filas_items = []
for f in fases_print:
    tar_txt = f"{simbolo} {f['tarifa_txt']}" if f["tarifa_txt"] else "—"
    sub_txt = f"{simbolo} {f['subtotal']:,.2f}" if f["subtotal"] > 0 else f["nota"]
    filas_items.append(
        f'<div class="pf-grid-row">'
        f'<div><b>{f["codigo"]} · {f["actividad"]}</b></div>'
        f'<div class="pf-num">{f["dias"]:g}</div>'
        f'<div class="pf-num">{tar_txt}</div>'
        f'<div class="pf-num"><b>{sub_txt}</b></div>'
        f"</div>"
    )
filas_html = "".join(filas_items)

fila_igv_html = (
    f'<div class="pf-total-line"><div><b>IGV ({igv_pct*100:.0f}%):</b></div>'
    f'<div class="pf-num">{simbolo} {igv_print:,.2f}</div></div>'
    if igv_print > 0
    else ""
)

condiciones_items = [
    f"<li>{c}</li>"
    for c in [core_print["condicion"], ext_print["condicion"], vis_print["condicion"]]
    if c
]
condiciones_items.append(
    f"<li>Plazo estimado: {dias_print:g} días técnicos más {dias_gest_print:g} días de gestión/UAT/cierre ({dias_crono_print:g} días hábiles totales).</li>"
)
condiciones_items.append(
    f"<li>Tipo de cambio referencial: S/ {tc:.2f} por USD. IGV aplicable: {igv_pct*100:.0f}%.</li>"
)
condiciones_html = "".join(condiciones_items)

riesgo_txt = f' · <b>Nivel de Riesgo (Extracción):</b> {ext_print["riesgo"]}' if ext_print["riesgo"] else ""
moneda_txt = "USD ($)" if es_usd else f"PEN (S/) · TC {tc:.2f}"

propuesta_html = (
    '<div class="propuesta-formal">'
    '<div class="pf-head">'
    "<div>"
    '<div style="font-size:11px;font-weight:700;color:#2C5282;letter-spacing:0.5px;">PROPUESTA TÉCNICA Y ECONÓMICA · CÓDIGO P0004 (v1.2)</div>'
    f'<div style="font-size:16.5px;font-weight:700;color:#1B365D;margin-top:2px;">{titulo_web}</div>'
    f'<div style="font-size:12px;color:#4A5568;margin-top:2px;">Cliente: <b>DP World</b> · Arquitectura: <b>{core_print["nombre"]}</b></div>'
    "</div>"
    '<div style="text-align:right;font-size:12px;color:#4A5568;">'
    f"<div><b>Fecha:</b> {fecha_hoy}</div>"
    f"<div><b>Moneda:</b> {moneda_txt}</div>"
    f"<div><b>Plazo Total Est.:</b> {dias_crono_print:g} días hábiles ({dias_print:g}d téc.)</div>"
    "</div>"
    "</div>"
    f'<div style="font-size:12px;margin-bottom:10px;"><b>Arquitectura / Flujo Resultante:</b> {ext_print["nombre"]} ➔ {core_print["nombre"]} ➔ {vis_print["nombre"]}{riesgo_txt}</div>'
    '<div class="pf-grid-head">'
    "<div>Cronograma y Alcance por Fases</div>"
    '<div class="pf-num">Días</div>'
    '<div class="pf-num">Tarifa/Día</div>'
    '<div class="pf-num">Subtotal</div>'
    "</div>"
    f"{filas_html}"
    '<div class="pf-total-line">'
    f"<div><b>Plazo Total: {dias_crono_print:g} días hábiles · Subtotal Proyecto:</b></div>"
    f'<div class="pf-num"><b>{simbolo} {sub_print:,.2f}</b></div>'
    "</div>"
    f"{fila_igv_html}"
    '<div class="pf-grand-total">'
    "<div>INVERSIÓN TOTAL:</div>"
    f'<div class="pf-num">{simbolo} {final_print:,.2f}</div>'
    "</div>"
    '<div style="font-size:11.5px;color:#2D3748;margin-top:10px;">'
    "<b>Condiciones y Supuestos Clave:</b>"
    f'<ul style="margin:5px 0 0 18px;padding:0;">{condiciones_html}</ul>'
    "</div>"
    "</div>"
)

st.markdown(propuesta_html, unsafe_allow_html=True)

if btn_imprimir:
    js_print = (
        "<script>"
        "setTimeout(function() {"
        "  try {"
        "    var doc = window.parent.document;"
        "    var src = doc.querySelector('.propuesta-formal');"
        "    if (src) {"
        "      var old = doc.getElementById('pf-print-root');"
        "      if (old) old.remove();"
        "      var holder = doc.createElement('div');"
        "      holder.id = 'pf-print-root';"
        "      holder.className = 'propuesta-print-only';"
        "      holder.innerHTML = src.outerHTML;"
        "      var inner = holder.querySelector('.propuesta-formal');"
        "      if (inner) { inner.style.display = 'block'; }"
        "      doc.body.appendChild(holder);"
        "      window.parent.print();"
        "      setTimeout(function() { var h = doc.getElementById('pf-print-root'); if (h) h.remove(); }, 800);"
        "    } else { window.parent.print(); }"
        "  } catch (e) { window.parent.print(); }"
        "}, 150);"
        "</script>"
    )
    components.html(js_print, height=0)
