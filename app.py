"""
Control de Combustible — H. Ayuntamiento de Campeche
Refactor: seguridad, persistencia robusta, cache por fecha, confirmaciones,
validación de importe, shared render lunes/jueves, UI Premium (Azul Pavo).
Tiempo Real: Sincronización de widgets con el Dashboard.
"""
import streamlit as st
import pandas as pd
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo
import requests
import json
import io
import os
import hashlib
import logging
from logging.handlers import RotatingFileHandler
import time as time_module
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from fpdf import FPDF

# ==========================================================
# LOGGING
# ==========================================================
def _setup_logger():
    logger = logging.getLogger("combustible")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    try:
        os.makedirs("logs", exist_ok=True)
        fh = RotatingFileHandler("logs/app.log", maxBytes=1_000_000, backupCount=3)
        fh.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
        logger.addHandler(fh)
    except Exception:
        pass
    logger.addHandler(logging.StreamHandler())
    return logger

log = _setup_logger()

st.set_page_config(page_title="Control de Combustible", layout="wide", page_icon="⛽")

# ==========================================================
# ESTILO PREMIUM (SOFT UI - TEMA AZUL PAVO)
# ==========================================================
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        background-color: #F8FAFC !important;
        color: #1E293B !important;
    }

    h1, h2, h3, h4, h5, h6 {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        font-weight: 800 !important;
        color: #0F172A !important;
        letter-spacing: -0.5px !important;
    }
    
    p, span, label, .stMarkdown {
        font-weight: 500 !important;
        color: #475569 !important;
    }

    div[data-testid="stVerticalBlock"] > div[style*="border: 1px solid"] {
        background: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 20px !important;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05), 0 2px 4px -2px rgba(0, 0, 0, 0.025) !important;
        padding: 24px !important;
        margin-bottom: 20px !important;
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }
    
    div[data-testid="stVerticalBlock"] > div[style*="border: 1px solid"]:hover {
        box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.05), 0 4px 6px -4px rgba(0, 0, 0, 0.025) !important;
    }

    .stButton > button, div.stFormSubmitButton > button {
        background: linear-gradient(135deg, #06B6D4 0%, #0891B2 100%) !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 12px !important;
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        font-weight: 700 !important;
        padding: 0.6rem 1.5rem !important;
        box-shadow: 0 4px 12px rgba(6, 182, 212, 0.25) !important;
        transition: all 0.3s ease !important;
        width: 100%;
    }
    
    .stButton > button:hover, div.stFormSubmitButton > button:hover {
        background: linear-gradient(135deg, #0891B2 0%, #0E7490 100%) !important;
        box-shadow: 0 6px 16px rgba(6, 182, 212, 0.4) !important;
        transform: translateY(-2px) !important;
    }

    input, select, div[data-baseweb="select"] > div {
        background-color: #F8FAFC !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 10px !important;
        color: #1E293B !important;
        font-weight: 600 !important;
        transition: border-color 0.2s ease;
    }
    
    input:focus, div[data-baseweb="select"] > div:focus-within {
        border-color: #06B6D4 !important;
        box-shadow: 0 0 0 2px rgba(6, 182, 212, 0.2) !important;
    }

    div[data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 16px;
        padding: 16px 20px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.02);
        position: relative;
        overflow: hidden;
    }
    
    div[data-testid="stMetric"]::before {
        content: "";
        position: absolute;
        top: 0;
        left: 0;
        width: 100%;
        height: 4px;
        background: linear-gradient(90deg, #06B6D4, #22D3EE);
    }

    div[data-testid="stMetricValue"] {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        font-weight: 800 !important;
        font-size: 2rem !important;
        color: #0F172A !important;
    }
    
    div[data-testid="stMetricLabel"] {
        font-weight: 600 !important;
        color: #64748B !important;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        font-size: 0.85rem !important;
    }

    button[data-baseweb="tab"] {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        font-weight: 700 !important;
        color: #64748B !important;
        border-radius: 12px 12px 0 0 !important;
        padding: 10px 20px !important;
        transition: all 0.2s ease;
    }
    
    button[data-baseweb="tab"][aria-selected="true"] {
        color: #0891B2 !important;
        background-color: transparent !important;
        border-bottom: 3px solid #06B6D4 !important;
    }

    div[data-testid="stDataFrame"] {
        border-radius: 12px;
        border: 1px solid #E2E8F0;
        overflow: hidden;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================================
# CONFIG
# ==========================================================
PRESUPUESTO_GLOBAL = 4300.00
BOLSA_COMODIN_TOTAL = 350.00
ZONA = ZoneInfo("America/Merida")
CONFIG_FILE = "config_sistema.json"

def _webhook_url() -> str:
    try:
        return st.secrets["WEBHOOK_URL"]
    except (KeyError, FileNotFoundError):
        return os.environ.get(
            "WEBHOOK_URL",
            "https://script.google.com/macros/s/AKfycbzOjgha2Zjyog01t6LmA_R--EB4Ecqv2ifO_i2YJbLRLbXGShbu5uzFVi85FUTGplM8/exec"
        )

PRESUPUESTO_BASE_POR_SOLICITANTE = {
    "COB CHAVEZ NARCISO DEL JESUS": 200.00,
    "PEREZ MAZIN CARLOS EDUARDO": 200.00,
    "DE LA CRUZ PEREZ WILLIAN ARLEY": 200.00,
    "NOEL CHAN": 850.00,
    "QUEVEDO": 1500.00,
    "RENAN/HELDER": 1000.00,
}
assert abs(sum(PRESUPUESTO_BASE_POR_SOLICITANTE.values()) + BOLSA_COMODIN_TOTAL - PRESUPUESTO_GLOBAL) < 0.01, \
    "Inconsistencia: bases + comodín != presupuesto global"

OPERADORES_POR_SOLICITANTE = {
    "COB CHAVEZ NARCISO DEL JESUS": ["JESUS COB"],
    "PEREZ MAZIN CARLOS EDUARDO": ["EDUARDO PEREZ"],
    "DE LA CRUZ PEREZ WILLIAN ARLEY": ["WILLIAN PEREZ", "FRANCISCO ALONZO"],
    "NOEL CHAN": ["AXEL SARAVIA", "NOEL CHAN", "ROMAN DZUL", "ROGER DUARTE", "LUIS CAHUICH", "FRANCISCO CONTRERAS"],
    "QUEVEDO": ["FARID PAVON", "WALDEMAR SAGUNDO", "JORGE MELIK", "OMAR OROPEZA"],
    "RENAN/HELDER": ["HELDER PACHECO", "RENAN CETINA", "AXEL SARAVIA", "NOEL CHAN", "ROMAN DZUL", "ROGER DUARTE", "LUIS CAHUICH", "FRANCISCO CONTRERAS"],
}

TXT_DESARROLLO_URBANO = "LLEVAR A CABO ACTIVIDADES DE INSPECCIONES, VERIFICACIONES Y SUPERVISIONES DE OBRAS Y OBSTRUCCIONES A LA VIA PÚBLICA CORRESPONDIENTES A LA SUBDIRECCION DE DESARROLLO URBANO"
TXT_MEDIO_AMBIENTE = "PARA LLEVAR A CABO INSPECCIONES A CARGO DE LA SUBDIRECCION DE MEDIO AMBIENTE, COMO LO SON ATENDER REPORTES POR TIRADERO DE AGUAS JABONOSAS, MALTRATO ANIMAL Y CONTAMINACION AUDITIVA, ASI COMO DIVERSOS TIPOS DE CONTAMINACION"
TXT_RAM_AMBIENTAL = "PARA LLEVAR A CABO ACTIVIDADES DE ESTERILIZACIONES DE PERROS Y GATOS, RECOLECCION DE MERMA DE FRUTAS Y VERDURAS EN SUPERMERCADOS Y REFORESTACIONES"

MAPEO_SOLICITANTES = {
    12: {"solicita": "COB CHAVEZ NARCISO DEL JESUS", "vehiculo": "MOTO SUSUKI", "placa": "85GWU7", "actividad": TXT_DESARROLLO_URBANO},
    13: {"solicita": "PEREZ MAZIN CARLOS EDUARDO", "vehiculo": "MOTO SUSUKI", "placa": "86GWU7", "actividad": TXT_DESARROLLO_URBANO},
    14: {"solicita": "DE LA CRUZ PEREZ WILLIAN ARLEY", "vehiculo": "MOTO SUSUKI", "placa": "86GWU8", "actividad": TXT_DESARROLLO_URBANO},
    15: {"solicita": "COB CHAVEZ NARCISO DEL JESUS", "vehiculo": "MOTO SUSUKI", "placa": "87GWU8", "actividad": TXT_DESARROLLO_URBANO},
    16: {"solicita": "NOEL CHAN", "vehiculo": "MOTO HONDA", "placa": "88GWU7", "actividad": TXT_DESARROLLO_URBANO},
    17: {"solicita": "NOEL CHAN", "vehiculo": "MOTO SUSUKI", "placa": "88GWU8", "actividad": TXT_MEDIO_AMBIENTE},
    18: {"solicita": "NOEL CHAN", "vehiculo": "MOTO SUSUKI", "placa": "89GWU7", "actividad": TXT_MEDIO_AMBIENTE},
    19: {"solicita": "NOEL CHAN", "vehiculo": "MOTO SUSUKI", "placa": "89GWU8", "actividad": TXT_MEDIO_AMBIENTE},
    20: {"solicita": "NOEL CHAN", "vehiculo": "MOTO DINAMO", "placa": "90GWU7", "actividad": TXT_MEDIO_AMBIENTE},
    21: {"solicita": "NOEL CHAN", "vehiculo": "MOTO HONDA", "placa": "90GWU8", "actividad": TXT_MEDIO_AMBIENTE},
    23: {"solicita": "RENAN/HELDER", "vehiculo": "AUTOMOVIL JETTA", "placa": "DFT565C", "actividad": TXT_DESARROLLO_URBANO},
    24: {"solicita": "QUEVEDO", "vehiculo": "CAMIONETA RAM 701", "placa": "CN2633B", "actividad": TXT_RAM_AMBIENTAL},
}

MAPA_DIA_CARGA = {"Lunes": "MARTES", "Jueves": "VIERNES"}
PASSWORD_DEFAULT_ADMIN = "LIAN"
SESSION_TTL_MIN = 30

# ==========================================================
# HASHING DE CONTRASEÑA (pbkdf2)
# ==========================================================
def hash_password(password: str) -> str:
    salt = os.urandom(16)
    pwd_hash = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 200_000)
    return f"{salt.hex()}${pwd_hash.hex()}"

def verify_password(password: str, stored: str) -> bool:
    try:
        salt_hex, hash_hex = stored.split("$")
        salt = bytes.fromhex(salt_hex)
        pwd_hash = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 200_000)
        return pwd_hash.hex() == hash_hex
    except Exception as e:
        log.warning(f"verify_password fallo: {e}")
        return False

# ==========================================================
# PERSISTENCIA CON MIGRACIÓN AUTOMÁTICA
# ==========================================================
def leer_config() -> dict:
    if "config_memoria" in st.session_state:
        return st.session_state.config_memoria

    cfg = {
        "asignacion_comodin": {},
        "transferencias_libres": [],
        "historial_movimientos": [],
        "passwords": {PASSWORD_DEFAULT_ADMIN: hash_password("admin123")}, 
    }

    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r") as f:
                loaded = json.load(f)
                cfg.update(loaded)
        except Exception as e:
            log.error(f"No se pudo leer {CONFIG_FILE}: {e}")

    pwds = cfg.setdefault("passwords", {})
    migrated = False
    for user, pwd in list(pwds.items()):
        if isinstance(pwd, str) and "$" not in pwd:
            pwds[user] = hash_password(pwd)
            migrated = True
            log.info(f"Password migrado a hash para usuario {user}")

    for k in ("historial_movimientos",):
        cfg.setdefault(k, [])
    cfg.setdefault("asignacion_comodin", {})
    cfg.setdefault("transferencias_libres", [])

    st.session_state.config_memoria = cfg
    if migrated:
        _persistir_config(cfg)
    return cfg

def _persistir_config(cfg: dict) -> bool:
    st.session_state.config_memoria = cfg
    try:
        with open(CONFIG_FILE, "w") as f:
            json.dump(cfg, f)
        return True
    except Exception as e:
        log.error(f"No se pudo persistir config: {e}")
        st.error(f"⚠️ No se pudo guardar la configuración localmente: {e}")
        return False

def guardar_config(cfg: dict) -> bool:
    return _persistir_config(cfg)

# ==========================================================
# BUDGET
# ==========================================================
def calcular_presupuesto_efectivo() -> dict:
    cfg = leer_config()
    presupuestos = PRESUPUESTO_BASE_POR_SOLICITANTE.copy()

    for solicitante, extra in cfg.get("asignacion_comodin", {}).items():
        if solicitante in presupuestos:
            presupuestos[solicitante] += float(extra)

    for t in cfg.get("transferencias_libres", []):
        o, d, m = t.get("origen"), t.get("destino"), float(t.get("monto", 0.0))
        if o in presupuestos and d in presupuestos:
            presupuestos[o] = max(0.0, presupuestos[o] - m)
            presupuestos[d] += m

    return presupuestos

def verificar_bloqueo_descarga(df_1: pd.DataFrame, df_2: pd.DataFrame, presupuestos: dict):
    bloqueado, msgs = False, []
    for sol, max_p in presupuestos.items():
        g1 = df_1[df_1["Solicitante"] == sol]["Importe"].sum()
        g2 = df_2[df_2["Solicitante"] == sol]["Importe"].sum()
        tot = g1 + g2
        if tot > max_p + 0.001:
            bloqueado = True
            msgs.append(
                f"• **{sol}**: acumulado **${tot:,.2f}** vs autorizado **${max_p:,.2f}** "
                f"(excedido ${tot - max_p:,.2f})."
            )
    tot_global = df_1["Importe"].sum() + df_2["Importe"].sum()
    if tot_global > PRESUPUESTO_GLOBAL + 0.001:
        bloqueado = True
        msgs.append(
            f"• **Global**: **${tot_global:,.2f}** excede **${PRESUPUESTO_GLOBAL:,.2f}** "
            f"por **${tot_global - PRESUPUESTO_GLOBAL:,.2f}**."
        )
    return bloqueado, msgs

def validar_importe_por_area(df: pd.DataFrame, presupuestos: dict) -> list[str]:
    avisos = []
    por_area = df.groupby("Solicitante")["Importe"].sum()
    for sol, tot in por_area.items():
        max_p = presupuestos.get(sol, 0.0)
        if tot > max_p + 0.001:
            avisos.append(f"⚠️ **{sol}**: cargó **${tot:,.2f}** vs autorizado **${max_p:,.2f}**.")
    return avisos

# ==========================================================
# UTILIDADES Y TIEMPO REAL
# ==========================================================
def limpiar_texto_operador(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("none", "null", "nan", "") else s

def nombre_archivo(prefijo: str, turno: str, f_prog: date, ext: str) -> str:
    dia = MAPA_DIA_CARGA.get(turno, turno.upper() if turno else "")
    return f"{prefijo}_{dia}_{f_prog.strftime('%d_%m_%Y')}.{ext}"

def default_prog_fecha(tab_dia: str, hoy: date) -> date:
    target = {"lunes": 1, "jueves": 4}.get(tab_dia)
    if target is None:
        return hoy + timedelta(days=1)
    delta = (target - hoy.weekday()) % 7
    return hoy + timedelta(days=delta if delta > 0 else 7)

def flash(msg: str, icon: str = "✅"):
    st.session_state["_flash"] = (msg, icon)

def show_flash():
    if "_flash" in st.session_state:
        msg, icon = st.session_state.pop("_flash")
        st.toast(msg, icon=icon)

def get_live_dataframe(df_guardado: pd.DataFrame, dia: str) -> pd.DataFrame:
    """Inyecta los valores actuales de los widgets en el DF para tiempo real."""
    df_live = df_guardado.copy()
    for idx, row in df_live.iterrows():
        r = int(row["row"])
        widget_key = f"imp_{dia}_{r}"
        if widget_key in st.session_state:
            df_live.loc[idx, "Importe"] = st.session_state[widget_key]
    return df_live

# ==========================================================
# FETCH
# ==========================================================
@st.cache_data(ttl=300, show_spinner=False)
def _fetch_remoto(_fecha_key: str):
    filas_l, filas_j = [], []
    try:
        r = requests.get(_webhook_url(), timeout=8, allow_redirects=True)
        r.raise_for_status()
        data = r.json()
    except Exception as e:
        log.error(f"Error fetch webhook: {e}")
        return None

    dict_l = {int(it["row"]): it for it in data.get("lunes", []) if "row" in it}
    dict_j = {int(it["row"]): it for it in data.get("jueves", []) if "row" in it}

    for rnum in sorted(MAPEO_SOLICITANTES):
        info = MAPEO_SOLICITANTES[rnum]
        for dict_src, filas in ((dict_l, filas_l), (dict_j, filas_j)):
            it = dict_src.get(rnum, {})
            filas.append({
                "row": rnum, "Solicitante": info["solicita"], "Vehículo": info["vehiculo"],
                "Placa": info["placa"], "Actividad": info["actividad"],
                "Operador": limpiar_texto_operador(it.get("encargado", "")),
                "Importe": float(it.get("importe") or 0.0),
                "Real": float(it.get("real") or 0.0),
            })
    return pd.DataFrame(filas_l), pd.DataFrame(filas_j)

def obtener_datos_dos_hojas(forzar: bool = False):
    hoy = date.today().isoformat()
    if forzar:
        _fetch_remoto.clear()
        st.session_state.pop("df_lunes", None)
        st.session_state.pop("df_jueves", None)

    if ("df_lunes" in st.session_state and "df_jueves" in st.session_state
            and st.session_state.get("df_fecha") == hoy):
        return st.session_state.df_lunes.copy(), st.session_state.df_jueves.copy()

    res = _fetch_remoto(hoy)
    if res is None:
        if "df_lunes" in st.session_state:
            st.warning("⚠️ No se pudo refrescar desde Google Sheets. Usando datos en memoria.")
            return st.session_state.df_lunes.copy(), st.session_state.df_jueves.copy()
        filas = [{
            "row": r, "Solicitante": i["solicita"], "Vehículo": i["vehiculo"],
            "Placa": i["placa"], "Actividad": i["actividad"],
            "Operador": "", "Importe": 0.0, "Real": 0.0,
        } for r, i in sorted(MAPEO_SOLICITANTES.items())]
        df = pd.DataFrame(filas)
        res = (df.copy(), df.copy())

    df_l, df_j = res
    st.session_state.df_lunes = df_l.copy()
    st.session_state.df_jueves = df_j.copy()
    st.session_state.df_fecha = hoy
    return df_l, df_j

# ==========================================================
# SAVE CON RETRY
# ==========================================================
def _post_retry(payload: dict, retries: int = 3, timeout: int = 12):
    for attempt in range(retries):
        try:
            r = requests.post(_webhook_url(), json=payload, timeout=timeout, allow_redirects=True)
            if r.status_code == 200:
                return r
            log.warning(f"POST HTTP {r.status_code} (intento {attempt + 1}/{retries})")
        except requests.RequestException as e:
            log.warning(f"POST error (intento {attempt + 1}/{retries}): {e}")
        if attempt < retries - 1:
            time_module.sleep(2 ** attempt)
    return None

def enviar_datos_hoja(df: pd.DataFrame, hoja: str, tipo: str,
                      f_elab: date, f_prog: date, historico_obj: dict | None = None) -> bool:
    payload = {
        "hoja": hoja, "tipo": tipo, "registros": [],
        "fecha_elaboro": f_elab.strftime("%d/%m/%Y"),
        "fecha_prog": f_prog.strftime("%d/%m/%Y"),
    }
    if historico_obj:
        payload["historico"] = historico_obj

    for _, fila in df.iterrows():
        imp = fila["Importe"] if tipo == "solicitado" else fila["Real"]
        payload["registros"].append({
            "row": int(fila["row"]),
            "encargado": limpiar_texto_operador(fila["Operador"]),
            "importe": float(imp) if pd.notna(imp) else 0.0,
        })

    res = _post_retry(payload)
    if res is None:
        log.error(f"Guardado fallido hoja={hoja} tipo={tipo}")
        return False

    try:
        ok = res.json().get("status") == "success"
    except Exception:
        ok = False

    if ok:
        key_state = "df_lunes" if hoja == "lunes" else "df_jueves"
        if key_state in st.session_state:
            mem = st.session_state[key_state]
            for _, r_env in df.iterrows():
                mask = mem["row"] == int(r_env["row"])
                if tipo == "solicitado":
                    mem.loc[mask, "Operador"] = limpiar_texto_operador(r_env["Operador"])
                    mem.loc[mask, "Importe"] = r_env["Importe"]
                else:
                    mem.loc[mask, "Real"] = r_env["Real"]
            st.session_state[key_state] = mem
    else:
        log.error(f"Webhook respondió sin success: hoja={hoja} tipo={tipo}")
    return ok

# ==========================================================
# EXCEL / PDF
# ==========================================================
@st.cache_data(ttl=300, show_spinner=False)
def generar_excel_oficial_formato(df_datos: pd.DataFrame, dia_nombre: str,
                                  f_elab: date, f_prog: date) -> bytes:
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "".join(c for c in dia_nombre.lower() if c.isalnum())[:31] or "hoja"
    ws.views.sheetView[0].showGridLines = True

    f_tit = Font(name="Calibri", size=10, bold=True)
    f_sub = Font(name="Calibri", size=9, bold=True)
    f_hdr = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    f_bold = Font(name="Calibri", size=9, bold=True)
    f_dat = Font(name="Calibri", size=8)
    fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    bd = Border(*(Side(style="thin", color="000000"),) * 4)

    ws["D2"] = "H. AYUNTAMIENTO DE CAMPECHE"; ws["D2"].font = f_tit
    ws["D2"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B4"] = "Unidad:"; ws["B4"].font = f_sub
    ws["C4"] = "DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE"; ws["C4"].font = f_sub
    ws["B5"] = "Subdireccion:"; ws["B5"].font = f_sub
    ws["H8"] = "Elaboro:"; ws["H8"].font = f_sub
    ws["H8"].alignment = Alignment(horizontal="right")
    ws["I8"] = f_elab.strftime("%d/%m/%Y"); ws["I8"].font = f_sub
    ws["H9"] = "Programacion para el dia:"; ws["H9"].font = f_sub
    ws["H9"].alignment = Alignment(horizontal="right")
    ws["I9"] = f_prog.strftime("%d/%m/%Y"); ws["I9"].font = f_sub

    hdrs = [
        (2, "NOMBRE DEL\nENCARGADO"), (3, "VEHÍCULO"), (4, "PLACA"),
        (5, "OFICIAL /\nCOMODATO"), (6, "LITROS"), (7, "IMPORTE"),
        (8, "MAGNA / DIESEL"), (9, "ACTIVIDAD"),
    ]
    for col, txt in hdrs:
        c = ws.cell(row=11, column=col, value=txt)
        c.font, c.fill, c.border = f_hdr, fill, bd
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[11].height = 28

    for rnum in sorted(MAPEO_SOLICITANTES):
        info = MAPEO_SOLICITANTES[rnum]
        fila = df_datos[df_datos["row"] == rnum]
        if not fila.empty:
            it = fila.iloc[0]
            op, veh, plc = str(it["Operador"]).strip(), str(it["Vehículo"]).strip(), str(it["Placa"]).strip()
            imp, act = float(it["Importe"]), str(it["Actividad"]).strip()
        else:
            op, veh, plc = "", info["vehiculo"], info["placa"]
            imp, act = 0.0, info["actividad"]

        ws.cell(row=rnum, column=2, value=op).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=rnum, column=3, value=veh).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=rnum, column=4, value=plc).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=rnum, column=5, value="OFICIAL").alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=rnum, column=6, value="").alignment = Alignment(horizontal="center", vertical="center")
        c_imp = ws.cell(row=rnum, column=7, value=imp)
        c_imp.number_format = "$#,##0.00"
        c_imp.alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=rnum, column=8, value="MAGNA").alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=rnum, column=9, value=act).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for ci in range(2, 10):
            ws.cell(row=rnum, column=ci).font = f_dat
            ws.cell(row=rnum, column=ci).border = bd
        ws.row_dimensions[rnum].height = 24
        if imp == 0.0:
            ws.row_dimensions[rnum].hidden = True

    c = ws.cell(row=25, column=6, value="TOTAL"); c.font = f_bold; c.border = bd
    c.alignment = Alignment(horizontal="right", vertical="center")
    c = ws.cell(row=25, column=7, value="=SUM(G12:G24)")
    c.font, c.number_format, c.border = f_bold, "$#,##0.00", bd
    c.alignment = Alignment(horizontal="right", vertical="center")
    for ci in (2, 3, 4, 5, 8, 9):
        ws.cell(row=25, column=ci).border = bd

    for col, w in {"A": 3, "B": 24, "C": 18, "D": 12, "E": 14, "F": 10, "G": 14, "H": 14, "I": 52}.items():
        ws.column_dimensions[col].width = w

    wb.save(output)
    return output.getvalue()

@st.cache_data(ttl=300, show_spinner=False)
def generar_pdf_oficial(df_cargas: pd.DataFrame, dia_nombre: str,
                        f_elab: date, f_prog: date) -> bytes:
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    dia_h = MAPA_DIA_CARGA.get(dia_nombre, dia_nombre.upper())
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 6, "H. AYUNTAMIENTO DE CAMPECHE", 0, 1, "C")
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 5, f"DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE - OFICIO DE CARGA {dia_h}", 0, 1, "C")
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(140, 5, "Unidad: DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE", 0, 0, "L")
    pdf.cell(130, 5, f'Elaboro: {f_elab.strftime("%d/%m/%Y")}', 0, 1, "R")
    pdf.cell(140, 5, "", 0, 0, "L")
    pdf.cell(130, 5, f'Programacion: {f_prog.strftime("%d/%m/%Y")}', 0, 1, "R")
    pdf.ln(4)

    widths = (45, 32, 18, 18, 22, 16, 117)
    with pdf.table(col_widths=widths,
                   text_align=("LEFT", "LEFT", "CENTER", "CENTER", "RIGHT", "CENTER", "LEFT"),
                   line_height=4.5) as table:
        pdf.set_font("Helvetica", "B", 8)
        hr = table.row()
        for h in ["NOMBRE DEL ENCARGADO", "VEHICULO", "PLACA", "REGIMEN", "IMPORTE", "TIPO", "ACTIVIDAD"]:
            hr.cell(h)
        pdf.set_font("Helvetica", "", 7.5)
        total = 0.0
        for _, row in df_cargas.iterrows():
            r = table.row()
            r.cell(str(row["Operador"]).strip())
            r.cell(str(row["Vehículo"]).strip())
            r.cell(str(row["Placa"]).strip())
            r.cell("OFICIAL")
            r.cell(f"${float(row['Importe']):,.2f}")
            r.cell("MAGNA")
            r.cell(str(row["Actividad"]).strip())
            total += float(row["Importe"])
        pdf.set_font("Helvetica", "B", 8)
        tr = table.row()
        tr.cell(f"TOTAL AUTORIZADO {dia_h}:", colspan=4, align="RIGHT")
        tr.cell(f"${total:,.2f}", align="RIGHT")
        tr.cell("", colspan=2)
    return bytes(pdf.output())

# ==========================================================
# LOGIN
# ==========================================================
def session_valida() -> bool:
    exp = st.session_state.get("exp")
    if not exp or datetime.now(ZONA) > exp:
        st.session_state.pop("usuario_logueado", None)
        st.session_state.pop("exp", None)
        return False
    return True

def login_flow():
    if "intentos_login" not in st.session_state:
        st.session_state.intentos_login = 0

    st.title("⛽ Control y Solicitud de Combustible")
    st.caption("Dirección de Desarrollo Urbano y Medio Ambiente — H. Ayuntamiento de Campeche")
    _, col, _ = st.columns([1, 2, 1])
    with col:
        with st.form("form_login"):
            st.subheader("🔐 Acceso Administrador")
            pwd = st.text_input("Contraseña", type="password")
            if st.form_submit_button("Entrar", use_container_width=True):
                if st.session_state.intentos_login >= 5:
                    st.error("🚫 Demasiados intentos fallidos. Recarga la página o espera.")
                    st.stop()
                stored = leer_config().get("passwords", {}).get(PASSWORD_DEFAULT_ADMIN, "")
                if stored and verify_password(pwd, stored):
                    st.session_state.usuario_logueado = PASSWORD_DEFAULT_ADMIN
                    st.session_state.exp = datetime.now(ZONA) + timedelta(minutes=SESSION_TTL_MIN)
                    st.session_state.intentos_login = 0
                    st.rerun()
                else:
                    st.session_state.intentos_login += 1
                    time_module.sleep(0.8)
                    st.error("Contraseña incorrecta.")

# ==========================================================
# RENDER CARGA (CON PRECALCULO DE TOTALES DE ÁREA EN TIEMPO REAL)
# ==========================================================
def render_carga_dia(dia: str, df_dia: pd.DataFrame, df_otro: pd.DataFrame,
                     presupuestos: dict, f_elab: date, f_prog: date) -> pd.DataFrame:
    titulo = f"##### 🚗 Solicitud Oficial de Carga del {dia.upper()} (Carga: {MAPA_DIA_CARGA.get(dia.capitalize(), dia.upper())})"
    st.markdown(titulo)
    st.caption("Selecciona operador y captura importe. Las barras muestran el consumo TOTAL del área.")

    # 1. PRECALCULAR TOTALES REALES POR ÁREA
    live_totals = {}
    for sol in df_dia["Solicitante"].unique():
        sl = df_dia[df_dia["Solicitante"] == sol]["Importe"].sum()
        so = df_otro[df_otro["Solicitante"] == sol]["Importe"].sum()
        live_totals[sol] = sl + so

    for _, row in df_dia.iterrows():
        r = int(row["row"])
        sol = row["Solicitante"]
        saved_val = float(row["Importe"])
        widget_key = f"imp_{dia}_{r}"
        live_val = st.session_state.get(widget_key, saved_val)
        live_totals[sol] = live_totals[sol] - saved_val + live_val

    # 2. DIBUJAR LA INTERFAZ
    nuevos = []
    for _, row in df_dia.iterrows():
        r = int(row["row"])
        sol = row["Solicitante"]
        ops = [""] + OPERADORES_POR_SOLICITANTE.get(sol, [])
        cur = limpiar_texto_operador(row["Operador"])
        if cur and cur not in ops:
            ops.append(cur)
        ops.append("➕ OTRO (ESCRIBIR NOMBRE)")
        idx = ops.index(cur) if cur in ops else 0

        with st.container(border=True):
            c_a, c_v, c_p, c_o, c_i, c_prog = st.columns([1.5, 1.2, 0.9, 1.8, 0.9, 1.7])
            
            c_a.markdown(f"**{sol}**")
            c_v.write(row["Vehículo"])
            c_p.markdown(f"`{row['Placa']}`")

            sel = c_o.selectbox(f"Op {dia} {r}", ops, index=idx,
                                key=f"op_{dia}_{r}", label_visibility="collapsed")
            if sel == "➕ OTRO (ESCRIBIR NOMBRE)":
                ext = c_o.text_input(f"Nombre {dia} {r}", key=f"ext_{dia}_{r}",
                                     placeholder="NOMBRE COMPLETO")
                op_final = ext.strip().upper()
            else:
                op_final = sel

            imp = c_i.number_input(
                f"Imp {dia} {r}", value=float(row["Importe"]),
                step=50.0, min_value=0.0, format="%.2f",
                key=f"imp_{dia}_{r}", label_visibility="collapsed",
            )

            # 3. MOSTRAR BARRA USANDO EL TOTAL PRECALCULADO
            presupuesto_area = presupuestos.get(sol, 1.0)
            total_area_semana = live_totals[sol]
            pct = min(1.0, total_area_semana / presupuesto_area) if presupuesto_area > 0 else 0.0
            
            if total_area_semana > presupuesto_area:
                c_prog.progress(1.0, text=f"⚠️ Excedido ({pct*100:.0f}%)")
            else:
                c_prog.progress(pct, text=f"{pct*100:.0f}% del Área")
            c_prog.caption(f"Semana: ${total_area_semana:,.0f} / ${presupuesto_area:,.0f}")

        nuevos.append({
            "row": r, "Solicitante": sol, "Vehículo": row["Vehículo"],
            "Placa": row["Placa"], "Actividad": row["Actividad"],
            "Operador": op_final, "Importe": imp, "Real": row["Real"],
        })

    df_edit = pd.DataFrame(nuevos)

    for aviso in validar_importe_por_area(df_edit, presupuestos):
        st.warning(aviso)

    if st.button(f"💾 Guardar {dia.upper()} en Google Sheets", type="primary",
                 use_container_width=True, key=f"save_{dia}"):
        with st.spinner("Guardando en Google Sheets…"):
            if enviar_datos_hoja(df_edit, hoja=dia, tipo="solicitado",
                                 f_elab=f_elab, f_prog=f_prog):
                for r in df_edit["row"].astype(int):
                    for pfx in ("op", "imp", "ext"):
                        st.session_state.pop(f"{pfx}_{dia}_{r}", None)
                flash(f"✅ {dia.capitalize()} guardado y sincronizado")
                st.rerun()
            else:
                st.error("❌ Error al guardar en Google Sheets. Revisa los logs.")

    with st.expander(f"🗑️ Quitar carga del {dia.upper()}"):
        opciones = [
            f"Fila {r} - {i['solicita']} ({i['vehiculo']} {i['placa']})"
            for r, i in sorted(MAPEO_SOLICITANTES.items())
        ]
        sel_del = st.selectbox(f"Vehículo a eliminar ({dia}):", opciones, key=f"del_sel_{dia}")
        confirmar = st.checkbox("⚠️ Confirmo eliminar esta carga (reintegra presupuesto)",
                                key=f"del_conf_{dia}")
        if st.button(f"❌ Eliminar carga {dia.upper()}", key=f"del_btn_{dia}",
                     use_container_width=True, disabled=not confirmar):
            r_target = int(sel_del.split(" - ")[0].replace("Fila ", ""))
            df_edit.loc[df_edit["row"] == r_target, ["Operador", "Importe"]] = ["", 0.0]
            if enviar_datos_hoja(df_edit, hoja=dia, tipo="solicitado",
                                 f_elab=f_elab, f_prog=f_prog):
                for pfx in ("op", "imp", "ext"):
                    st.session_state.pop(f"{pfx}_{dia}_{r_target}", None)
                flash(f"Carga Fila {r_target} eliminada", "✅")
                st.rerun()
            else:
                st.error("❌ No se pudo eliminar en Google Sheets.")

    st.markdown("---")
    bloqueado, detalles = verificar_bloqueo_descarga(df_edit, df_otro, presupuestos)
    if bloqueado:
        st.error("⛔ **DESCARGA BLOQUEADA POR EXCEDENTE**")
        st.warning("Revisa:\n" + "\n".join(detalles) +
                   "\n\n💡 *Asigna comodín o transfiere presupuesto en la Pestaña 1.*")
    else:
        st.success("✅ Presupuestos en orden. Formatos listos para descarga.")

    df_solo = df_edit[df_edit["Importe"] > 0].copy()
    nombre_x = nombre_archivo("SOLICITUD", dia.capitalize(), f_prog, "xlsx")
    nombre_p = nombre_archivo("OFICIO", dia.capitalize(), f_prog, "pdf")

    excel_bytes = generar_excel_oficial_formato(df_edit, dia.capitalize(), f_elab, f_prog) if not bloqueado else b""
    pdf_bytes = generar_pdf_oficial(df_solo, dia.capitalize(), f_elab, f_prog) if not bloqueado else b""

    c1, c2 = st.columns(2)
    with c1:
        st.download_button(f"📥 Descargar Excel ({nombre_x})", excel_bytes,
                           file_name=nombre_x, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           use_container_width=True, disabled=bloqueado)
    with c2:
        st.download_button(f"📄 Descargar PDF ({nombre_p})", pdf_bytes,
                           file_name=nombre_p, mime="application/pdf",
                           use_container_width=True, disabled=bloqueado)
    return df_edit

# ==========================================================
# FLUJO PRINCIPAL
# ==========================================================
def main():
    if "usuario_logueado" not in st.session_state:
        st.session_state.usuario_logueado = None

    if st.session_state.usuario_logueado is None or not session_valida():
        login_flow()
        st.stop()

    show_flash()
    ahora = datetime.now(ZONA)
    hoy = date.today()

    cfg = leer_config()
    presupuestos = calcular_presupuesto_efectivo()

    # --- HEADER PREMIUM (Azul Pavo) ---
    c1, c2 = st.columns([3.2, 0.8])
    with c1:
        st.markdown("""
        <div style="display: flex; align-items: center; gap: 15px; margin-bottom: 20px;">
            <div style="background: linear-gradient(135deg, #06B6D4, #0891B2); padding: 15px; border-radius: 18px; font-size: 28px; box-shadow: 0 4px 12px rgba(6,182,212,0.3);">⛽</div>
            <div>
                <h1 style="margin: 0; font-size: 2.2rem; line-height: 1.2;">Control de Combustible</h1>
                <p style="margin: 0; color: #64748B; font-weight: 700; font-size: 0.95rem;">👑 Panel de Administrador · <span style="font-weight:500;">""" + ahora.strftime('%d/%m/%Y %I:%M %p') + """</span></p>
            </div>
        </div>
        """, unsafe_allow_html=True)
        
    with c2:
        st.write("")
        st.write("")
        if st.button("🔄 Sincronizar", use_container_width=True):
            obtener_datos_dos_hojas(forzar=True)
            flash("Datos sincronizados con Google Sheets", "✅")
            st.rerun()
        if st.button("🚪 Salir", use_container_width=True):
            st.session_state.usuario_logueado = None
            st.session_state.pop("exp", None)
            st.rerun()

    # Cambiar contraseña
    with st.expander("🔑 Cambiar mi contraseña"):
        c1, c2, c3 = st.columns([2, 2, 1.2])
        np = c1.text_input("Nueva contraseña (mín. 4):", type="password", key="np")
        cp = c2.text_input("Confirmar:", type="password", key="cp")
        c3.write("")
        c3.write("")
        if c3.button("💾 Actualizar", use_container_width=True):
            if len(np.strip()) < 4:
                st.error("Mínimo 4 caracteres.")
            elif np != cp:
                st.error("No coinciden.")
            else:
                cfg["passwords"] = {PASSWORD_DEFAULT_ADMIN: hash_password(np.strip())}
                if guardar_config(cfg):
                    flash("Contraseña actualizada", "✅")
                    st.rerun()

    df_lunes, df_jueves = obtener_datos_dos_hojas()

    # ¡AQUÍ ESTÁ LA MAGIA DEL TIEMPO REAL!
    # Creamos copias con lo que el usuario tiene tecleado en los inputs
    df_lunes_live = get_live_dataframe(df_lunes, "lunes")
    df_jueves_live = get_live_dataframe(df_jueves, "jueves")

    st.markdown("<br>", unsafe_allow_html=True)
    tab_saldos, tab_lunes, tab_jueves, tab_auditoria, tab_mantenimiento = st.tabs([
        "📊 Presupuestos", "📄 LUNES", "📄 JUEVES", "✅ Auditoría", "🛠️ Cierre",
    ])

    # ---- TAB SALDOS ----
    with tab_saldos:
        st.markdown("##### 💵 Balance Semanal")
        # Usamos las variables _live para que la tabla reaccione al instante
        tl, tj = df_lunes_live["Importe"].sum(), df_jueves_live["Importe"].sum()
        tot = tl + tj
        saldo = PRESUPUESTO_GLOBAL - tot
        
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Presupuesto Global", f"${PRESUPUESTO_GLOBAL:,.2f}", help="Tope total de la semana")
        c2.metric("Solicitado Lunes", f"${tl:,.2f}")
        c3.metric("Solicitado Jueves", f"${tj:,.2f}")
        c4.metric("Saldo Libre", f"${saldo:,.2f}", 
                  delta="Restante" if saldo >= 0 else "Excedido",
                  delta_color="normal" if saldo >= 0 else "inverse")

        st.write("")
        
        # --- TABLA MEJORADA CON BARRA DE PROGRESO ---
        filas, saldos_por_area, excedentes = [], {}, 0.0
        for sol, pe in presupuestos.items():
            # Usamos las variables _live
            sl = df_lunes_live[df_lunes_live["Solicitante"] == sol]["Importe"].sum()
            sj = df_jueves_live[df_jueves_live["Solicitante"] == sol]["Importe"].sum()
            st_tot = sl + sj
            disp = pe - st_tot
            saldos_por_area[sol] = disp
            if disp < 0:
                excedentes += abs(disp)
            
            pct_uso = min(100.0, (st_tot / pe) * 100) if pe > 0 else 0.0
            nombre_corto = sol.split()[0] + " " + sol.split()[1] if len(sol.split()) > 1 else sol
            
            est = ("✅ 100%" if disp == 0 else
                   "⚠️ Excedido" if disp < 0 else
                   "🟢 Con Saldo" if st_tot > 0 else "⚪ Sin Carga")
            
            filas.append({
                "Área": nombre_corto, 
                "Autorizado": pe, 
                "Lunes": sl, 
                "Jueves": sj,
                "Total Solicitado": st_tot, 
                "Saldo": disp, 
                "Uso": pct_uso,
                "Estatus": est,
            })
            
        st.dataframe(
            pd.DataFrame(filas), 
            use_container_width=True, 
            hide_index=True,
            column_config={
                "Autorizado": st.column_config.NumberColumn(format="$%.2f"),
                "Lunes": st.column_config.NumberColumn(format="$%.2f"),
                "Jueves": st.column_config.NumberColumn(format="$%.2f"),
                "Total Solicitado": st.column_config.NumberColumn(format="$%.2f"),
                "Saldo": st.column_config.NumberColumn(format="$%.2f"),
                "Uso": st.column_config.ProgressColumn(
                    "Consumo Presupuesto",
                    help="Porcentaje del presupuesto ejercido",
                    format="%.0f%%",
                    min_value=0.0,
                    max_value=100.0,
                ),
            }
        )

        st.divider()
        st.markdown("##### 🔀 Comodín y Transferencias")
        asig = cfg.get("asignacion_comodin", {})
        comodin_usado = sum(asig.values())
        comodin_disp = max(0.0, min(BOLSA_COMODIN_TOTAL - comodin_usado,
                                     max(0.0, saldo + excedentes)))

        col1, col2 = st.columns(2)
        
        # --- PANEL DE COMODÍN ---
        with col1:
            with st.container(border=True):
                st.markdown(f"🎁 **Bolsa Comodín** (${BOLSA_COMODIN_TOTAL:,.2f})")
                
                if comodin_disp > 0:
                    st.info(f"💵 Disponible para asignar: **${comodin_disp:,.2f}**")
                    dest = st.selectbox("Asignar a:", list(PRESUPUESTO_BASE_POR_SOLICITANTE), key="comodin_dest")
                    st.caption(f"Saldo actual de {dest}: `${saldos_por_area.get(dest, 0):,.2f}`")
                    monto = st.number_input("Monto a asignar $", min_value=0.0, max_value=float(comodin_disp), step=50.0, value=0.0, key="comodin_monto")
                    
                    if st.button("➕ Asignar Comodín", use_container_width=True, key="btn_comodin"):
                        if monto > 0:
                            asig[dest] = asig.get(dest, 0.0) + monto
                            cfg["asignacion_comodin"] = asig
                            cfg.setdefault("historial_movimientos", []).append({
                                "fecha": ahora.strftime("%d/%m/%Y %I:%M %p"),
                                "tipo": "🎁 COMODÍN", "origen": "BOLSA",
                                "destino": dest, "monto": float(monto),
                            })
                            if guardar_config(cfg):
                                flash(f"Comodín ${monto:,.2f} → {dest}", "✅")
                                st.rerun()
                        else:
                            st.warning("El monto debe ser mayor a $0.")
                else:
                    st.success("✅ **Comodín Agotado**")
                    for k, v in asig.items():
                        st.markdown(f"- {v:,.2f} asignados a **{k}**")

        # --- PANEL DE TRANSFERENCIAS ---
        with col2:
            with st.container(border=True):
                st.markdown("🤝 **Transferencia entre Áreas**")
                lista = list(PRESUPUESTO_BASE_POR_SOLICITANTE)
                co, cd = st.columns(2)
                orig = co.selectbox("Origen:", lista, key="tr_orig")
                destinos = [s for s in lista if s != orig]
                dest = cd.selectbox("Destino:", destinos, key="tr_dest")
                
                s_orig = max(0.0, saldos_por_area.get(orig, 0.0))
                
                if s_orig > 0:
                    st.info(f"💵 Saldo disponible en {orig.split()[0]}: **${s_orig:,.2f}**")
                    monto_t = st.number_input("Monto a transferir $", min_value=0.0, max_value=float(s_orig), step=50.0, value=0.0, key="tr_monto")
                    
                    if st.button("🔄 Ejecutar Transferencia", use_container_width=True, key="btn_trans"):
                        if monto_t > 0:
                            cfg.setdefault("transferencias_libres", []).append({
                                "origen": orig, "destino": dest, "monto": float(monto_t),
                            })
                            cfg.setdefault("historial_movimientos", []).append({
                                "fecha": ahora.strftime("%d/%m/%Y %I:%M %p"),
                                "tipo": "🤝 TRANSFERENCIA", "origen": orig,
                                "destino": dest, "monto": float(monto_t),
                            })
                            if guardar_config(cfg):
                                flash(f"${monto_t:,.2f} transferidos a {dest.split()[0]}", "🤝")
                                st.rerun()
                        else:
                            st.warning("El monto debe ser mayor a $0.")
                else:
                    st.error(f"🔒 **{orig.split()[0]} no tiene saldo disponible** ($0.00). No se pueden realizar transferencias.")

        # --- BITÁCORA ---
        hist = cfg.get("historial_movimientos", [])
        if hist:
            st.write("")
            st.markdown("##### 📜 Bitácora de Movimientos")
            df_hist = pd.DataFrame(hist)
            df_hist = df_hist.rename(columns={"fecha": "Fecha", "tipo": "Tipo", "origen": "Origen", "destino": "Destino", "monto": "Monto"})
            st.dataframe(df_hist, use_container_width=True, hide_index=True,
                         column_config={"Monto": st.column_config.NumberColumn(format="$%.2f")})

        st.divider()
        with st.expander("⚠️ Zona de Peligro: Resetear Presupuestos"):
            st.write("Esto borrará todos los comodines, transferencias y la bitácora, devolviendo los montos a su valor Base.")
            conf_reset = st.checkbox("Confirmo que deseo borrar todos los movimientos", key="conf_reset_saldos")
            if st.button("🔄 Restablecer a Valores Base", use_container_width=True, disabled=not conf_reset, key="btn_reset_saldos", type="primary"):
                cfg["asignacion_comodin"] = {}
                cfg["transferencias_libres"] = []
                cfg["historial_movimientos"] = []
                if guardar_config(cfg):
                    flash("Presupuestos restablecidos", "🔄")
                    st.rerun()

    # ---- TAB LUNES ----
    with tab_lunes:
        f_elab_l = st.date_input("Elaboración", value=hoy, key="felab_l")
        f_prog_l = st.date_input("Programación", value=default_prog_fecha("lunes", hoy), key="fprog_l")
        # Pasamos las versiones LIVE para que la barra también esté sincronizada
        render_carga_dia("lunes", df_lunes_live, df_jueves_live, presupuestos, f_elab_l, f_prog_l)

    # ---- TAB JUEVES ----
    with tab_jueves:
        st.info(f"💡 Lunes solicitó **${tl:,.2f}**. Saldo libre global: "
                f"**${max(0.0, PRESUPUESTO_GLOBAL - tl):,.2f}**.")
        f_elab_j = st.date_input("Elaboración", value=hoy, key="felab_j")
        f_prog_j = st.date_input("Programación", value=default_prog_fecha("jueves", hoy), key="fprog_j")
        # Pasamos las versiones LIVE
        render_carga_dia("jueves", df_jueves_live, df_lunes_live, presupuestos, f_elab_j, f_prog_j)

    # ---- TAB AUDITORÍA ----
    with tab_auditoria:
        st.markdown("##### 🔍 Auditoría Real")
        c_l, c_j = st.columns(2)
        cols = ["Vehículo", "Placa", "Importe", "Real"]

        with c_l:
            st.markdown("📋 **LUNES**")
            df_al = st.data_editor(df_lunes[cols].copy(), use_container_width=True, height=450,
                                   disabled=["Vehículo", "Placa", "Importe"],
                                   column_config={
                                       "Importe": st.column_config.NumberColumn("Sol. ($)", format="$%.2f"),
                                       "Real": st.column_config.NumberColumn("Real ($)", min_value=0.0,
                                                                             step=50.0, format="$%.2f"),
                                   }, hide_index=True, key="aud_l")
            if st.button("💾 Guardar Real LUNES", use_container_width=True, key="save_real_l"):
                df_ = df_lunes.copy(); df_["Real"] = df_al["Real"]
                if enviar_datos_hoja(df_, "lunes", "real", hoy, hoy):
                    flash("Real Lunes guardado", "✅")
                    st.rerun()
                else:
                    st.error("Error al guardar Real Lunes.")

        with c_j:
            st.markdown("📋 **JUEVES**")
            df_aj = st.data_editor(df_jueves[cols].copy(), use_container_width=True, height=450,
                                   disabled=["Vehículo", "Placa", "Importe"],
                                   column_config={
                                       "Importe": st.column_config.NumberColumn("Sol. ($)", format="$%.2f"),
                                       "Real": st.column_config.NumberColumn("Real ($)", min_value=0.0,
                                                                             step=50.0, format="$%.2f"),
                                   }, hide_index=True, key="aud_j")
            if st.button("💾 Guardar Real JUEVES", use_container_width=True, key="save_real_j"):
                df_ = df_jueves.copy(); df_["Real"] = df_aj["Real"]
                if enviar_datos_hoja(df_, "jueves", "real", hoy, hoy):
                    flash("Real Jueves guardado", "✅")
                    st.rerun()
                else:
                    st.error("Error al guardar Real Jueves.")

        tot_sol = df_al["Importe"].sum() + df_aj["Importe"].sum()
        tot_real = df_al["Real"].sum() + df_aj["Real"].sum()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Solicitado", f"${tot_sol:,.2f}")
        c2.metric("Total Real", f"${tot_real:,.2f}")
        c3.metric("Ahorro", f"${tot_sol - tot_real:,.2f}")
        c4.metric("Saldo Libre", f"${PRESUPUESTO_GLOBAL - tot_real:,.2f}")

        conf_arch = st.checkbox("Confirmo archivar en 'historico'", key="conf_archivar")
        if st.button("💾 Archivar Balance", type="primary", use_container_width=True,
                     disabled=not conf_arch, key="btn_archivar"):
            detalles = []
            for rnum in sorted(MAPEO_SOLICITANTES):
                rl = df_lunes[df_lunes["row"] == rnum].iloc[0]
                rj = df_jueves[df_jueves["row"] == rnum].iloc[0]
                tu = rl["Real"] + rj["Real"]
                if tu > 0:
                    detalles.append(f"{rl['Vehículo']} - ${tu:,.2f}")
            folio = f"SEMANA-{f_prog_j.strftime('%Y%m%d')}"
            payload = {
                "folio": folio, "fecha_elaboro": hoy.strftime("%d/%m/%Y"),
                "fecha_prog": f_prog_j.strftime("%d/%m/%Y"),
                "fecha_registro": ahora.strftime("%d/%m/%Y %I:%M %p"),
                "total_solicitado": float(tot_sol), "total_ejercido": float(tot_real),
                "ahorro": float(tot_sol - tot_real),
                "detalle_unidades": "; ".join(detalles) or "Sin cargas",
            }
            if enviar_datos_hoja(df_jueves, "jueves", "real", hoy, f_prog_j, historico_obj=payload):
                flash(f"Folio {folio} archivado", "✅")
                st.rerun()
            else:
                st.error("Error al archivar.")

    # ---- TAB MANTENIMIENTO ----
    with tab_mantenimiento:
        st.markdown("##### 🛠️ Cierre de Viernes")
        with st.container(border=True):
            st.warning("⚠️ Esta acción limpia **lunes**, **jueves**, comodín, transferencias y bitácora. "
                       "Hazlo solo el viernes después de archivar.")
            conf1 = st.checkbox("Confirmo que ya archivé el balance de la semana", key="conf_clean_1")
            conf2 = st.checkbox("Confirmo REESTABLECER TODO a $0.00", key="conf_clean_2")
            if st.button("🗑️ Reestablecer Todo", use_container_width=True,
                         disabled=not (conf1 and conf2), key="btn_clean"):
                df_l = df_lunes.copy(); df_l[["Operador", "Importe", "Real"]] = ["", 0.0, 0.0]
                df_j = df_jueves.copy(); df_j[["Operador", "Importe", "Real"]] = ["", 0.0, 0.0]
                ok = True
                for df_, h in ((df_l, "lunes"), (df_j, "jueves")):
                    ok &= enviar_datos_hoja(df_, h, "solicitado", hoy, hoy)
                    ok &= enviar_datos_hoja(df_, h, "real", hoy, hoy)
                cfg["asignacion_comodin"] = {}
                cfg["transferencias_libres"] = []
                cfg["historial_movimientos"] = []
                guardar_config(cfg)
                if ok:
                    for pfx in ("op", "imp", "ext", "save", "del_sel", "del_conf", "del_btn"):
                        for k in list(st.session_state.keys()):
                            if k.startswith(f"{pfx}_"):
                                st.session_state.pop(k, None)
                    flash("Sistema reiniciado para la próxima semana", "✅")
                    st.rerun()
                else:
                    st.error("❌ Algunos guardados fallaron. Revisa logs antes de reintentar.")

if __name__ == "__main__":
    main()
