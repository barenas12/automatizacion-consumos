import streamlit as st
import subprocess
import os
import json
import base64
from datetime import date, timedelta, datetime
from pathlib import Path

st.set_page_config(page_title="Automatizacion · ARCSAS", page_icon="⚙️", layout="centered")

AZUL  = "#2B6CB0"; AZUL_L = "#EBF2FA"; VERDE = "#3A9E6F"
ROJO  = "#D63B3B"; FONDO  = "#F2F5F9"; CARD  = "#FFFFFF"
TEXTO = "#1E2535"; GRIS   = "#7A8499"; BORDE = "#DDE3ED"

RUTA_TIMESTAMP = Path(__file__).parent / "ultima_actualizacion.json"
RUTA_SMS_DEF   = r"C:\Users\SISTEMAS\Documents\Consumos\consumos_sms.xlsx"
RUTA_WA_DEF    = r"C:\Users\SISTEMAS\Documents\Consumos\consumos_whatsapp.xlsx"

def logo_b64():
    ruta = Path(__file__).parent / "logo_corto.png"
    if ruta.exists():
        return base64.b64encode(ruta.read_bytes()).decode()
    return None

logo = logo_b64()
logo_html = f'<img src="data:image/png;base64,{logo}" style="height:44px;">' if logo else "⚙️"

def guardar_timestamp(canal):
    ahora = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
    data  = {}
    if RUTA_TIMESTAMP.exists():
        try: data = json.loads(RUTA_TIMESTAMP.read_text(encoding="utf-8"))
        except: pass
    data[canal] = ahora
    RUTA_TIMESTAMP.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

def leer_timestamps():
    if RUTA_TIMESTAMP.exists():
        try:
            d = json.loads(RUTA_TIMESTAMP.read_text(encoding="utf-8"))
            return d.get("sms", "Sin registro"), d.get("wa", "Sin registro")
        except: pass
    return "Sin registro", "Sin registro"

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;700&family=JetBrains+Mono:wght@400;500&display=swap');
html, body, [class*="css"] {{ font-family:'Plus Jakarta Sans',sans-serif; color:{TEXTO}; }}
.stApp {{ background:{FONDO}; }}
.block-container {{ max-width:760px; padding-top:2rem; }}
.app-header {{ background:white; border-radius:14px; padding:20px 28px; margin-bottom:24px; border:1px solid {BORDE}; box-shadow:0 1px 4px rgba(0,0,0,0.06); display:flex; align-items:center; gap:16px; }}
.header-title {{ font-size:18px; font-weight:700; color:{TEXTO}; }}
.header-sub {{ font-size:12px; color:{GRIS}; margin-top:2px; }}
.card {{ background:white; border-radius:12px; padding:22px 24px; border:1px solid {BORDE}; box-shadow:0 1px 3px rgba(0,0,0,0.05); margin-bottom:16px; }}
.sec-title {{ font-size:11px; font-weight:700; letter-spacing:1.2px; text-transform:uppercase; color:{GRIS}; margin-bottom:14px; padding-bottom:8px; border-bottom:1px solid {BORDE}; }}
.fecha-row {{ display:flex; gap:16px; background:{AZUL_L}; border-radius:10px; padding:14px 16px; margin:12px 0; font-family:'JetBrains Mono',monospace; font-size:13px; color:{AZUL}; }}
.log-box {{ background:#1E2235; border-radius:10px; padding:16px 18px; font-family:'JetBrains Mono',monospace; font-size:12px; color:#A8D8A8; white-space:pre-wrap; max-height:360px; overflow-y:auto; line-height:1.6; border:1px solid #2D3452; }}
.ts-box {{ background:white; border:1px solid {BORDE}; border-radius:10px; padding:14px 18px; font-size:12px; color:{GRIS}; margin-top:8px; }}
.ts-box b {{ color:{TEXTO}; }}
.warning-box {{ background:#FFF8E1; border:1px solid #FFE082; border-radius:10px; padding:12px 16px; font-size:13px; color:#7B5800; margin-bottom:16px; }}
.stButton > button {{ background:{AZUL}; color:white; border:none; border-radius:8px; font-weight:600; font-size:14px; padding:10px 0; width:100%; transition:all 0.2s; font-family:'Plus Jakarta Sans',sans-serif; }}
.stButton > button:hover {{ background:#1E4E8C; transform:translateY(-1px); box-shadow:0 4px 12px rgba(43,108,176,0.35); }}
.stDateInput label, .stTextInput label {{ font-size:11px !important; font-weight:600 !important; letter-spacing:0.8px; text-transform:uppercase; color:{GRIS} !important; }}
</style>
""", unsafe_allow_html=True)

st.markdown(f"""
<div class="app-header">{logo_html}
    <div>
        <div class="header-title">Automatizacion de Consumos</div>
        <div class="header-sub">Solo para administradores · ARCSAS</div>
    </div>
</div>
""", unsafe_allow_html=True)

st.markdown('<div class="warning-box">⚠️ <strong>Acceso restringido.</strong> Asegurate de que los archivos Excel <b>no esten abiertos</b> antes de ejecutar.</div>', unsafe_allow_html=True)

# ── Fechas ────────────────────────────────────────────────────────────────────
st.markdown('<div class="card"><div class="sec-title">Rango de fechas</div>', unsafe_allow_html=True)
hoy = date.today()
c1, c2 = st.columns(2)
with c1: fecha_inicio = st.date_input("Fecha inicio", value=hoy - timedelta(days=7))
with c2: fecha_fin    = st.date_input("Fecha fin",    value=hoy)

fi_sms = fecha_inicio.strftime("%d%m%Y")
ff_sms = fecha_fin.strftime("%d%m%Y")
fi_wa  = fecha_inicio.strftime("%Y-%m-%d")
ff_wa  = fecha_fin.strftime("%Y-%m-%d")

st.markdown(f'<div class="fecha-row"><div><b>SMS:</b> {fi_sms} a {ff_sms}</div><div style="margin-left:24px"><b>WhatsApp:</b> {fi_wa} a {ff_wa}</div></div></div>', unsafe_allow_html=True)

# ── Rutas ─────────────────────────────────────────────────────────────────────
st.markdown('<div class="card"><div class="sec-title">Rutas de archivos</div>', unsafe_allow_html=True)
c1, c2 = st.columns(2)
with c1: ruta_sms = st.text_input("consumos_sms.xlsx",      value=RUTA_SMS_DEF)
with c2: ruta_wa  = st.text_input("consumos_whatsapp.xlsx", value=RUTA_WA_DEF)
st.markdown('</div>', unsafe_allow_html=True)

# ── Helpers ───────────────────────────────────────────────────────────────────
def make_env(extra={}):
    return {**os.environ,
            "FECHA_INICIO_SMS": fi_sms, "FECHA_FIN_SMS": ff_sms,
            "FECHA_INICIO_WA":  fi_wa,  "FECHA_FIN_WA":  ff_wa,
            "RUTA_SMS": ruta_sms, "RUTA_WA": ruta_wa, **extra}

def run(nombre, extra={}):
    ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre)
    return subprocess.run(["python", ruta], capture_output=True, text=True,
                          encoding="utf-8", env=make_env(extra))

def fmt(res):
    ok  = res.returncode == 0
    out = res.stdout + ("\n\nERROR:\n" + res.stderr if not ok else "\n\n✓ Completado")
    return out, ok

# ── Botones ───────────────────────────────────────────────────────────────────
st.markdown('<div class="card"><div class="sec-title">Ejecutar</div>', unsafe_allow_html=True)
col_b1, col_b2, col_b3 = st.columns(3)
log_area = st.empty()
ts_area  = st.empty()

def mostrar_ts():
    s, w = leer_timestamps()
    ts_area.markdown(f'<div class="ts-box"><b>Ultima actualizacion</b><br><br>💬 SMS<br><b>{s}</b><br><br>📱 WhatsApp<br><b>{w}</b></div>', unsafe_allow_html=True)

mostrar_ts()

with col_b1:
    if st.button("▶ Solo SMS"):
        with st.spinner("Procesando SMS..."):
            res = run("login.py")          # solo descarga + open-sms.py
        salida, ok = fmt(res)
        if ok: guardar_timestamp("sms")
        log_area.markdown(f'<div class="log-box">{salida}</div>', unsafe_allow_html=True)
        mostrar_ts()

with col_b2:
    if st.button("▶ Solo WhatsApp"):
        with st.spinner("Procesando WhatsApp..."):
            res = run("open-whatsapp.py")  # solo whatsapp, sin SMS
        salida, ok = fmt(res)
        if ok: guardar_timestamp("wa")
        log_area.markdown(f'<div class="log-box">{salida}</div>', unsafe_allow_html=True)
        mostrar_ts()

with col_b3:
    if st.button("⚡ Ejecutar Todo"):
        log_total = ""
        with st.spinner("Procesando SMS..."):
            res = run("login.py")
        salida, ok_sms = fmt(res)
        log_total += salida + "\n\n"
        if ok_sms: guardar_timestamp("sms")

        with st.spinner("Procesando WhatsApp..."):
            res = run("open-whatsapp.py")
        salida, ok_wa = fmt(res)
        log_total += salida
        if ok_wa: guardar_timestamp("wa")

        log_area.markdown(f'<div class="log-box">{log_total}</div>', unsafe_allow_html=True)
        mostrar_ts()

st.markdown('</div>', unsafe_allow_html=True)
st.markdown(f'<div style="text-align:center;margin-top:20px;font-size:12px;color:{GRIS};">Dashboard → <code>streamlit run dashboard.py</code></div>', unsafe_allow_html=True)