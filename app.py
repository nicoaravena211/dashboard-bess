"""
Dashboard de operación · Atlantica
BESS María Elena y portafolio de generación.

Qué hace:
  - Meses cerrados: se leen de budgets.xlsx (no se consultan a la API).
  - Meses pendientes y últimos 30 días: se consultan a las API del Coordinador (en paralelo y con caché).
  - PRMTE horario con CMG (preliminar o definitivo), consolidados mensual y anual en Excel.
  - Reporte semanal (lunes a domingo) en PDF para San Pedro III, Doña Carmen y María Elena.

Secrets requeridos (Manage app > Settings > Secrets): API_KEY_PRMTE y API_KEY_CMG.
"""
import calendar
import io
import threading
import time
import unicodedata
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import date, timedelta
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import plotly.graph_objects as go  # noqa: E402
import requests  # noqa: E402
import streamlit as st  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from reportlab.lib import colors  # noqa: E402
from reportlab.lib.enums import TA_JUSTIFY  # noqa: E402
from reportlab.lib.pagesizes import letter  # noqa: E402
from reportlab.lib.styles import ParagraphStyle  # noqa: E402
from reportlab.lib.units import mm  # noqa: E402
from reportlab.lib.utils import ImageReader  # noqa: E402
from reportlab.pdfgen import canvas as rl_canvas  # noqa: E402
from reportlab.platypus import Paragraph, Table, TableStyle  # noqa: E402

# =========================================================
# CONFIGURACION GENERAL
# =========================================================
print("[INICIO] el script de la app empezó a ejecutarse", flush=True)
st.set_page_config(page_title="Dashboard de operación · Atlantica", page_icon="⚡", layout="wide",
                   initial_sidebar_state="expanded")

RAIZ = Path(__file__).resolve().parent
LOGO = RAIZ / "logo_atlantica.png"
ARCHIVO_EXCEL = RAIZ / "budgets.xlsx"

COLOR_PRIMARIO, COLOR_SECUNDARIO = "#1565C0", "#65BDEB"
COLOR_BUDGET, COLOR_BUDGET_PPA, COLOR_BUDGET_PROYECTO = "#0B3D91", "#2EAD5B", "#F05A28"
COLOR_TEXTO, COLOR_TEXTO_2, COLOR_BORDE = "#172B4D", "#5E6C84", "#DFE1E6"
COLOR_REJILLA = "rgba(94,108,132,0.18)"
COLOR_LOGO = (0, 96, 114)  # verde azulado del logo de Atlantica
FUENTE_WEB = "Gadugi, 'Segoe UI', Arial, sans-serif"
FUENTE_EXCEL = "Gadugi"  # cambia a "Calibri" si prefieres la fuente anterior de los Excel

TZ = "America/Santiago"
ANIO_OPERACIONAL = 2026
PRECIO_PPA = 83.49  # USD/MWh. Solo se usa si un mes no está en la hoja Precios_PPA de budgets.xlsx
TIPO_CMG_DASHBOARD = "PRELIMINAR"  # tipo de CMG para valorizar el Spot del BESS en el dashboard
BARRA_CMG_BESS = "M.ELENA_______220"
UMBRAL_OFFSET_CARGA_BESS_KWH = 450  # carga horaria menor a este valor = offset -> 0
# Columna de María Elena PFV que usa el reporte semanal:
#   "PFV sin BESS kWh"  = inyección del punto JT1 menos la inyección del BESS, tramo a tramo (separa la PFV del BESS)
#   "Neto PV Red kWh"   = neteo del Colab (pone 0 los tramos de 15 min en que el BESS inyecta)
COL_PFV_REPORTE = "PFV sin BESS kWh"

TTL_DATOS = 6 * 3600          # los datos de API se refrescan como máximo cada 6 h (o con el botón Actualizar)
TTL_MES_CERRADO = 24 * 3600   # meses anteriores al actual cambian poco
TTL_ERROR = 300               # una consulta fallida se reintenta a los 5 min
MAX_HILOS = 6                 # consultas simultáneas a la API de medidas (PRMTE)
PAUSA_CMG_SEGUNDOS = 5        # pausa mínima entre consultas de CMG: se hacen de una en una para no saturar la API del CEN
PAUSA_PAGINAS_CMG = 1         # pausa entre páginas de una misma consulta de CMG
SEGUNDOS_ROTACION_GRAFICOS = 10
DIAS_CARRUSEL = 30

ARCHIVO_HOJAS = {"bess_bud": "Budgets", "bess_con": "Consolidado", "proy_bud": "Budgets_Proyectos", "proy_con": "Consolidado_Proyectos", "ppa": "Precios_PPA"}
URL_PRMTE = "https://medidas.api.coordinador.cl/medidas-v2/measurement"
URL_CMG = "https://sipub.api.coordinador.cl/costo-marginal-real/v4/findByDate"

PROYECTOS = {
    "MARIA ELENA PFV": [{"mpid": "MARELENA_220_JT1_GSS", "canal": 3}],
    "SAN PEDRO III": [{"mpid": "SOLRJAMA_220_JT1_RUC", "canal": 3}, {"mpid": "SOLRJAMA_220_JT2_RUC", "canal": 3}],
    "DOÑA CARMEN": [{"mpid": "CDNCARMN_220_J1_ECM", "canal": 3}],
    "LA QUINTA": [{"mpid": "CABRERO_023_PMGD7_QTC", "canal": 3}],
    "LA PERLA": [{"mpid": "LSANGLES_013_PMGD7_LAP", "canal": 3}],
    "LA HUERTA": [{"mpid": "PARRONAL_013_PMGD2_HUE", "canal": 3}],
    "CHACAICO": [{"mpid": "LSANGLES_013_PMGD8_CCC", "canal": 3}],
    "SANCLEMENTE": [{"mpid": "SCLMENTE_013_PMGD4_CFL", "canal": 3}],
    "TRILALEO": [{"mpid": "CHOLGUAN_015_PMGD6_YTL", "canal": 3}],
    "COLLANCO": [{"mpid": "CNSTUCON_023_PMGD4_OAO", "canal": 3}],
}
BESS_MPIDS = ["MARELENA_023_E1_GSS", "MARELENA_023_E7_GSS", "MARELENA_023_E8_GSS", "MARELENA_023_E11_GSS"]
PROYECTOS_PMGD = ["LA QUINTA", "LA PERLA", "LA HUERTA", "CHACAICO", "SANCLEMENTE", "TRILALEO", "COLLANCO"]
ORDEN_GRAFICOS = ["MARIA ELENA PFV", "SAN PEDRO III", "DOÑA CARMEN", "CONSOLIDADO PMGDS", "LA QUINTA", "LA PERLA", "LA HUERTA",
                  "CHACAICO", "SANCLEMENTE", "TRILALEO", "COLLANCO"]
ORDEN_CARRUSEL = ["MARIA ELENA BESS"] + list(PROYECTOS)
ORDEN_MENSUAL = ["LA QUINTA", "LA PERLA", "LA HUERTA", "CHACAICO", "SANCLEMENTE", "TRILALEO", "COLLANCO", "DOÑA CARMEN",
                 "MARIA ELENA PFV", "SAN PEDRO III"]
ORDEN_ANUAL = ["MARIA ELENA BESS", "MARIA ELENA PFV", "SAN PEDRO III", "DOÑA CARMEN", "LA QUINTA", "LA PERLA", "LA HUERTA",
               "CHACAICO", "SANCLEMENTE", "TRILALEO", "COLLANCO"]
MESES_CORTOS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
DIAS_SEMANA = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

# Barra de costo marginal por instalación (CMG horario del PRMTE y reporte semanal)
BARRAS_CMG = {"MARIA ELENA PFV": "M.ELENA_______220", "BESS MARIA ELENA": "M.ELENA_______220",
              "SAN PEDRO III": "SOLARJAMA_____220", "DOÑA CARMEN": "DONA_CARMEN___220"}
TIPOS_CMG = {"Definitivo": "DEFINITIVO", "Preliminar": "PRELIMINAR"}

# Reporte semanal: una ficha por proyecto
REPORTES = [
    {"id": "SAN PEDRO III", "titulo": "San Pedro III", "planta": "Planta Solar San Pedro III", "proyecto": "Proyecto San Pedro III Solar", "col": "Inyección kWh",
     "nota": "Inyección en el punto de medida de San Pedro III (JT1 + JT2)."},
    {"id": "DOÑA CARMEN", "titulo": "Doña Carmen", "planta": "Planta Solar Doña Carmen", "proyecto": "Proyecto Doña Carmen Solar", "col": "Inyección kWh",
     "nota": "Inyección en el punto de medida de Doña Carmen."},
    {"id": "MARIA ELENA PFV", "titulo": "María Elena PFV", "planta": "Planta Solar María Elena", "proyecto": "Proyecto María Elena Solar", "col": COL_PFV_REPORTE,
     "nota": "Inyección de la PFV separada del BESS: inyección del punto JT1 menos la inyección del BESS, tramo a tramo de 15 min (mínimo 0)."},
    {"id": "BESS MARIA ELENA", "titulo": "BESS María Elena", "planta": "BESS María Elena", "proyecto": "Proyecto BESS María Elena", "kind": "bess",
     "nota": "Inyección del BESS: suma de sus 4 puntos de medida (valor absoluto)."},
]

# Credenciales
try:
    API_KEY_PRMTE = st.secrets["API_KEY_PRMTE"]
    API_KEY_CMG = st.secrets["API_KEY_CMG"]
except (KeyError, FileNotFoundError):
    st.error("No se encontraron las credenciales API en Streamlit Secrets.")
    st.info("Configura API_KEY_PRMTE y API_KEY_CMG desde Manage app > Settings > Secrets.")
    st.stop()

st.markdown(f"""
<style>
html, body, .stApp, .stApp p, .stApp li, .stApp label, .stApp button, .stApp h1, .stApp h2, .stApp h3, .stApp h4,
.stApp [data-testid="stMetricLabel"], .stApp [data-testid="stMetricValue"], .stApp [data-baseweb="tab"] p,
.stApp [data-testid="stCaptionContainer"] {{ font-family:{FUENTE_WEB}; }}
.block-container {{ padding-top:1.6rem; padding-bottom:3rem; max-width:1600px; }}
h1 {{ color:{COLOR_TEXTO}; font-size:2.1rem !important; font-weight:700 !important; letter-spacing:-.02em; margin-bottom:.1rem; padding:0 !important; }}
h2, h3 {{ color:{COLOR_TEXTO}; font-weight:650 !important; }}
section[data-testid="stSidebar"] {{ background:#FFFFFF; border-right:1px solid {COLOR_BORDE}; }}
div[data-testid="stMetric"] {{ background:#FFFFFF; border:1px solid {COLOR_BORDE}; border-radius:12px; padding:14px 16px;
  box-shadow:0 2px 7px rgba(23,43,77,.06); min-height:108px; }}
div[data-testid="stMetricLabel"] p {{ color:{COLOR_TEXTO_2}; font-size:.86rem; font-weight:600; }}
div[data-testid="stMetricValue"] {{ color:{COLOR_TEXTO}; font-size:1.45rem; font-weight:700; }}
div[data-testid="stPlotlyChart"] {{ background:#FFFFFF; border:1px solid {COLOR_BORDE}; border-radius:12px; padding:8px;
  box-shadow:0 2px 7px rgba(23,43,77,.05); }}
div[data-testid="stExpander"] {{ background:#FFFFFF; border:1px solid {COLOR_BORDE}; border-radius:10px; }}
div[data-testid="stVerticalBlockBorderWrapper"] {{ border-radius:12px; }}
button[data-baseweb="tab"] {{ font-weight:600; padding:10px 18px; }}
div[data-baseweb="tab-list"] {{ gap:4px; border-bottom:1px solid {COLOR_BORDE}; }}
.chip {{ background:#EAF2FD; color:{COLOR_BUDGET}; border:1px solid #B7D4F4; border-radius:10px; padding:9px 14px;
  text-align:center; font-size:.84rem; font-weight:600; }}
.chip.aviso {{ background:#FFF4E5; color:#8A4B00; border-color:#FFD59A; }}
#MainMenu, footer {{ visibility:hidden; }}
</style>
""", unsafe_allow_html=True)

if LOGO.exists():
    st.logo(str(LOGO), size="large")

# =========================================================
# UTILIDADES
# =========================================================
def ahora():
    """Hora actual de Chile, sin zona horaria (el servidor de Streamlit usa UTC)."""
    return pd.Timestamp.now(tz=TZ).tz_localize(None)


def fmt(valor, decimales=1):
    """Número con formato es-CL: 1.234,5"""
    if valor is None or pd.isna(valor):
        return "–"
    return f"{valor:,.{decimales}f}".replace(",", "§").replace(".", ",").replace("§", ".")


def fmt_signo(valor, decimales=1):
    return ("+" if valor >= 0 else "-") + fmt(abs(valor), decimales)


def quitar_tildes(texto):
    return "".join(c for c in unicodedata.normalize("NFD", str(texto)) if unicodedata.category(c) != "Mn")


def slug(texto):
    return quitar_tildes(texto).lower().replace(" ", "_")


def normalizar_columnas_excel(df):
    eq = {"ano": "Anio", "anio": "Anio", "mes": "Mes", "proyecto": "Proyecto", "budget_generacion_mwh": "Budget_Generacion_MWh",
          "budget_ppa_mwh": "Budget_PPA_MWh", "energia_ppa_mwh": "Energia_PPA_MWh", "energia_spot_mwh": "Energia_Spot_MWh",
          "ingreso_ppa_usd": "Ingreso_PPA_USD", "ingreso_spot_usd": "Ingreso_Spot_USD", "generacion_mwh": "Generacion_MWh", "precio_ppa_usd_mwh": "Precio_PPA_USD_MWh", "precio_ppa": "Precio_PPA_USD_MWh"}

    def clave(nombre):
        n = quitar_tildes(nombre).strip().replace(" ", "_").replace("-", "_")
        while "__" in n:
            n = n.replace("__", "_")
        return n.lower()
    return df.rename(columns={c: eq.get(clave(c), str(c).strip()) for c in df.columns})


def convertir_numerico(serie):
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce")
    return pd.to_numeric(serie.astype(str).str.strip().str.replace(" ", "", regex=False).str.replace(",", ".", regex=False), errors="coerce")


def parse_fecha(serie):
    return pd.to_datetime(serie.astype(str).str[:19], errors="coerce")


def periodos_de_rango(inicio, fin):
    """Meses YYYYMM que cubren un rango de fechas."""
    return [p.strftime("%Y%m") for p in pd.period_range(pd.Timestamp(inicio), pd.Timestamp(fin), freq="M")]


def precio_ppa(precios, anio, mes):
    return precios.get((int(anio), int(mes)), PRECIO_PPA)


def texto_precios_semana(precios, lunes, domingo):
    """Precio PPA de la semana. Si cruza de mes y el precio cambia, muestra ambos."""
    claves = []
    for i in range((domingo - lunes).days + 1):
        d = lunes + timedelta(days=i)
        if (d.year, d.month) not in claves:
            claves.append((d.year, d.month))
    partes = [(precio_ppa(precios, a, m), MESES[m - 1].lower()) for a, m in claves]
    if len({p for p, _ in partes}) == 1:
        return f"USD {fmt(partes[0][0], 2)}/MWh"
    return " y ".join(f"USD {fmt(p, 2)}/MWh ({m})" for p, m in partes)


def periodo_a_texto(periodo):
    return f"{MESES[int(periodo[4:6]) - 1]} {int(periodo[:4])}"


# Rangos de fechas de la sesión
HOY = ahora().normalize()
FECHA_FIN = HOY.strftime("%Y-%m") if HOY.year == ANIO_OPERACIONAL else (f"{ANIO_OPERACIONAL}-12" if HOY.year > ANIO_OPERACIONAL else f"{ANIO_OPERACIONAL}-01")
PERIODOS_ANIO = periodos_de_rango(f"{ANIO_OPERACIONAL}-01-01", pd.Timestamp(f"{FECHA_FIN}-01"))
CARRUSEL_FIN = HOY
CARRUSEL_INI = HOY - pd.Timedelta(days=DIAS_CARRUSEL - 1)
PERIODOS_CARRUSEL = periodos_de_rango(CARRUSEL_INI, CARRUSEL_FIN)

# =========================================================
# CAPA API (en paralelo y con caché compartida entre usuarios)
# =========================================================
@st.cache_resource
def _almacen():
    return {"lock": threading.Lock(), "datos": {}, "ultima": None, "cmg_lock": threading.Lock(), "cmg_ultima": 0.0}


ALM = _almacen()


def _con_cache(clave, ttl, funcion):
    """Caché en memoria, segura para hilos. Los errores se guardan poco tiempo."""
    with ALM["lock"]:
        e = ALM["datos"].get(clave)
        if e and time.time() - e[0] < e[2]:
            return e[1]
    resultado = funcion()
    ok = resultado[0] is not None
    with ALM["lock"]:
        ALM["datos"][clave] = (time.time(), resultado, ttl if ok else TTL_ERROR)
        if ok:
            ALM["ultima"] = time.time()
    return resultado


def _ttl_periodo(periodo):
    return TTL_DATOS if periodo >= ahora().strftime("%Y%m") else TTL_MES_CERRADO


def _pedir_prmte(periodo, mpid, canal):
    params = {"channelId": canal, "measurePointId": mpid, "period": periodo + "012345", "user_key": API_KEY_PRMTE}
    error = None
    for intento in range(3):
        try:
            r = requests.get(URL_PRMTE, params=params, timeout=60)
            if r.status_code == 200:
                data = r.json()
                if isinstance(data, list) and data:
                    return data, None
                error = "respuesta sin registros"
            elif r.status_code == 429:
                error = "límite temporal de solicitudes (HTTP 429)"
            elif r.status_code >= 500:
                error = f"error temporal del servidor (HTTP {r.status_code})"
            else:
                error = f"respuesta HTTP {r.status_code}"
        except requests.Timeout:
            error = "tiempo de espera agotado"
        except requests.ConnectionError:
            error = "error de conexión"
        except requests.RequestException as e:
            error = f"error de comunicación ({type(e).__name__})"
        except ValueError:
            error = "respuesta JSON inválida"
        print(f"[API PRMTE] {periodo} mp={mpid} canal={canal} intento {intento + 1}/3: {error}", flush=True)  # visible en los logs de la app
        if intento < 2:
            time.sleep(3 * (intento + 1))
    return None, error


def prmte(periodo, mpid, canal):
    return _con_cache(("prmte", periodo, mpid, canal), _ttl_periodo(periodo), lambda: _pedir_prmte(periodo, mpid, canal))


def completar_huecos_cmg(df):
    """
    Distingue 'sin respuesta' de 'valor 0':
      - Tramos sin registro DENTRO del periodo que el CEN ya publicó (entre el primer y el último registro) = 0 USD/MWh.
      - Tramos posteriores al último registro publicado quedan sin dato (el CEN aún no los actualiza).
    """
    f = df["Fecha"].sort_values()
    paso = f.diff().dropna().mode()
    paso = pd.Timedelta(paso.iloc[0]) if len(paso) else pd.Timedelta(minutes=15)
    if not pd.Timedelta(minutes=1) <= paso <= pd.Timedelta(hours=1):
        paso = pd.Timedelta(minutes=15)
    indice = pd.date_range(f.iloc[0], f.iloc[-1], freq=paso).union(pd.DatetimeIndex(f))
    return df.set_index("Fecha").reindex(indice).rename_axis("Fecha").fillna(0).reset_index()


def _pedir_cmg(periodo, barra, tipo, intentos=3):
    """
    CMG (cada 15 min) de una barra para un mes. tipo: PRELIMINAR o DEFINITIVO.
    Hasta 3 intentos (con pausa) ante errores de la API o respuestas vacías, como en el Colab. Se piden páginas hasta que venga una vacía.
    Un CMG de 0 USD/MWh es un dato válido (es habitual en horas de alta generación solar): un registro sin valor, o un tramo faltante
    dentro del periodo publicado, se toma como 0. Solo lo posterior al último registro publicado queda sin dato.
    """
    anio, mes = int(periodo[:4]), int(periodo[4:6])
    inicio = pd.Timestamp(anio, mes, 1)
    fin = min(pd.Timestamp(anio, mes, calendar.monthrange(anio, mes)[1]), ahora().normalize())
    if fin < inicio:
        return None, "mes futuro"
    error = "sin registros"
    for intento in range(intentos):
        registros, pagina, error = [], 0, None
        while pagina < 100:
            params = {"startDate": inicio.strftime("%Y-%m-%d"), "endDate": fin.strftime("%Y-%m-%d"), "page": pagina, "limit": 5000,
                      "type": tipo, "bar_transf": barra, "user_key": API_KEY_CMG}
            try:
                r = requests.get(URL_CMG, params=params, timeout=60)
                if r.status_code != 200:
                    error, registros = f"respuesta HTTP {r.status_code}", []
                    break
                datos = r.json().get("data", [])
            except (requests.RequestException, ValueError) as e:
                error, registros = f"error de comunicación ({type(e).__name__})", []
                break
            if not datos:
                break
            registros.extend(datos)
            pagina += 1
            time.sleep(PAUSA_PAGINAS_CMG)
        if registros:
            df = pd.DataFrame(registros)
            if {"fecha", "hra", "min", "cmg_usd_mwh_"}.issubset(df.columns):
                df["Fecha"] = (pd.to_datetime(df["fecha"], errors="coerce") + pd.to_timedelta(convertir_numerico(df["hra"]).fillna(0), unit="h")
                               + pd.to_timedelta(convertir_numerico(df["min"]).fillna(0), unit="m"))
                df["CMG_USD_MWh"] = convertir_numerico(df["cmg_usd_mwh_"]).fillna(0)  # registro publicado sin valor = 0 USD/MWh
                df = df.dropna(subset=["Fecha"]).groupby("Fecha", as_index=False).agg(CMG_USD_MWh=("CMG_USD_MWh", "mean"))
                if not df.empty:
                    return completar_huecos_cmg(df), None
            error = "formato inesperado"
        elif error is None:
            error = "sin registros"
        if intento < intentos - 1:
            time.sleep(max(PAUSA_CMG_SEGUNDOS, 3 * (intento + 1)))
    return None, f"{error} (tras {intentos} intentos)"


def _pedir_cmg_espaciado(periodo, barra, tipo):
    """Una consulta de CMG a la vez, con al menos PAUSA_CMG_SEGUNDOS entre el término de una y el inicio de la siguiente."""
    with ALM["cmg_lock"]:
        espera = PAUSA_CMG_SEGUNDOS - (time.time() - ALM["cmg_ultima"])
        if espera > 0:
            time.sleep(espera)
        try:
            return _pedir_cmg(periodo, barra, tipo)
        finally:
            ALM["cmg_ultima"] = time.time()


def cmg(periodo, barra, tipo):
    return _con_cache(("cmg", periodo, barra, tipo), _ttl_periodo(periodo), lambda: _pedir_cmg_espaciado(periodo, barra, tipo))


def lote(funcion, items):
    """Ejecuta funcion(*item) para cada item en paralelo. Devuelve {item: resultado}."""
    items = list(dict.fromkeys(items))
    if not items:
        return {}
    with ThreadPoolExecutor(MAX_HILOS) as ex:
        return dict(zip(items, ex.map(lambda it: funcion(*it), items)))


def extraer_mediciones(datos, canal):
    campo = f"channel{canal}"
    return [{"Fecha": m.get("dateRange"), "kWh": m.get(campo)} for bloque in (datos or []) for m in bloque.get("measurement", [])]


def serie_15m(brutos, configuraciones, periodos, canal, columna, etiqueta, advertencias, inicio=None, fin=None):
    """Suma por fecha los puntos de medida de una instalación. Devuelve (DataFrame, completo)."""
    registros, completo = [], True
    for conf in configuraciones:
        c = conf.get("canal", canal)
        for per in periodos:
            datos, error = brutos[(per, conf["mpid"], c)]
            med = extraer_mediciones(datos, c)
            if datos is None or not med:
                completo = False
                advertencias.append(f"{etiqueta}, {periodo_a_texto(per)}, {conf['mpid']}: {error or 'sin mediciones'}")
                continue
            registros.extend(med)
    if not registros:
        return pd.DataFrame(columns=["Fecha", columna]), False
    df = pd.DataFrame(registros)
    df["Fecha"] = parse_fecha(df["Fecha"])
    df[columna] = convertir_numerico(df["kWh"]).fillna(0)
    df = df.dropna(subset=["Fecha"])
    if inicio is not None:
        df = df[(df["Fecha"] >= pd.Timestamp(inicio)) & (df["Fecha"] < pd.Timestamp(fin) + pd.Timedelta(days=1))]
    if df.empty:
        return pd.DataFrame(columns=["Fecha", columna]), False
    return df.groupby("Fecha", as_index=False)[columna].sum().sort_values("Fecha"), completo


# =========================================================
# LECTURA DE budgets.xlsx (meses cerrados y budgets)
# =========================================================
def _leer_hoja(hoja, requeridas):
    if not ARCHIVO_EXCEL.exists():
        raise FileNotFoundError(f"No se encontró {ARCHIVO_EXCEL.name} junto a app.py.")
    df = normalizar_columnas_excel(pd.read_excel(ARCHIVO_EXCEL, sheet_name=hoja, engine="openpyxl"))
    faltantes = [c for c in requeridas if c not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas en {hoja}: " + ", ".join(faltantes))
    df = df[requeridas].copy()
    for c in requeridas:
        if c != "Proyecto":
            df[c] = convertir_numerico(df[c])
    if "Proyecto" in df:
        df["Proyecto"] = df["Proyecto"].astype(str).str.strip().str.upper()
    df = df.dropna(subset=requeridas)
    df[["Anio", "Mes"]] = df[["Anio", "Mes"]].astype(int)
    return df


@st.cache_data(ttl=TTL_DATOS, show_spinner=False)
def cargar_excel(mtime):
    """mtime invalida la caché cuando se sube un budgets.xlsx nuevo."""
    bud_b = _leer_hoja(ARCHIVO_HOJAS["bess_bud"], ["Anio", "Mes", "Budget_Generacion_MWh", "Budget_PPA_MWh"])
    if bud_b.empty or not bud_b["Mes"].between(1, 12).all() or bud_b.duplicated(["Anio", "Mes"]).any():
        raise ValueError("La hoja Budgets no contiene información válida o tiene duplicados.")
    con_b = _leer_hoja(ARCHIVO_HOJAS["bess_con"], ["Anio", "Mes", "Energia_PPA_MWh", "Energia_Spot_MWh", "Ingreso_PPA_USD", "Ingreso_Spot_USD"])
    if con_b.duplicated(["Anio", "Mes"]).any():
        raise ValueError("Hay meses duplicados en Consolidado.")
    con_b["Energia_Total_MWh"] = con_b["Energia_PPA_MWh"] + con_b["Energia_Spot_MWh"]
    con_b["Ingreso_Total_USD"] = con_b["Ingreso_PPA_USD"] + con_b["Ingreso_Spot_USD"]
    con_b["Fuente"] = "Excel consolidado"
    bud_p = _leer_hoja(ARCHIVO_HOJAS["proy_bud"], ["Anio", "Mes", "Proyecto", "Budget_Generacion_MWh"])
    con_p = _leer_hoja(ARCHIVO_HOJAS["proy_con"], ["Anio", "Mes", "Proyecto", "Generacion_MWh"])
    for nombre, d in (("Budgets_Proyectos", bud_p), ("Consolidado_Proyectos", con_p)):
        desconocidos = sorted(set(d["Proyecto"]) - set(PROYECTOS))
        if desconocidos or d.duplicated(["Anio", "Mes", "Proyecto"]).any():
            raise ValueError(f"{nombre} contiene proyectos no reconocidos ({desconocidos}) o duplicados.")
    if (con_p["Generacion_MWh"] < 0).any():
        raise ValueError("Consolidado_Proyectos contiene generación negativa.")
    con_p["Fuente"] = "Excel consolidado"
    # Precio PPA por mes (hoja opcional). Si no existe, se usa PRECIO_PPA en todos los meses.
    try:
        ppa = _leer_hoja(ARCHIVO_HOJAS["ppa"], ["Anio", "Mes", "Precio_PPA_USD_MWh"])
        hoja_ppa = True
    except (ValueError, KeyError):
        ppa, hoja_ppa = pd.DataFrame(columns=["Anio", "Mes", "Precio_PPA_USD_MWh"]), False
    if ppa.duplicated(["Anio", "Mes"]).any() or (ppa["Precio_PPA_USD_MWh"] <= 0).any() or not ppa["Mes"].between(1, 12).all():
        raise ValueError("Precios_PPA tiene meses duplicados, meses fuera de 1-12 o precios no positivos.")
    precios = {(int(r.Anio), int(r.Mes)): float(r.Precio_PPA_USD_MWh) for r in ppa.itertuples()}
    return bud_b, con_b, bud_p, con_p, precios, hoja_ppa


# =========================================================
# MESES PENDIENTES Y CARRUSEL (API)
# =========================================================
@st.cache_data(ttl=TTL_DATOS, show_spinner=False)
def cargar_mensuales_api(pend_proyectos, pend_bess, precios_t=()):
    """pend_proyectos: ((proyecto, periodo), ...)   pend_bess: (periodo, ...)"""
    adv, precios = [], dict(precios_t)
    items = {(per, c["mpid"], c["canal"]) for proy, per in pend_proyectos for c in PROYECTOS[proy]}
    items |= {(per, m, 3) for per in pend_bess for m in BESS_MPIDS}
    items |= {(per, m, 1) for per in pend_bess for m in BESS_MPIDS}  # carga del BESS (canal 1)
    items |= {(per, m, 3) for proy, per in pend_proyectos if proy == "MARIA ELENA PFV" for m in BESS_MPIDS}  # para separar el PV del BESS
    brutos = lote(prmte, items)
    cmgs = lote(cmg, [(per, BARRA_CMG_BESS, TIPO_CMG_DASHBOARD) for per in pend_bess])

    filas_p = []
    for proy, per in pend_proyectos:
        if proy == "MARIA ELENA PFV":
            # La inyección del punto JT1 incluye al BESS: el consolidado lleva solo lo que inyecta el PV a la red ("Neto PV Red" del PRMTE:
            # los tramos de 15 min en que el BESS inyecta valen 0), igual que en el Excel PRMTE generado por el dashboard.
            iny, ok_p = serie_15m(brutos, PROYECTOS[proy], [per], 3, "Inyección kWh", proy, adv)
            bess, ok_b = serie_15m(brutos, [{"mpid": m, "canal": 3} for m in BESS_MPIDS], [per], 3, "BESS Raw kWh", "BESS (para separar el PV)", adv)
            if ok_p and ok_b:
                base = iny.merge(bess, on="Fecha", how="left")
                base["BESS Raw kWh"] = base["BESS Raw kWh"].fillna(0)
                base.loc[base["BESS Raw kWh"] > 0, "Inyección kWh"] = 0
                filas_p.append({"Anio": int(per[:4]), "Mes": int(per[4:6]), "Proyecto": proy,
                                "Generacion_MWh": base["Inyección kWh"].sum() / 1000, "Fuente": "API"})
            continue
        df, completo = serie_15m(brutos, PROYECTOS[proy], [per], 3, "kWh", proy, adv)
        if completo:
            filas_p.append({"Anio": int(per[:4]), "Mes": int(per[4:6]), "Proyecto": proy,
                            "Generacion_MWh": df["kWh"].abs().sum() / 1000, "Fuente": "API"})

    mensual_b, diarios = [], []
    for per in pend_bess:
        df, completo = serie_15m(brutos, [{"mpid": m, "canal": 3} for m in BESS_MPIDS], [per], 3, "kWh", "BESS", adv)
        if not completo:
            continue
        df["MWh"] = df["kWh"].abs() / 1000
        df["Tipo"] = "PPA"
        df.loc[(df["Fecha"].dt.hour >= 6) & (df["Fecha"].dt.hour < 21), "Tipo"] = "SPOT"
        df["Dia"] = df["Fecha"].dt.normalize()
        d = df.pivot_table(index="Dia", columns="Tipo", values="MWh", aggfunc="sum", fill_value=0).reset_index()
        d.columns.name = None
        for c in ("PPA", "SPOT"):
            if c not in d:
                d[c] = 0.0
        d = d.rename(columns={"Dia": "Fecha_Dia", "PPA": "Energia_PPA_MWh", "SPOT": "Energia_Spot_MWh"})
        d["Energia_Total_MWh"] = d["Energia_PPA_MWh"] + d["Energia_Spot_MWh"]
        d["Anio"], d["Mes"] = d["Fecha_Dia"].dt.year, d["Fecha_Dia"].dt.month
        # Carga diaria del BESS (canal 1): suma horaria, con la misma regla de offset que el horario
        car, car_ok = serie_15m(brutos, [{"mpid": m, "canal": 1} for m in BESS_MPIDS], [per], 1, "kWh", "BESS (carga)", adv)
        d["Carga_MWh"] = np.nan
        if car_ok and not car.empty:
            ch = car.assign(Hora=car["Fecha"].dt.floor("h")).groupby("Hora")["kWh"].sum().abs()
            ch[ch < UMBRAL_OFFSET_CARGA_BESS_KWH] = 0
            cd = (ch.groupby(ch.index.normalize()).sum() / 1000)
            d["Carga_MWh"] = d["Fecha_Dia"].map(cd)
        diarios.append(d)

        df_cmg, err = cmgs[(per, BARRA_CMG_BESS, TIPO_CMG_DASHBOARD)]
        if df_cmg is None:
            adv.append(f"BESS, {periodo_a_texto(per)}: CMG no disponible ({err}); ingresos Spot no valorizados")
            df["CMG"] = 0.0
        else:
            df = df.merge(df_cmg.rename(columns={"CMG_USD_MWh": "CMG"}), on="Fecha", how="left")
            df["CMG"] = df["CMG"].fillna(0)
        df["Precio"] = precio_ppa(precios, per[:4], per[4:6])
        df.loc[df["Tipo"] == "SPOT", "Precio"] = df["CMG"]
        df["Ingreso"] = df["MWh"] * df["Precio"]
        e = df.groupby("Tipo")["MWh"].sum()
        i = df.groupby("Tipo")["Ingreso"].sum()
        ep, es, ip, isp = e.get("PPA", 0.0), e.get("SPOT", 0.0), i.get("PPA", 0.0), i.get("SPOT", 0.0)
        mensual_b.append({"Anio": int(per[:4]), "Mes": int(per[4:6]), "Energia_PPA_MWh": ep, "Energia_Spot_MWh": es,
                          "Energia_Total_MWh": ep + es, "Ingreso_PPA_USD": ip, "Ingreso_Spot_USD": isp,
                          "Ingreso_Total_USD": ip + isp, "Fuente": "API"})

    cols_p = ["Anio", "Mes", "Proyecto", "Generacion_MWh", "Fuente"]
    cols_b = ["Anio", "Mes", "Energia_PPA_MWh", "Energia_Spot_MWh", "Energia_Total_MWh", "Ingreso_PPA_USD", "Ingreso_Spot_USD",
              "Ingreso_Total_USD", "Fuente"]
    cols_d = ["Fecha_Dia", "Energia_PPA_MWh", "Energia_Spot_MWh", "Energia_Total_MWh", "Carga_MWh", "Anio", "Mes"]
    return (pd.DataFrame(filas_p, columns=cols_p), pd.DataFrame(mensual_b, columns=cols_b),
            pd.concat(diarios, ignore_index=True)[cols_d] if diarios else pd.DataFrame(columns=cols_d), sorted(set(adv)))


@st.cache_data(ttl=TTL_DATOS, show_spinner=False)
def cargar_diarios_carrusel(periodos, inicio, fin):
    adv, resultados = [], []
    inicio, fin = pd.Timestamp(inicio), pd.Timestamp(fin)
    confs = {"MARIA ELENA BESS": [{"mpid": m, "canal": 3} for m in BESS_MPIDS], **PROYECTOS}
    brutos = lote(prmte, {(per, c["mpid"], c["canal"]) for conf in confs.values() for c in conf for per in periodos})
    for proyecto in ORDEN_CARRUSEL:
        partes = []
        for per in periodos:
            df, completo = serie_15m(brutos, confs[proyecto], [per], 3, "kWh", f"Carrusel {proyecto}", adv)
            if completo:
                partes.append(df)
        if not partes:
            adv.append(f"Carrusel {proyecto}: sin datos diarios entre {inicio:%d-%m-%Y} y {fin:%d-%m-%Y}")
            continue
        df = pd.concat(partes, ignore_index=True)
        df["Fecha_Dia"] = df["Fecha"].dt.normalize()
        d = (df.groupby("Fecha_Dia")["kWh"].apply(lambda s: s.abs().sum() / 1000).rename("Energia_MWh").reset_index())
        d = d[(d["Fecha_Dia"] >= inicio) & (d["Fecha_Dia"] <= fin)]
        if d.empty:
            adv.append(f"Carrusel {proyecto}: sin mediciones en los últimos {DIAS_CARRUSEL} días")
            continue
        d["Proyecto"] = proyecto
        resultados.append(d)
    cols = ["Fecha_Dia", "Proyecto", "Energia_MWh"]
    return (pd.concat(resultados, ignore_index=True)[cols] if resultados else pd.DataFrame(columns=cols)), sorted(set(adv))


# =========================================================
# SERIES HORARIAS CON CMG (PRMTE horario y reporte semanal)
# =========================================================
def a_horario(df, columna, indice, metodo="sum"):
    if df is None or df.empty:
        return pd.Series(float("nan"), index=indice)
    g = df.set_index("Fecha")[columna].resample("h")
    serie = g.sum(min_count=1) if metodo == "sum" else g.mean()
    return serie.reindex(indice)


def ingreso_horario(df_energia, columna, df_cmg, indice):
    """Ingreso spot horario = suma de (energía de 15 min x CMG de 15 min), como en el Colab."""
    if df_energia is None or df_energia.empty or df_cmg is None or df_cmg.empty:
        return pd.Series(float("nan"), index=indice)
    m = df_energia[["Fecha", columna]].merge(df_cmg, on="Fecha", how="inner")
    if m.empty:
        return pd.Series(float("nan"), index=indice)
    m["Ingreso"] = m[columna] / 1000 * m["CMG_USD_MWh"]
    return m.set_index("Fecha")["Ingreso"].resample("h").sum(min_count=1).reindex(indice)


@st.cache_data(ttl=TTL_DATOS, show_spinner=False)
def construir_horario(inicio, fin, tipo, parques, precios_t=()):
    """
    Series horarias de los parques pedidos entre dos fechas (YYYY-MM-DD).
    Devuelve ({parque: DataFrame horario}, advertencias).
    Columnas: Fecha, Inyección kWh, [Neto PV Red kWh], [Carga BESS kWh], [CMG USD/MWh, Ingreso USD].
    """
    inicio, fin = pd.Timestamp(inicio).normalize(), pd.Timestamp(fin).normalize()
    periodos = periodos_de_rango(inicio, fin)
    indice = pd.date_range(inicio, fin + pd.Timedelta(hours=23), freq="h")
    codigo = TIPOS_CMG[tipo]
    adv, precios = [], dict(precios_t)

    bess_3 = [{"mpid": m, "canal": 3} for m in BESS_MPIDS]
    bess_1 = [{"mpid": m, "canal": 1} for m in BESS_MPIDS]
    con_bess = "BESS MARIA ELENA" in parques
    necesita_bess = con_bess or "MARIA ELENA PFV" in parques
    items = {(p, c["mpid"], c["canal"]) for n in parques if n in PROYECTOS for c in PROYECTOS[n] for p in periodos}
    if necesita_bess:
        items |= {(p, m, 3) for m in BESS_MPIDS for p in periodos}
    if con_bess:
        items |= {(p, m, 1) for m in BESS_MPIDS for p in periodos}
    brutos = lote(prmte, items)

    barras = sorted({BARRAS_CMG[n] for n in parques if n in BARRAS_CMG})
    cmgs = lote(cmg, [(p, b, codigo) for b in barras for p in periodos])
    cmg15 = {}
    for b in barras:
        partes = []
        for p in periodos:
            d, err = cmgs[(p, b, codigo)]
            if d is None:
                adv.append(f"CMG {tipo} {periodo_a_texto(p)} (barra {b.strip('_')}): {err}")
            else:
                partes.append(d)
        cmg15[b] = (pd.concat(partes).drop_duplicates("Fecha") if partes else pd.DataFrame(columns=["Fecha", "CMG_USD_MWh"]))

    bess_iny = bess_car = pd.DataFrame(columns=["Fecha", "x"])
    if necesita_bess:
        bess_iny, _ = serie_15m(brutos, bess_3, periodos, 3, "BESS Raw kWh", "BESS", adv, inicio, fin)
    if con_bess:
        bess_car, _ = serie_15m(brutos, bess_1, periodos, 1, "Carga BESS kWh", "BESS (carga)", adv, inicio, fin)

    resultado = {}
    for nombre in parques:
        if nombre == "BESS MARIA ELENA":
            df15 = bess_iny.rename(columns={"BESS Raw kWh": "Inyección kWh"})
        else:
            df15, _ = serie_15m(brutos, PROYECTOS[nombre], periodos, 3, "Inyección kWh", nombre, adv, inicio, fin)
        h = pd.DataFrame({"Fecha": indice})
        h["Inyección kWh"] = a_horario(df15, "Inyección kWh", indice).to_numpy()
        col_energia = "Inyección kWh"
        if nombre == "MARIA ELENA PFV":
            base = df15.merge(bess_iny, on="Fecha", how="left")
            base["BESS Raw kWh"] = base["BESS Raw kWh"].fillna(0)
            base["Neto PV Red kWh"] = base["Inyección kWh"]
            base.loc[base["BESS Raw kWh"] > 0, "Neto PV Red kWh"] = 0
            base["PFV sin BESS kWh"] = (base["Inyección kWh"] - base["BESS Raw kWh"].clip(lower=0)).clip(lower=0)
            h["Neto PV Red kWh"] = a_horario(base, "Neto PV Red kWh", indice).to_numpy()
            h["PFV sin BESS kWh"] = a_horario(base, "PFV sin BESS kWh", indice).to_numpy()
            df15, col_energia = base, COL_PFV_REPORTE
        if nombre == "BESS MARIA ELENA":
            carga = pd.to_numeric(a_horario(bess_car, "Carga BESS kWh", indice), errors="coerce")
            carga[carga < UMBRAL_OFFSET_CARGA_BESS_KWH] = 0
            h["Carga BESS kWh"] = carga.to_numpy()
            # Separación PPA (21:00-06:00) y Spot (06:00-21:00), igual que el gráfico de inyección diaria
            ab = bess_iny.assign(kWh=bess_iny["BESS Raw kWh"].abs())
            en_spot = (ab["Fecha"].dt.hour >= 6) & (ab["Fecha"].dt.hour < 21)
            h["Energía PPA kWh"] = a_horario(ab[~en_spot], "kWh", indice).to_numpy()
            h["Energía Spot kWh"] = a_horario(ab[en_spot], "kWh", indice).to_numpy()
            h["Ingreso PPA USD"] = h["Energía PPA kWh"] / 1000 * pd.Series([precio_ppa(precios, f.year, f.month) for f in indice]).to_numpy()
        if nombre in BARRAS_CMG:
            barra = BARRAS_CMG[nombre]
            h["CMG USD/MWh"] = a_horario(cmg15[barra], "CMG_USD_MWh", indice, "mean").to_numpy()
            if nombre != "BESS MARIA ELENA":
                h["Ingreso USD"] = ingreso_horario(df15, col_energia, cmg15[barra], indice).to_numpy()
            else:
                h["Ingreso Spot USD"] = ingreso_horario(ab[en_spot], "kWh", cmg15[barra], indice).to_numpy()
        resultado[nombre] = h
    return resultado, sorted(set(adv))


# =========================================================
# EXCEL
# =========================================================
COLS_SOLO_REPORTE = ["Ingreso USD", "PFV sin BESS kWh", "Energía PPA kWh", "Energía Spot kWh", "Ingreso PPA USD", "Ingreso Spot USD"]


def _fuente(**kw):
    return Font(name=FUENTE_EXCEL, **kw)


@st.cache_data(ttl=TTL_DATOS, show_spinner=False)
def generar_excel_prmte(inicio, fin, tipo, precios_t=()):
    """PRMTE horario de todos los parques, con CMG horario (solo Doña Carmen, San Pedro III, María Elena y BESS)."""
    parques = tuple(PROYECTOS) + ("BESS MARIA ELENA",)
    horario, adv = construir_horario(inicio, fin, tipo, parques, precios_t)
    col_cmg = f"CMG {tipo} USD/MWh"
    hojas, resumen = {}, []
    for nombre in parques:
        h = horario[nombre].drop(columns=COLS_SOLO_REPORTE, errors="ignore").rename(columns={"CMG USD/MWh": col_cmg})
        hojas[nombre] = h
        resumen.append({"Parque": nombre, "Inyección MWh": h["Inyección kWh"].sum(min_count=1) / 1000,
                        "Neto PV Red MWh": h["Neto PV Red kWh"].sum(min_count=1) / 1000 if "Neto PV Red kWh" in h else None,
                        "Carga MWh": h["Carga BESS kWh"].sum(min_count=1) / 1000 if "Carga BESS kWh" in h else None})
    df_res = pd.DataFrame(resumen)
    df_res.insert(0, "Fecha inicio", inicio)
    df_res.insert(1, "Fecha fin", fin)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df_res.to_excel(w, sheet_name="Resumen", index=False)
        for nombre in parques:
            hojas[nombre].to_excel(w, sheet_name=nombre[:31], index=False)
        lado = Side(style="thin", color="DFE1E6")
        borde = Border(left=lado, right=lado, top=lado, bottom=lado)
        for nombre_hoja, ws in w.sheets.items():
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.sheet_view.showGridLines = False
            for c in ws[1]:
                c.fill = PatternFill("solid", fgColor="1565C0")
                c.font = _fuente(size=11, bold=True, color="FFFFFF")
                c.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 22
            for fila in ws.iter_rows(min_row=2):
                for c in fila:
                    c.border = borde
                    c.font = _fuente(size=10)
                    if c.column == 1 and nombre_hoja != "Resumen":
                        c.number_format = "yyyy-mm-dd hh:mm"
                    elif isinstance(c.value, (int, float)):
                        c.number_format = "#,##0.000"
            for col in ws.columns:
                largo = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(largo + 2, 14), 30)
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToWidth = 1
            ws.sheet_properties.pageSetUpPr.fitToPage = True
    return buf.getvalue(), adv


@st.cache_data(show_spinner=False)
def generar_excel_consolidado_mes(df_bess, df_proyectos, anio, mes):
    periodo = f"{anio:04d}-{mes:02d}"
    dp = df_proyectos[(df_proyectos["Anio"] == anio) & (df_proyectos["Mes"] == mes)].set_index("Proyecto")
    filas = [{"Mes": periodo, "Parque": p, "Total Inyección MWh": (dp.loc[p, "Generacion_MWh"] if p in dp.index else None),
              "Distribución contrato": None} for p in ORDEN_MENSUAL]
    b = df_bess[(df_bess["Anio"] == anio) & (df_bess["Mes"] == mes)]
    total = ppa = spot = None
    if not b.empty:
        total, ppa, spot = b.iloc[-1][["Energia_Total_MWh", "Energia_PPA_MWh", "Energia_Spot_MWh"]]
    filas.append({"Mes": periodo, "Parque": "BESS MARIA ELENA (PPA)", "Total Inyección MWh": total, "Distribución contrato": ppa})
    filas.append({"Mes": periodo, "Parque": "BESS MARIA ELENA (SPOT)", "Total Inyección MWh": None, "Distribución contrato": spot})
    nombre_hoja = f"Consolidado {MESES[mes - 1]}"[:31]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame(filas).to_excel(w, sheet_name=nombre_hoja, index=False)
        ws = w.sheets[nombre_hoja]
        punteado = Side(style="dotted", color="000000")
        borde = Border(left=punteado, right=punteado, top=punteado, bottom=punteado)
        for c in ws[1]:
            c.font = _fuente(size=11, bold=True)
            c.fill = PatternFill("solid", fgColor="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = Border(bottom=Side(style="thin", color="000000"))
        ws.row_dimensions[1].height = 20
        fila_ppa = len(ORDEN_MENSUAL) + 2
        ws.merge_cells(start_row=fila_ppa, start_column=3, end_row=fila_ppa + 1, end_column=3)
        ws.cell(fila_ppa, 3).value = total
        for fila in range(2, ws.max_row + 1):
            for col in range(1, 5):
                c = ws.cell(fila, col)
                c.font = _fuente(size=11)
                c.border = borde
                c.alignment = Alignment(horizontal="left" if col <= 2 else "right", vertical="center")
                if col >= 3:
                    c.fill = PatternFill("solid", fgColor="EBF1DE")
                    c.number_format = "#,##0.0"
            ws.row_dimensions[fila].height = 19
        for letra, ancho in zip("ABCD", (13, 25, 22, 23)):
            ws.column_dimensions[letra].width = ancho
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:D{ws.max_row}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = f"A1:D{ws.max_row}"
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def generar_excel_consolidado_anual(df_bess, df_proyectos, anio):
    dp = df_proyectos[df_proyectos["Anio"] == anio][["Proyecto", "Mes", "Generacion_MWh"]]
    db = df_bess[df_bess["Anio"] == anio][["Mes", "Energia_Total_MWh"]].rename(columns={"Energia_Total_MWh": "Generacion_MWh"})
    db["Proyecto"] = "MARIA ELENA BESS"
    datos = pd.concat([db[["Proyecto", "Mes", "Generacion_MWh"]], dp], ignore_index=True)
    tabla = datos.pivot_table(index="Proyecto", columns="Mes", values="Generacion_MWh", aggfunc="sum").reindex(ORDEN_ANUAL).reindex(columns=range(1, 13))
    tabla.columns = MESES_CORTOS
    tabla["Inyección Anual MWh"] = tabla.sum(axis=1, min_count=1)
    tabla = tabla.reset_index().rename(columns={"Proyecto": "Parque"})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        tabla.to_excel(w, sheet_name="Consolidado Anual", index=False, startrow=1)
        ws = w.sheets["Consolidado Anual"]
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
        t = ws.cell(1, 1)
        t.value = f"CONSOLIDADO ANUAL {anio} [MWh]"
        t.fill = PatternFill("solid", fgColor="0B3D91")
        t.font = _fuente(size=13, bold=True, color="FFFFFF")
        t.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 25
        lado = Side(style="thin", color="C9D1D9")
        borde = Border(left=lado, right=lado, top=lado, bottom=lado)
        for col in range(1, 15):
            c = ws.cell(2, col)
            c.font = _fuente(size=11, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1565C0")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borde
        ws.row_dimensions[2].height = 22
        for fila in range(3, ws.max_row + 1):
            for col in range(1, 15):
                c = ws.cell(fila, col)
                c.border = borde
                c.font = _fuente(size=11, bold=(col == 14))
                c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center")
                if col >= 2:
                    c.number_format = "#,##0.0"
                if col == 14:
                    c.fill = PatternFill("solid", fgColor="EBF1DE")
                elif fila % 2 == 0:
                    c.fill = PatternFill("solid", fgColor="F5F7FA")
            ws.row_dimensions[fila].height = 20
        ft = ws.max_row + 1
        ws.cell(ft, 1).value = "TOTAL PORTAFOLIO"
        for col in range(2, 15):
            letra = get_column_letter(col)
            ws.cell(ft, col).value = f"=SUM({letra}3:{letra}{ft - 1})"
            ws.cell(ft, col).number_format = "#,##0.0"
        for col in range(1, 15):
            c = ws.cell(ft, col)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.font = _fuente(size=11, bold=True, color="172B4D")
            c.border = borde
            c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center")
        ws.column_dimensions["A"].width = 25
        for col in range(2, 14):
            ws.column_dimensions[get_column_letter(col)].width = 12
        ws.column_dimensions["N"].width = 22
        ws.freeze_panes = "B3"
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = f"A2:N{ft}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = f"A1:N{ft}"
    return buf.getvalue()


# =========================================================
# INFORME SEMANAL (PDF, formato corporativo de Atlantica)
# =========================================================
DIAS_PERIODO = 7                 # días del informe; terminan en el último día completo (ayer)
VERSION_INFORME = "00"
TEAL = colors.HexColor("#004F5F")  # color de títulos y líneas del formato corporativo
VERDE_LOGO = colors.Color(110 / 255, 211 / 255, 75 / 255)
GRIS_TXT = colors.HexColor("#5E6C84")
PG_W, PG_H = letter
M_X = 70                         # margen lateral (pt)
ANCHO = PG_W - 2 * M_X
C_ENERGIA, C_PPA, C_SPOT, C_CMG24, C_CMGP = "#006072", "#006072", "#6ED34B", "#F05A28", "#E0A100"


def periodo_informe(fin):
    """(inicio, fin, inicio_mes) del informe. 'fin' es el último día completo."""
    fin = pd.Timestamp(fin).normalize()
    return fin - pd.Timedelta(days=DIAS_PERIODO - 1), fin, fin.replace(day=1)


def dia_corto(f):
    return f"{f:%d}-{MESES_CORTOS[f.month - 1].lower()}"


def _recortar(df, ini, fin):
    return df[(df["Fecha"] >= pd.Timestamp(ini)) & (df["Fecha"] < pd.Timestamp(fin) + pd.Timedelta(days=1))].copy()


def ponderado(x):
    return x["ingreso"] / x["mwh_cmg"] if x["mwh_cmg"] > 0 else None


def ponderado_spot(x):
    return x["ing_spot"] / x["spot_cmg"] if x["spot_cmg"] > 0 else None


def resumen_dias(df, col, ini, fin):
    """Resumen diario y total. CMG 24h = media de los CMG horarios del día; CMG ponderado = suma(energía x CMG) / suma(energía)."""
    d = _recortar(df, ini, fin)
    d["Dia"] = d["Fecha"].dt.normalize()
    d["MWh"] = d[col] / 1000
    filas = []
    for dia in pd.date_range(ini, fin, freq="D"):
        x = d[d["Dia"] == dia]
        xe = x[x["MWh"].notna()]
        xc = xe[xe["CMG USD/MWh"].notna()]
        filas.append({"fecha": dia, "mwh": xe["MWh"].sum(), "mwh_cmg": xc["MWh"].sum(), "ingreso": xc["Ingreso USD"].sum(),
                      "cmg24": x["CMG USD/MWh"].mean(), "h_energia": len(xe), "h_cmg": len(xc), "h_total": 24})
    tot = {k: sum(f[k] for f in filas) for k in ("mwh", "mwh_cmg", "ingreso", "h_energia", "h_cmg", "h_total")}
    tot["cmg24"] = d["CMG USD/MWh"].mean()
    return filas, tot


def resumen_dias_bess(df, ini, fin):
    """BESS: energía PPA (21:00-06:00) y Spot (06:00-21:00) por día, con su valorización."""
    d = _recortar(df, ini, fin)
    d["Dia"] = d["Fecha"].dt.normalize()
    filas = []
    for dia in pd.date_range(ini, fin, freq="D"):
        x = d[d["Dia"] == dia]
        con_e = x[x["Inyección kWh"].notna()]
        spot = con_e[(con_e["Fecha"].dt.hour >= 6) & (con_e["Fecha"].dt.hour < 21)]
        spot_cmg = spot[spot["CMG USD/MWh"].notna()]
        filas.append({"fecha": dia, "ppa": con_e["Energía PPA kWh"].sum() / 1000, "spot": con_e["Energía Spot kWh"].sum() / 1000,
                      "spot_cmg": spot_cmg["Energía Spot kWh"].sum() / 1000, "ing_ppa": con_e["Ingreso PPA USD"].sum(),
                      "ing_spot": spot_cmg["Ingreso Spot USD"].sum(), "cmg24": x["CMG USD/MWh"].mean(),
                      "h_energia": len(con_e), "h_spot": len(spot), "h_cmg": len(spot_cmg), "h_total": 24})
    tot = {k: sum(f[k] for f in filas) for k in ("ppa", "spot", "spot_cmg", "ing_ppa", "ing_spot", "h_energia", "h_spot", "h_cmg", "h_total")}
    tot["cmg24"] = d["CMG USD/MWh"].mean()
    return filas, tot


def validar_resumen(tot, titulo):
    """Solo se exige energía medida. Si falta el CMG, el informe se emite igual con un aviso."""
    if tot["h_energia"] == 0:
        raise ValueError(f"Sin datos de inyección para {titulo} en ese periodo.")


def aviso_cmg(tot, tipo, bess=False):
    """Texto de aviso cuando el CEN aún no publica (o publicó solo en parte) los costos marginales del periodo."""
    ref = tot["h_spot"] if bess else tot["h_energia"]
    if ref == 0:
        return None
    if tot["h_cmg"] == 0:
        extra = " Los ingresos PPA no dependen del CMG y sí se informan." if bess else ""
        return (f"Los registros del CEN referentes a costos marginales ({tipo.lower()}) aún no se han actualizado para este periodo. "
                f"El informe se emite sin CMG ni ingresos SPOT; esos valores se completarán cuando el CEN publique la información.{extra}")
    if tot["h_cmg"] < ref:
        return (f"Los registros del CEN de costos marginales ({tipo.lower()}) están incompletos para parte del periodo "
                f"(CMG disponible en {tot['h_cmg']} de {ref} horas). Las horas sin CMG no se valorizan.")
    return None


def _grafico_png(figura):
    buf = io.BytesIO()
    figura.savefig(buf, format="png", dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(figura)
    buf.seek(0)
    return buf


def _estilo_ejes(ax):
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    ax.spines["left"].set_color("#DFE1E6")
    ax.spines["bottom"].set_color("#DFE1E6")
    ax.tick_params(colors="#5E6C84", labelsize=8)
    ax.grid(axis="y", color="#DFE1E6", linewidth=.6)
    ax.set_axisbelow(True)


def _ejes_doble(ax, ax2, cmg_valores):
    """Ambos ejes parten en 0, para que un CMG de 0 USD/MWh quede sobre la base del gráfico."""
    minimo = pd.Series(cmg_valores, dtype=float).min()
    ax.set_ylim(bottom=0)
    if pd.isna(minimo):
        ax2.set_ylim(0, 50)  # sin CMG: eje fijo para que el gráfico no muestre una escala sin sentido
    else:
        ax2.set_ylim(bottom=min(0, minimo))
    ax.set_ylabel("MWh", fontsize=8, color="#5E6C84")
    ax2.set_ylabel("USD/MWh", fontsize=8, color="#5E6C84")
    ax2.tick_params(colors="#5E6C84", labelsize=8)
    ax2.spines[["top"]].set_visible(False)
    _estilo_ejes(ax)


def _leyenda(ax, ax2, columnas):
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper center", bbox_to_anchor=(.5, -.13), ncol=columnas, frameon=False, fontsize=8)


def grafico_semana_horas(df, col, ini, fin, tipo, bess=False):
    """Inyección horaria del periodo (barras) y CMG (línea)."""
    sem = _recortar(df, ini, fin).reset_index(drop=True)
    x = range(len(sem))
    fig, ax = plt.subplots(figsize=(10, 3.3))
    if bess:
        ax.bar(x, sem["Energía PPA kWh"].fillna(0) / 1000, color=C_PPA, width=.9, label="Inyección PPA (MWh)")
        ax.bar(x, sem["Energía Spot kWh"].fillna(0) / 1000, color=C_SPOT, width=.9, label="Inyección Spot (MWh)")
    else:
        ax.bar(x, sem[col] / 1000, color=C_ENERGIA, width=.9, label="Inyección horaria (MWh)")
    ax2 = ax.twinx()
    ax2.plot(x, sem["CMG USD/MWh"], color=C_CMG24, linewidth=1.5, label=f"CMG {tipo} (USD/MWh)")
    marcas = list(range(0, len(sem), 24))
    ax.set_xticks(marcas)
    ax.set_xticklabels([sem["Fecha"].iloc[i].strftime("%d-%m %Hh") for i in marcas], fontsize=8)
    _ejes_doble(ax, ax2, sem["CMG USD/MWh"])
    if not sem["CMG USD/MWh"].notna().any():
        ax.text(.5, .9, "Sin CMG disponible: registros del CEN no actualizados", transform=ax.transAxes, ha="center", fontsize=9, color="#8A4B00",
                bbox=dict(facecolor="white", edgecolor="none", alpha=.9))
    _leyenda(ax, ax2, 3 if bess else 2)
    return fig


def grafico_mes_dias(filas, tipo, bess=False):
    """Generación diaria del mes (barras) con CMG 24h y CMG ponderado (líneas)."""
    x = list(range(len(filas)))
    fig, ax = plt.subplots(figsize=(10, 3.3))
    if bess:
        ppa, spot = [f["ppa"] for f in filas], [f["spot"] for f in filas]
        ax.bar(x, ppa, color=C_PPA, width=.65, label="PPA (MWh)")
        ax.bar(x, spot, bottom=ppa, color=C_SPOT, width=.65, label="Spot (MWh)")
        pond = [ponderado_spot(f) if f["h_cmg"] else None for f in filas]
        etiqueta_p = "CMG ponderado Spot"
    else:
        ax.bar(x, [f["mwh"] if f["h_energia"] else 0 for f in filas], color=C_ENERGIA, width=.65, label="Generación (MWh)")
        pond = [ponderado(f) if f["h_cmg"] else None for f in filas]
        etiqueta_p = "CMG ponderado"
    cmg24 = [None if pd.isna(f["cmg24"]) else f["cmg24"] for f in filas]
    ax2 = ax.twinx()
    ax2.plot(x, cmg24, color=C_CMG24, linewidth=1.4, marker="o", markersize=3, label="CMG 24h")
    ax2.plot(x, pond, color=C_CMGP, linewidth=1.4, marker="o", markersize=3, label=etiqueta_p)
    paso = 1 if len(filas) <= 16 else 2
    ax.set_xticks(x[::paso])
    ax.set_xticklabels([f["fecha"].strftime("%d") for f in filas][::paso], fontsize=8)
    ax.set_xlabel("Día del mes", fontsize=8, color="#5E6C84")
    _ejes_doble(ax, ax2, [v for v in cmg24 + pond if v is not None])
    if not any(v is not None for v in cmg24 + pond):
        ax.text(.5, .9, "Sin CMG disponible: registros del CEN no actualizados", transform=ax.transAxes, ha="center", fontsize=9, color="#8A4B00",
                bbox=dict(facecolor="white", edgecolor="none", alpha=.9))
    _leyenda(ax, ax2, 4)
    return fig


class InformePDF:
    """Informe en el formato corporativo: portada, encabezado con logo y línea, pie con versión y página."""

    def __init__(self, cfg, semana, ini, fin, tipo, paginas):
        self.cfg, self.semana, self.ini, self.fin, self.tipo, self.total, self.pag = cfg, semana, ini, fin, tipo, paginas, 1
        self.buf = io.BytesIO()
        self.c = rl_canvas.Canvas(self.buf, pagesize=letter)
        self.c.setTitle(f"Informe semanal · {cfg['proyecto']} · semana {semana}")

    # ---- elementos comunes
    def _logo(self, x, y_tope, ancho):
        if LOGO.exists():
            img = ImageReader(str(LOGO))
            iw, ih = img.getSize()
            self.c.drawImage(img, x, y_tope - ancho * ih / iw, width=ancho, height=ancho * ih / iw, mask="auto")

    def _marco(self):
        c = self.c
        c.setFillColor(TEAL)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(M_X, PG_H - 31, self.cfg.get("cabecera", "Informe Semanal Operación y Mantenimiento"))
        c.setFont("Helvetica", 10)
        if self.cfg["planta"]:
            c.drawString(M_X, PG_H - 44, self.cfg["planta"])
        self._logo(PG_W - M_X - 135, PG_H - 16, 135)
        c.setStrokeColor(TEAL)
        c.setLineWidth(.75)
        c.line(M_X, PG_H - 60, PG_W - M_X, PG_H - 60)
        c.line(M_X, 45, PG_W - M_X, 45)
        c.setFont("Helvetica", 9.5)
        c.drawString(M_X + 50, 31, f"Versión {VERSION_INFORME}")
        resto, num, pre = f" de {self.total}", str(self.pag), "Página "
        x = PG_W - M_X - c.stringWidth(resto, "Helvetica", 9.5)
        c.drawString(x, 31, resto)
        c.setFont("Helvetica-Bold", 9.5)
        x -= c.stringWidth(num, "Helvetica-Bold", 9.5)
        c.drawString(x, 31, num)
        c.setFont("Helvetica", 9.5)
        c.drawString(x - c.stringWidth(pre, "Helvetica", 9.5), 31, pre)

    def portada(self):
        c = self.c
        self._marco()
        self._logo(M_X + 14, PG_H - 80, 135)
        c.setFillColor(TEAL)
        c.setFont("Helvetica-Bold", 20)
        c.drawString(M_X + 14, PG_H - 170, self.cfg.get("titulo_portada", "Informe Semanal de Gestión"))
        y_p = PG_H - 196
        if self.cfg["proyecto"]:
            c.drawString(M_X + 14, y_p, self.cfg["proyecto"])
            y_p -= 24
        c.setFont("Helvetica", 17)
        c.drawString(M_X + 14, y_p, f"Periodo {self.ini:%d/%m/%Y} – {self.fin:%d/%m/%Y}")
        # patrón de triángulos verdes del formato corporativo
        c.saveState()
        c.setFillColor(VERDE_LOGO)
        c.setFillAlpha(.7)
        fila, y = 0, PG_H - 262
        while y > 140:
            x = M_X + 14 + (12 if fila % 2 else 0)
            while x < PG_W - M_X:
                p = c.beginPath()
                p.moveTo(x - 2.4, y)
                p.lineTo(x + 2.4, y)
                p.lineTo(x, y + 3.6)
                p.close()
                c.drawPath(p, fill=1, stroke=0)
                x += 24
            y -= 21
            fila += 1
        c.restoreState()
        # recuadro con el número de semana
        c.setStrokeColor(TEAL)
        c.setLineWidth(.8)
        c.rect(M_X, 108, ANCHO, 17, fill=0, stroke=1)
        c.setFillColor(TEAL)
        c.rect(M_X, 108, 112, 17, fill=1, stroke=0)
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 9.5)
        c.drawString(M_X + 6, 113.5, "Número de semana")
        c.setFillColor(TEAL)
        c.drawString(M_X + 120, 113.5, str(self.semana))

    def nueva_pagina(self):
        self.c.showPage()
        self.pag += 1
        self._marco()
        return PG_H - 90  # y inicial del contenido

    # ---- bloques de contenido
    def seccion(self, y, numero, titulo):
        self.c.setFillColor(TEAL)
        self.c.setFont("Helvetica-Bold", 11.5)
        self.c.drawString(M_X, y, f"{numero}   {titulo}")
        return y - 8

    def parrafo(self, y, texto, tam=9, color="#222222"):
        estilo = ParagraphStyle("p", fontName="Helvetica", fontSize=tam, leading=tam + 3.2, textColor=colors.HexColor(color), alignment=TA_JUSTIFY)
        p = Paragraph(texto, estilo)
        _, alto = p.wrapOn(self.c, ANCHO, 200)
        p.drawOn(self.c, M_X, y - alto)
        return y - alto - 8

    def aviso(self, y, texto):
        """Recuadro de advertencia (fondo naranjo claro)."""
        estilo = ParagraphStyle("aviso", fontName="Helvetica-Bold", fontSize=8.5, leading=11.5, textColor=colors.HexColor("#8A4B00"))
        p = Paragraph(texto, estilo)
        _, alto = p.wrapOn(self.c, ANCHO - 16, 120)
        caja = alto + 12
        self.c.setFillColor(colors.HexColor("#FFF4E5"))
        self.c.setStrokeColor(colors.HexColor("#FFD59A"))
        self.c.setLineWidth(.8)
        self.c.roundRect(M_X, y - caja, ANCHO, caja, 3, fill=1, stroke=1)
        p.drawOn(self.c, M_X + 8, y - caja + 6)
        return y - caja - 10

    def tabla(self, y, datos, anchos, fuente=8, con_total=True, extra=None, alto_cab=27):
        n = len(datos)
        alturas = [alto_cab] + [16] * (n - 1)
        t = Table(datos, colWidths=anchos, rowHeights=alturas)
        est = [("FONTNAME", (0, 0), (-1, -1), "Helvetica"), ("FONTSIZE", (0, 0), (-1, -1), fuente),
               ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#222222")), ("BACKGROUND", (0, 0), (-1, 0), TEAL),
               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
               ("FONTSIZE", (0, 0), (-1, 0), fuente - .5), ("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
               ("LINEBELOW", (0, 1), (-1, -2), .4, colors.HexColor("#E3E7EA")), ("RIGHTPADDING", (0, 0), (-1, -1), 7),
               ("LEFTPADDING", (0, 0), (-1, -1), 6)]
        if con_total:
            est += [("BACKGROUND", (0, -1), (-1, -1), TEAL), ("TEXTCOLOR", (0, -1), (-1, -1), colors.white),
                    ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold")]
        t.setStyle(TableStyle(est + (extra or [])))
        _, alto = t.wrapOn(self.c, ANCHO, 400)
        t.drawOn(self.c, M_X, y - alto)
        return y - alto - 12

    def ficha(self, y, filas):
        """Lista de magnitudes (etiqueta a la izquierda, valor a la derecha), como en 'Magnitudes acumuladas'."""
        t = Table(filas, colWidths=[ANCHO * .72, ANCHO * .28], rowHeights=17)
        t.setStyle(TableStyle([("FONTNAME", (0, 0), (-1, -1), "Helvetica"), ("FONTSIZE", (0, 0), (-1, -1), 9),
                               ("FONTNAME", (1, 0), (1, -1), "Helvetica-Bold"), ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                               ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#222222")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                               ("LINEBELOW", (0, 0), (-1, -1), .4, colors.HexColor("#E3E7EA")), ("LINEABOVE", (0, 0), (-1, 0), .75, TEAL),
                               ("LINEBELOW", (0, -1), (-1, -1), .75, TEAL)]))
        _, alto = t.wrapOn(self.c, ANCHO, 400)
        t.drawOn(self.c, M_X, y - alto)
        return y - alto - 12

    def grafico(self, y, figura, titulo, alto_rel=.33):
        self.c.setFillColor(colors.HexColor("#222222"))
        self.c.setFont("Helvetica-Bold", 9)
        self.c.drawString(M_X, y - 8, titulo)
        alto = ANCHO * alto_rel
        self.c.drawImage(ImageReader(_grafico_png(figura)), M_X, y - 14 - alto, width=ANCHO, height=alto)
        return y - 14 - alto - 14

    def notas(self, y, textos):
        for t in textos:
            y = self.parrafo(y, t, tam=7.5, color="#5E6C84") + 4
        return y

    def cerrar(self):
        self.c.showPage()
        self.c.save()
        return self.buf.getvalue()


def _nota_cmg(tipo):
    if tipo == "Preliminar":
        return "Los costos marginales son preliminares. Los definitivos se publican el vigésimo día de cada mes respecto del mes anterior."
    return "Los costos marginales corresponden a valores definitivos."


def crear_informe_solar(cfg, semana, tipo, df, ini, fin, ini_mes, budget_mes, generado):
    barra = BARRAS_CMG[cfg["id"]]
    filas, tot = resumen_dias(df, cfg["col"], ini, fin)
    validar_resumen(tot, cfg["titulo"])
    aviso = aviso_cmg(tot, tipo)
    filas_m, tot_m = resumen_dias(df, cfg["col"], ini_mes, fin)
    p = InformePDF(cfg, semana, ini, fin, tipo, 3)
    p.portada()

    # Página 2: generación de la semana y del mes
    y = p.nueva_pagina()
    y = p.seccion(y, "1", "Generación de la semana")
    y = p.parrafo(y, f"Datos de producción diarios del {ini:%d-%m-%Y} al {fin:%d-%m-%Y}. CMG {tipo.lower()} obtenido desde la barra {barra}.")
    if aviso:
        y = p.aviso(y, aviso)
    datos = [["Fecha", "Generación\n[MWh]", "CMG 24h\n[USD/MWh]", "CMG Ponderado\n[USD/MWh]", "Ingresos SPOT\n[USD]"]]
    for f in filas:
        datos.append([dia_corto(f["fecha"]), fmt(f["mwh"], 0) if f["h_energia"] else "–", fmt(f["cmg24"], 1),
                      fmt(ponderado(f), 1) if f["h_cmg"] else "–", fmt(f["ingreso"], 0) if f["h_cmg"] else "–"])
    datos.append(["Total", fmt(tot["mwh"], 0), fmt(tot["cmg24"], 1), fmt(ponderado(tot), 1), fmt(tot["ingreso"], 0) if tot["h_cmg"] else "–"])
    y = p.tabla(y, datos, [ANCHO * w for w in (.16, .20, .20, .22, .22)], fuente=8.5)

    y = p.seccion(y - 6, "2", "Generación del mes")
    y = p.parrafo(y, f"Acumulado de {MESES[fin.month - 1].lower()} de {fin.year} al {fin:%d-%m-%Y} ({len(filas_m)} días; "
                     f"{sum(1 for f in filas_m if f['h_energia'])} con datos).")
    avance = tot_m["mwh"] / budget_mes * 100 if budget_mes else None
    y = p.ficha(y, [["Generación acumulada del mes [MWh]", fmt(tot_m["mwh"], 0)],
                    ["Budget de generación del mes [MWh]", fmt(budget_mes, 0) if budget_mes else "Sin budget"],
                    ["Avance respecto del budget mensual [%]", f"{fmt(avance, 1)} %" if avance is not None else "–"],
                    ["CMG ponderado del mes [USD/MWh]", fmt(ponderado(tot_m), 1) if tot_m["h_cmg"] else "–"],
                    ["Ingresos SPOT del mes [USD]", fmt(tot_m["ingreso"], 0) if tot_m["h_cmg"] else "–"]])

    # Página 3: gráficos de energía vs costo marginal
    y = p.nueva_pagina()
    y = p.seccion(y, "3", "Energía y costo marginal")
    y = p.parrafo(y, "Inyección horaria de la semana junto al costo marginal, y generación diaria del mes con el CMG de 24 horas y el CMG ponderado.")
    y = p.grafico(y, grafico_semana_horas(df, cfg["col"], ini, fin, tipo), f"Semana: inyección horaria y CMG ({ini:%d-%m} al {fin:%d-%m})")
    y = p.grafico(y, grafico_mes_dias(filas_m, tipo), f"Mes: generación diaria y CMG ({MESES[fin.month - 1].lower()})")
    p.notas(y, [_nota_cmg(tipo),
                "CMG 24h: media aritmética de los CMG horarios del día. CMG ponderado: suma(energía x CMG) / suma(energía). "
                "Ingreso SPOT: energía de cada tramo de 15 minutos x CMG de la barra. Los tramos sin valor dentro del periodo publicado por el CEN se consideran 0 USD/MWh.",
                cfg["nota"],
                f"Horas con medida de energía en la semana: {tot['h_energia']} de {tot['h_total']}; con CMG disponible: {tot['h_cmg']}."
                + (" Las horas sin CMG no se valorizan." if tot["h_cmg"] < tot["h_energia"] else ""),
                f"Informe generado el {generado:%d-%m-%Y %H:%M} (hora de Chile)."])
    return p.cerrar(), aviso


def crear_informe_bess(cfg, semana, tipo, df, ini, fin, ini_mes, budget_bess, precios, generado):
    barra = BARRAS_CMG[cfg["id"]]
    filas, tot = resumen_dias_bess(df, ini, fin)
    validar_resumen(tot, cfg["titulo"])
    aviso = aviso_cmg(tot, tipo, bess=True)
    filas_m, tot_m = resumen_dias_bess(df, ini_mes, fin)
    p = InformePDF(cfg, semana, ini, fin, tipo, 3)
    p.portada()

    y = p.nueva_pagina()
    y = p.seccion(y, "1", "Generación de la semana")
    y = p.parrafo(y, f"Inyección diaria del BESS del {ini:%d-%m-%Y} al {fin:%d-%m-%Y}, separada en energía PPA (21:00 a 06:00) y Spot (06:00 a 21:00). "
                     f"CMG {tipo.lower()} obtenido desde la barra {barra}.")
    if aviso:
        y = p.aviso(y, aviso)
    datos = [["Fecha", "PPA\n[MWh]", "Spot\n[MWh]", "Total\n[MWh]", "CMG 24h\n[USD/MWh]", "CMG Spot Pond.\n[USD/MWh]", "Ingreso PPA\n[USD]", "Ingreso Spot\n[USD]"]]
    for f in filas:
        ok = f["h_energia"] > 0
        datos.append([dia_corto(f["fecha"]), fmt(f["ppa"], 1) if ok else "–", fmt(f["spot"], 1) if ok else "–",
                      fmt(f["ppa"] + f["spot"], 1) if ok else "–", fmt(f["cmg24"], 1), fmt(ponderado_spot(f), 1) if f["h_cmg"] else "–",
                      fmt(f["ing_ppa"], 0) if ok else "–", fmt(f["ing_spot"], 0) if f["h_cmg"] else "–"])
    datos.append(["Total", fmt(tot["ppa"], 1), fmt(tot["spot"], 1), fmt(tot["ppa"] + tot["spot"], 1), fmt(tot["cmg24"], 1),
                  fmt(ponderado_spot(tot), 1), fmt(tot["ing_ppa"], 0), fmt(tot["ing_spot"], 0) if tot["h_cmg"] else "–"])
    y = p.tabla(y, datos, [ANCHO * w for w in (.11, .10, .10, .10, .13, .16, .15, .15)], fuente=7.5)

    y = p.seccion(y - 6, "2", "Generación del mes")
    y = p.parrafo(y, f"Acumulado de {MESES[fin.month - 1].lower()} de {fin.year} al {fin:%d-%m-%Y} ({len(filas_m)} días; "
                     f"{sum(1 for f in filas_m if f['h_energia'])} con datos).")
    total_m = tot_m["ppa"] + tot_m["spot"]
    bud = budget_bess.get("gen") if budget_bess else None
    avance = total_m / bud * 100 if bud else None
    y = p.ficha(y, [["Inyección acumulada del mes [MWh]", fmt(total_m, 1)],
                    ["   Energía PPA [MWh]", fmt(tot_m["ppa"], 1)],
                    ["   Energía Spot [MWh]", fmt(tot_m["spot"], 1)],
                    ["Budget de generación del mes [MWh]", fmt(bud, 0) if bud else "Sin budget"],
                    ["Avance respecto del budget mensual [%]", f"{fmt(avance, 1)} %" if avance is not None else "–"],
                    ["Precio PPA del mes [USD/MWh]", fmt(precio_ppa(precios, fin.year, fin.month), 2)],
                    ["Ingresos PPA del mes [USD]", fmt(tot_m["ing_ppa"], 0)],
                    ["Ingresos Spot del mes [USD]", fmt(tot_m["ing_spot"], 0) if tot_m["h_cmg"] else "–"]])

    y = p.nueva_pagina()
    y = p.seccion(y, "3", "Energía y costo marginal")
    y = p.parrafo(y, "Inyección horaria de la semana (PPA y Spot) junto al costo marginal, e inyección diaria del mes con el CMG de 24 horas y el CMG ponderado Spot.")
    y = p.grafico(y, grafico_semana_horas(df, None, ini, fin, tipo, bess=True), f"Semana: inyección horaria PPA / Spot y CMG ({ini:%d-%m} al {fin:%d-%m})")
    y = p.grafico(y, grafico_mes_dias(filas_m, tipo, bess=True), f"Mes: inyección diaria PPA / Spot y CMG ({MESES[fin.month - 1].lower()})")
    p.notas(y, [_nota_cmg(tipo),
                f"PPA: energía inyectada de 21:00 a 06:00, valorizada a {texto_precios_semana(precios or {}, ini, fin)}. "
                f"Spot: de 06:00 a 21:00, valorizada al CMG {tipo.lower()} de la barra {barra}.",
                "CMG 24h: media aritmética de los CMG horarios del día. CMG ponderado Spot: suma(energía Spot x CMG) / suma(energía Spot). "
                "Los tramos sin valor dentro del periodo publicado por el CEN se consideran 0 USD/MWh. " + cfg["nota"],
                f"Horas con medida en la semana: {tot['h_energia']} de {tot['h_total']}. Horas Spot con CMG disponible: {tot['h_cmg']} de {tot['h_spot']}."
                + (" Las horas sin CMG no se valorizan." if tot["h_cmg"] < tot["h_spot"] else ""),
                f"Informe generado el {generado:%d-%m-%Y %H:%M} (hora de Chile)."])
    return p.cerrar(), aviso


def generar_reportes_semana(fin, tipo, precios_t=(), bud_proy=None, bud_bess=None):
    """Informes del periodo que termina en 'fin' (último día completo). Devuelve ({archivo.pdf: bytes}, errores, advertencias_api, avisos_cmg)."""
    ini, fin, ini_mes = periodo_informe(fin)
    semana = int(fin.isocalendar().week)
    desde = min(ini, ini_mes)
    horario, adv = construir_horario(desde.date().isoformat(), fin.date().isoformat(), tipo, tuple(r["id"] for r in REPORTES), precios_t)
    pdfs, errores, avisos = {}, [], []
    for cfg in REPORTES:
        try:
            if cfg.get("kind") == "bess":
                pdf, aviso = crear_informe_bess(cfg, semana, tipo, horario[cfg["id"]], ini, fin, ini_mes, bud_bess, dict(precios_t), ahora())
            else:
                pdf, aviso = crear_informe_solar(cfg, semana, tipo, horario[cfg["id"]], ini, fin, ini_mes, (bud_proy or {}).get(cfg["id"]), ahora())
            pdfs[f"Reporte_Semana{semana}_{cfg['titulo'].replace(' ', '_')}.pdf"] = pdf
            if aviso:
                avisos.append(f"{cfg['titulo']}: {aviso}")
        except ValueError as e:
            errores.append(str(e))
    return pdfs, errores, adv, avisos


# =========================================================
# CURTAILMENT DIARIO DESDE LOS INFORMES DIARIOS (.xlsm / .xlsx)
# =========================================================
# Los informes diarios pesan 40-65 MB, pero el curtailment está en las hojas de cada mes (Ene…Dic), que son pequeñas.
# Se abre el archivo como zip y se lee solo el XML de esas hojas: no se carga el libro completo ni se usa IA.
import re  # noqa: E402
HOJAS_MES = ("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic")
ARCHIVO_CURTAILMENT = RAIZ / "curtailment_diario.csv"  # base opcional en el repositorio (la deja el propio dashboard para descargar)
COLS_CURT = ["Proyecto", "Fecha", "Curtailment_MWh", "Radiacion_kWhm2", "Ppto_Recurso_Mes", "Inversores_MWh"]
# Potencia nominal [MWp] para la generación esperada (recurso × potencia). María Elena y Doña Carmen: hoja «Constantes»; San Pedro: III + VI.
POTENCIA_MWP = {"MARIA ELENA PFV": 72.8, "DOÑA CARMEN": 40.0, "SAN PEDRO III": 33.672 + 23.855}
_NS_XL = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _letras_a_num(letras):
    n = 0
    for ch in letras:
        n = n * 26 + ord(ch) - 64
    return n


def _separa_ref(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref)
    return _letras_a_num(m.group(1)), int(m.group(2))


def _rutas_hojas(z):
    import xml.etree.ElementTree as ET
    rels = {}
    for el in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
        rels[el.get("Id")] = el.get("Target")
    rutas = {}
    for el in ET.fromstring(z.read("xl/workbook.xml")).iter(_NS_XL + "sheet"):
        destino = rels.get(el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"), "")
        rutas[el.get("name")] = "xl/" + destino.lstrip("/").removeprefix("xl/")
    return rutas


def _textos_compartidos(z):
    import xml.etree.ElementTree as ET
    textos = []
    if "xl/sharedStrings.xml" not in z.namelist():
        return textos
    for _, el in ET.iterparse(z.open("xl/sharedStrings.xml"), events=("end",)):
        if el.tag == _NS_XL + "si":
            textos.append("".join(t.text or "" for t in el.iter(_NS_XL + "t")))
            el.clear()
    return textos


def _celdas_hoja(z, ruta, textos):
    import xml.etree.ElementTree as ET
    celdas = {}
    for _, el in ET.iterparse(z.open(ruta), events=("end",)):
        if el.tag == _NS_XL + "c":
            v = el.find(_NS_XL + "v")
            if el.get("t") == "inlineStr":  # texto escrito directamente en la celda (otros programas distintos de Excel)
                celdas[_separa_ref(el.get("r"))] = "".join(t.text or "" for t in el.iter(_NS_XL + "t"))
            elif v is not None and v.text is not None:
                tipo = el.get("t")
                if tipo == "s":
                    celdas[_separa_ref(el.get("r"))] = textos[int(v.text)]
                elif tipo in ("str", "e", "b", "inlineStr"):
                    celdas[_separa_ref(el.get("r"))] = v.text
                else:
                    try:
                        celdas[_separa_ref(el.get("r"))] = float(v.text)
                    except ValueError:
                        pass
            el.clear()
    return celdas


PROYECTOS_INFORME = (("mariaelena", "MARIA ELENA PFV"), ("donacarmen", "DOÑA CARMEN"), ("sanpedro", "SAN PEDRO III"), ("laquinta", "LA QUINTA"),
                     ("laperla", "LA PERLA"), ("lahuerta", "LA HUERTA"), ("chacaico", "CHACAICO"), ("sanclemente", "SANCLEMENTE"),
                     ("trilaleo", "TRILALEO"), ("collanco", "COLLANCO"))


def _proyecto_del_informe(titulo, nombre_archivo):
    """Proyecto al que pertenece el informe diario, por el nombre del archivo y, si no alcanza, por el título de la hoja."""
    for texto in (nombre_archivo, titulo):
        t = re.sub(r"[^a-z]", "", unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode().lower())
        for clave, nombre in PROYECTOS_INFORME:
            if clave in t:
                return nombre
    return None


@st.cache_data(show_spinner=False)
def leer_curtailment_informe(contenido, nombre_archivo=""):
    """Curtailment [MWh], radiación [kWh/m²] y budget de recurso del mes (TMY) por día, desde un informe diario.
    Devuelve (DataFrame[COLS_CURT], proyecto, avisos). Solo cuenta días con dato real: radiación > 0 (un día todavía sin datos aparece con ceros en la plantilla)."""
    avisos = []
    try:
        z = zipfile.ZipFile(io.BytesIO(contenido))
        rutas, textos = _rutas_hojas(z), _textos_compartidos(z)
    except Exception as error:
        return pd.DataFrame(columns=COLS_CURT), None, [f"{nombre_archivo}: no es un libro de Excel válido ({error})."]
    proyecto, filas = None, []
    rutas_min = {k.strip().lower(): v for k, v in rutas.items()}
    for hoja in HOJAS_MES:
        ruta = rutas_min.get(hoja.lower())
        if ruta is None or ruta not in z.namelist():
            continue
        c = _celdas_hoja(z, ruta, textos)
        if proyecto is None:
            proyecto = _proyecto_del_informe(str(c.get((3, 3), "")), nombre_archivo)
        # Encabezado "Curtailments" de la tabla diaria: fila 15-30, columna I en adelante (el resumen superior está en la columna C).
        cab = [(f, col) for (col, f), v in c.items() if isinstance(v, str) and 15 <= f <= 30 and col >= 6 and v.strip().lower().startswith("curtailment") and "esperado" not in v.lower()]
        if not cab:
            continue
        f_cab, col_c = min(cab)
        # Columna «Inversores [MWh]» (pérdidas por inversores fuera de servicio), si el informe la trae.
        inv_h = sorted((col, f) for (col, f), v in c.items() if isinstance(v, str) and 15 <= f <= 30 and col >= 9 and v.strip().lower().startswith(("inversores", "inverters", "losses")))
        col_i = next((col for col, f in inv_h if abs(f - f_cab) <= 2), None)
        # Budget de recurso del mes: celda bajo el encabezado «TMY» (junto a «Ppto» y «Gen Ppto»); su fila cambia según el informe.
        tmy = sorted((f, col) for (col, f), v in c.items() if isinstance(v, str) and v.strip() == "TMY" and f > f_cab)
        ppto_rec = c.get((tmy[0][1], tmy[0][0] + 1)) if tmy else None
        ppto_rec = ppto_rec if isinstance(ppto_rec, float) and ppto_rec > 0 else float("nan")
        for (col, f), v in sorted(c.items(), key=lambda x: x[0][1]):
            if col != 3 or f <= f_cab or not isinstance(v, float) or not 40000 < v < 60000:
                continue
            fecha, valor, rad = pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(v)), c.get((col_c, f)), c.get((4, f))
            if isinstance(rad, float) and rad > 0:
                perd = c.get((col_i, f)) if col_i else None
                filas.append((fecha, valor if isinstance(valor, float) else float("nan"), rad, ppto_rec, perd if isinstance(perd, float) else float("nan")))
    if proyecto is None:
        avisos.append(f"{nombre_archivo}: no se reconoció a qué proyecto corresponde el informe.")
    if not filas:
        avisos.append(f"{nombre_archivo}: no se encontró curtailment diario en las hojas mensuales.")
    df = pd.DataFrame(filas, columns=["Fecha", "Curtailment_MWh", "Radiacion_kWhm2", "Ppto_Recurso_Mes", "Inversores_MWh"])
    df.insert(0, "Proyecto", proyecto)
    return df.drop_duplicates(["Proyecto", "Fecha"], keep="last")[COLS_CURT], proyecto, avisos


def unir_curtailment(*bases):
    """Une tablas de curtailment; si un día está en varias, gana la última."""
    validas = [b for b in bases if b is not None and not b.empty]
    if not validas:
        return pd.DataFrame(columns=COLS_CURT)
    return pd.concat(validas, ignore_index=True).reindex(columns=COLS_CURT).drop_duplicates(["Proyecto", "Fecha"], keep="last").sort_values(["Proyecto", "Fecha"]).reset_index(drop=True)


def cargar_curtailment_repo():
    try:
        if ARCHIVO_CURTAILMENT.exists():
            df = pd.read_csv(ARCHIVO_CURTAILMENT, parse_dates=["Fecha"])
            return df.reindex(columns=COLS_CURT)
    except Exception:
        pass
    return pd.DataFrame(columns=COLS_CURT)


# =========================================================
# INFORME CORPORATIVO SEMANAL (BESS + 3 plantas + 7 PMGD en un solo PDF)
# =========================================================
ORDEN_CORPORATIVO = ["MARIA ELENA BESS", "MARIA ELENA PFV", "SAN PEDRO III", "DOÑA CARMEN"] + PROYECTOS_PMGD
NOMBRES_CORP = {"MARIA ELENA BESS": "BESS María Elena", "MARIA ELENA PFV": "María Elena PFV", "SAN PEDRO III": "San Pedro III",
                "DOÑA CARMEN": "Doña Carmen", "LA QUINTA": "La Quinta", "LA PERLA": "La Perla", "LA HUERTA": "La Huerta",
                "CHACAICO": "Chacaico", "SANCLEMENTE": "San Clemente", "TRILALEO": "Trilaleo", "COLLANCO": "Collanco"}
PLANTAS_FV = ["MARIA ELENA PFV", "SAN PEDRO III", "DOÑA CARMEN"] + PROYECTOS_PMGD
PROYECTOS_FV_Y_PMGD = PLANTAS_FV
VERDE_OK, AMBAR_OK, ROJO_OK = "#1E8E3E", "#B26A00", "#C62828"
C_REAL, C_BUDGET, C_CARGA = "#006072", "#5E6C84", "#F05A28"


def pct(a, b):
    return a / b * 100 if b and pd.notna(b) and b > 0 else None


def color_cumplimiento(p):
    if p is None:
        return "#222222"
    return VERDE_OK if p >= 100 else (AMBAR_OK if p >= 90 else ROJO_OK)


@st.cache_data(ttl=TTL_DATOS, show_spinner=False)
def cargar_diario_pmgd(desde, hasta):
    """Inyección diaria [MWh] de los PMGD entre dos fechas (YYYY-MM-DD). Un día sin medida queda como NaN (no como 0)."""
    desde, hasta = pd.Timestamp(desde).normalize(), pd.Timestamp(hasta).normalize()
    periodos, adv = periodos_de_rango(desde, hasta), []
    dias = pd.date_range(desde, hasta, freq="D")
    brutos = lote(prmte, {(p, c["mpid"], c["canal"]) for n in PROYECTOS_PMGD for c in PROYECTOS[n] for p in periodos})
    columnas = {}
    for n in PROYECTOS_PMGD:
        df, _ = serie_15m(brutos, PROYECTOS[n], periodos, 3, "kWh", n, adv, desde, hasta)
        if df.empty:
            columnas[n] = pd.Series(np.nan, index=dias)
            continue
        s = df.assign(Dia=df["Fecha"].dt.normalize()).groupby("Dia")["kWh"].apply(lambda x: x.abs().sum() / 1000)
        columnas[n] = s.reindex(dias)
    return pd.DataFrame(columnas, index=dias), sorted(set(adv))


def _dia_de(h, col, dias):
    """MWh por día desde una serie horaria en kWh. Un día sin ningún dato queda como NaN."""
    return (h.assign(Dia=h["Fecha"].dt.normalize()).groupby("Dia")[col].sum(min_count=1) / 1000).reindex(dias)


def budget_diario(df_bud, dias, col="Budget_Generacion_MWh"):
    """Budget mensual repartido en partes iguales entre los días de su mes."""
    mapa = {(int(r.Anio), int(r.Mes)): float(getattr(r, col)) for r in df_bud.itertuples()}
    return pd.Series([mapa[(d.year, d.month)] / calendar.monthrange(d.year, d.month)[1] if (d.year, d.month) in mapa else np.nan for d in dias], index=dias)


def metricas(real, bud, ini, fin, ini_mes, fin_mes):
    """Acumulados del mes y de la semana frente al budget prorrateado por día."""
    r_sem, b_sem = real[ini:fin], bud[ini:fin]
    r_mes, b_acum, b_mes = real[ini_mes:fin], bud[ini_mes:fin], bud[ini_mes:fin_mes]
    m = {"real_sem": r_sem.sum(), "bud_sem": b_sem.sum() if b_sem.notna().any() else None,
         "real_mes": r_mes.sum(), "bud_acum": b_acum.sum() if b_acum.notna().any() else None,
         "bud_mes": b_mes.sum() if b_mes.notna().any() else None, "sin_dato": int(r_mes.isna().sum())}
    m["cump_sem"], m["cump_acum"], m["avance"] = pct(m["real_sem"], m["bud_sem"]), pct(m["real_mes"], m["bud_acum"]), pct(m["real_mes"], m["bud_mes"])
    return m


C_REAL_AC, C_BUDGET_AC, C_SEMANA, C_CURT, C_ESPERADA, C_INV = "#A3242F", "#1565C0", "#2E9E3E", "#E8892B", "#7A8288", "#1E8449"


def _png_fijo(fig):
    """PNG sin recorte automático: la imagen conserva exactamente la proporción de la figura."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=220, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf


def _base_mes(ax, n, ini, fin, ini_mes, semana, ylabel="MWh"):
    """Ejes del mes completo, con la semana del reporte resaltada y marcada con un corchete."""
    d0, d1 = max(ini, ini_mes).day, fin.day
    ax.axvspan(d0 - .5, d1 + .5, color=C_SEMANA, alpha=.14, linewidth=0, zorder=0)
    ax.annotate("", xy=(d0 - .5, 1.045), xytext=(d1 + .5, 1.045), xycoords=ax.get_xaxis_transform(), textcoords=ax.get_xaxis_transform(),
                arrowprops=dict(arrowstyle="|-|", color=C_SEMANA, lw=1.2, shrinkA=0, shrinkB=0, mutation_scale=3.5), annotation_clip=False)
    ax.text((d0 + d1) / 2, 1.075, f"Semana del reporte (semana {semana})", transform=ax.get_xaxis_transform(), ha="center", va="bottom",
            fontsize=8, color="#1B6B2A", fontweight="bold")
    ax.set_xlim(.5, n + .5)
    ax.set_xticks(list(range(1, n + 1)))  # todos los días del mes
    ax.set_xlabel("Día del mes", fontsize=8, color="#5E6C84")
    ax.set_ylabel(ylabel, fontsize=8, color="#5E6C84")
    ax.tick_params(labelsize=8, colors="#5E6C84", length=2)
    ax.tick_params(axis="x", labelsize=6.3)
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    for lado in ("left", "bottom"):
        ax.spines[lado].set_color("#DFE1E6")
    ax.grid(axis="y", color="#E3E7EA", linewidth=.6)
    ax.set_axisbelow(True)


def _leyenda_abajo(ax, ncol, ax2=None):
    h, l = ax.get_legend_handles_labels()
    if ax2 is not None:
        h2, l2 = ax2.get_legend_handles_labels()
        h, l = h + h2, l + l2
    ax.legend(h, l, loc="upper center", bbox_to_anchor=(.5, -.2), ncol=ncol, frameon=False, fontsize=8)


def grafico_acumulado(real, bud, ini, fin, ini_mes, fin_mes, semana, curt=None, esperada=None, inv=None, figsize=(7.4, 2.7)):
    """Producción acumulada del mes frente al budget acumulado, día a día."""
    dias = pd.date_range(ini_mes, fin_mes, freq="D")
    x = list(range(1, len(dias) + 1))
    bud_ac = bud.reindex(dias).fillna(0).cumsum()
    r0 = real.reindex(dias).where(dias <= fin)
    ultimo = r0.last_valid_index()  # último día con datos: el real no se extiende más allá
    r = r0.fillna(0).cumsum().where(dias <= (ultimo if ultimo is not None else dias[0] - pd.Timedelta(days=1)))
    ref = ultimo if ultimo is not None else fin
    fig, ax = plt.subplots(figsize=figsize)
    _base_mes(ax, len(x), ini, fin, ini_mes, semana)
    ax.plot(x, bud_ac.to_numpy(), color=C_BUDGET_AC, linewidth=1.8, marker="o", markersize=3.6, markerfacecolor="white", label="Budget acumulado")
    ax.plot(x, r.to_numpy(), color=C_REAL_AC, linewidth=1.8, marker="o", markersize=3.4, label="Real acumulado")
    con_curt = curt is not None and ultimo is not None and curt.reindex(dias).notna().any()
    if con_curt:  # energía que se habría generado sin curtailment
        c_ = curt.reindex(dias).where(dias <= fin)
        pot = (r0.fillna(0) + c_.fillna(0)).cumsum().where(dias <= ultimo)
        ax.plot(x, pot.to_numpy(), color=C_CURT, linewidth=1.7, linestyle=(0, (3, 2)), label="Real + curtailment acumulado")
    con_inv = inv is not None and con_curt and inv.reindex(dias).where(dias <= fin).notna().any()
    if con_inv:  # real + curtailment + pérdidas por inversores
        c2 = curt.reindex(dias).where(dias <= fin)
        tot = (r0.fillna(0) + c2.fillna(0) + inv.reindex(dias).where(dias <= fin).fillna(0)).cumsum().where(dias <= ultimo)
        ax.plot(x, tot.to_numpy(), color=C_INV, linewidth=1.8, linestyle=(0, (1, 1.6)), label="Real + curtailment + inversores")
    con_esp = esperada is not None and esperada.reindex(dias).where(dias <= fin).notna().any()
    if con_esp:  # lo que debería generar según el recurso del día
        e0 = esperada.reindex(dias).where(dias <= fin)
        ult_e = e0.last_valid_index()
        ec = e0.fillna(0).cumsum().where(dias <= ult_e)
        ax.plot(x, ec.to_numpy(), color=C_ESPERADA, linewidth=1.8, label="Generación esperada")
    ax.set_ylim(bottom=0)
    if ultimo is not None:
        ax.annotate(fmt(r.loc[ref], 0), (ref.day, r.loc[ref]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=8, color=C_REAL_AC, fontweight="bold")
        ax.annotate(fmt(bud_ac.loc[ref], 0), (ref.day, bud_ac.loc[ref]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, color=C_BUDGET_AC, fontweight="bold")
    n_leyenda = 2 + bool(con_curt) + bool(con_inv) + bool(con_esp)
    _leyenda_abajo(ax, 3 if n_leyenda > 4 else n_leyenda)
    fig.subplots_adjust(left=.085, right=.985, top=.855, bottom=.30 if n_leyenda > 4 else .25)
    return fig


def grafico_curtailment(curt, ini, fin, ini_mes, fin_mes, semana):
    """Energía perdida por curtailment cada día del mes."""
    dias = pd.date_range(ini_mes, fin_mes, freq="D")
    x = list(range(1, len(dias) + 1))
    c = curt.reindex(dias).where(dias <= fin)
    fig, ax = plt.subplots(figsize=(7.4, 2.7))
    _base_mes(ax, len(x), ini, fin, ini_mes, semana)
    ax.bar(x, c.fillna(0), color=C_CURT, width=.65, label="Energía perdida por curtailment (MWh)", zorder=2)
    ax.set_ylim(bottom=0)
    _leyenda_abajo(ax, 1)
    fig.subplots_adjust(left=.085, right=.985, top=.855, bottom=.25)
    return fig


def grafico_bess_diario(ppa, spot, carga, ini, fin, ini_mes, fin_mes, semana, figsize=(7.4, 2.7)):
    """Inyección diaria del BESS (PPA y Spot apiladas) y su carga como línea, mes completo."""
    dias = pd.date_range(ini_mes, fin_mes, freq="D")
    x = list(range(1, len(dias) + 1))
    p_, s_, c_ = (v.reindex(dias).where(dias <= fin) for v in (ppa, spot, carga))
    fig, ax = plt.subplots(figsize=figsize)
    _base_mes(ax, len(x), ini, fin, ini_mes, semana)
    ax.bar(x, p_.fillna(0), color="#006072", width=.65, label="PPA (MWh)", zorder=2)
    ax.bar(x, s_.fillna(0), bottom=p_.fillna(0), color="#6ED34B", width=.65, label="Spot (MWh)", zorder=2)
    ax.plot(x, c_.to_numpy(), color=C_CARGA, linewidth=1.8, marker="o", markersize=3.4, label="Carga BESS (MWh)", zorder=3)
    ax.set_ylim(bottom=0)
    _leyenda_abajo(ax, 3)
    fig.subplots_adjust(left=.085, right=.985, top=.855, bottom=.25)
    return fig


class InformeCorporativo(InformePDF):
    def pagina_si_falta(self, y, alto):
        return y if y - alto >= 62 else self.nueva_pagina()

    def titulo_proyecto(self, y, numero, nombre):
        self.c.setFillColor(TEAL)
        self.c.setFont("Helvetica-Bold", 14)
        self.c.drawString(M_X, y, f"{numero}   {nombre}")
        self.c.setStrokeColor(VERDE_LOGO)
        self.c.setLineWidth(1.6)
        self.c.line(M_X, y - 6, M_X + 70, y - 6)
        return y - 20

    def figura(self, y, fig, titulo, alto):
        self.c.setFillColor(colors.HexColor("#222222"))
        self.c.setFont("Helvetica-Bold", 9)
        self.c.drawString(M_X, y - 8, titulo)
        self.c.drawImage(ImageReader(_png_fijo(fig)), M_X, y - 12 - alto, width=ANCHO, height=alto)
        return y - 12 - alto - 10


def _etq_semana(semana, ini, fin):
    return f"Semana {semana} ({ini:%d-%m} al {fin:%d-%m})"


def _tabla_periodos(p, y, cab, filas, anchos, col_cumpl):
    """Tabla corta de lectura rápida. Colorea el cumplimiento (verde ≥100 %, ámbar ≥90 %, rojo <90 %)."""
    extra = []
    for i, fila in enumerate(filas, start=1):
        v = fila.get("cumpl")
        if v is not None:
            extra += [("TEXTCOLOR", (col_cumpl, i), (col_cumpl, i), colors.HexColor(color_cumplimiento(v))), ("FONTNAME", (col_cumpl, i), (col_cumpl, i), "Helvetica-Bold")]
    datos = [cab] + [f["celdas"] for f in filas]
    return p.tabla(y, datos, [ANCHO * w for w in anchos], fuente=8.5, con_total=False, extra=extra, alto_cab=30)


def _recurso_periodo(rec, ppto, a_, b_):
    """Recurso real [kWh/m²] y budget prorrateado por día de un periodo. Budget None si falta el del mes."""
    real = rec[a_:b_]
    real = real.sum() if real.notna().any() else None
    bud = 0.0
    for dia in pd.date_range(a_, b_, freq="D"):
        v = ppto.get(dia.to_period("M"))
        if v is None or pd.isna(v):
            return real, None
        bud += v / dia.days_in_month
    return real, bud


def _seccion_pv(p, y, num, n, d, semana, ini, fin, ini_mes, fin_mes, series, budgets, curt=None):
    m, nombre = d["m"], NOMBRES_CORP[n]
    y = p.titulo_proyecto(y, num, nombre)
    if d.get("aviso"):
        y = p.aviso(y, d["aviso"])
    if m["sin_dato"]:
        k = m["sin_dato"]
        y = p.aviso(y, f"{k} {'día' if k == 1 else 'días'} del mes sin medidas en datos del coordinador")
    cab = ["Periodo", "Real\n[MWh]", "Budget\n[MWh]", "Cumplimiento\n[%]"]
    sem = [_etq_semana(semana, ini, fin), fmt(m["real_sem"], 1), fmt(m["bud_sem"], 1), fmt(m["cump_sem"], 1)]
    mes = [f"Mes al {fin:%d-%m}", fmt(m["real_mes"], 1), fmt(m["bud_acum"], 1), fmt(m["cump_acum"], 1)]
    comp = [f"Mes completo ({MESES[fin.month - 1].lower()})", fmt(m["real_mes"], 1), fmt(m["bud_mes"], 1), fmt(m["avance"], 1)]
    anchos = [.38, .17, .17, .28]
    def _suma(serie, a_, b_):
        v = serie[a_:b_]
        return fmt(v.sum(), 1) if v.notna().any() else "–"
    con_curt = curt is not None and curt[ini_mes:fin].notna().any()
    rec, esperada = d.get("rec"), None
    if rec is not None and rec[min(ini, ini_mes):fin].notna().any():
        esperada = rec * d["pot"]
    for activa, titulo, serie in ((con_curt, "Curtailment\n[MWh]", curt), (esperada is not None, "Esperada\n[MWh]", esperada)):
        if activa:
            cab.append(titulo)
            sem.append(_suma(serie, ini, fin))
            mes.append(_suma(serie, ini_mes, fin))
            comp.append("")
    anchos = {4: (.38, .17, .17, .28), 5: (.34, .15, .15, .18, .18), 6: (.28, .12, .12, .16, .16, .16)}[len(cab)]
    filas = [{"celdas": sem, "cumpl": m["cump_sem"]}, {"celdas": mes, "cumpl": m["cump_acum"]}, {"celdas": comp, "cumpl": None}]
    y = _tabla_periodos(p, y, cab, filas, anchos, 3)
    if esperada is not None:  # recurso solar real frente al budget de recurso
        ppto = d.get("rec_ppto") or {}
        r_sem, b_sem = _recurso_periodo(rec, ppto, ini, fin)
        r_mes, b_mes = _recurso_periodo(rec, ppto, ini_mes, fin)
        b_comp = ppto.get(ini_mes.to_period("M"))
        f_ = lambda v: fmt(v, 1) if v is not None and pd.notna(v) else "–"
        p_ = lambda a_, b_: fmt(pct(a_, b_), 1) if pct(a_, b_) is not None else "–"
        filas_r = [{"celdas": [_etq_semana(semana, ini, fin), f_(r_sem), f_(b_sem), p_(r_sem, b_sem)], "cumpl": None},
                   {"celdas": [f"Mes al {fin:%d-%m}", f_(r_mes), f_(b_mes), p_(r_mes, b_mes)], "cumpl": None},
                   {"celdas": [f"Mes completo ({MESES[fin.month - 1].lower()})", f_(r_mes), f_(b_comp), p_(r_mes, b_comp)], "cumpl": None}]
        y = _tabla_periodos(p, y - 8, ["Recurso solar", "Real\n[kWh/m²]", "Budget\n[kWh/m²]", "Real vs budget\n[%]"], filas_r, (.38, .17, .17, .28), 3)
    alto = ANCHO * .33
    y = p.figura(y, grafico_acumulado(series[n], budgets[n], ini, fin, ini_mes, fin_mes, semana, curt if con_curt else None, esperada, d.get("inv")),
                 "Producción acumulada vs budget acumulado", alto)
    return y


def _seccion_bess(p, y, num, d, semana, ini, fin, ini_mes, fin_mes, series, budgets):
    mb = d["m"]
    y = p.titulo_proyecto(y, num, NOMBRES_CORP["MARIA ELENA BESS"])
    if d.get("aviso"):
        y = p.aviso(y, d["aviso"])
    t, pp, sp, ca = mb["total"], mb["ppa"], mb["spot"], mb["carga"]
    mes_c = f"Mes completo ({MESES[fin.month - 1].lower()})"
    cab_p = ["Energía PPA", "Real\n[MWh]", "Budget\n[MWh]", "Cumplimiento\n[%]"]
    filas_p = [{"celdas": [_etq_semana(semana, ini, fin), fmt(pp["real_sem"], 1), fmt(pp["bud_sem"], 1), fmt(pp["cump_sem"], 1)], "cumpl": pp["cump_sem"]},
               {"celdas": [f"Mes al {fin:%d-%m}", fmt(pp["real_mes"], 1), fmt(pp["bud_acum"], 1), fmt(pp["cump_acum"], 1)], "cumpl": pp["cump_acum"]},
               {"celdas": [mes_c, fmt(pp["real_mes"], 1), fmt(pp["bud_mes"], 1), fmt(pp["avance"], 1)], "cumpl": None}]
    y = _tabla_periodos(p, y, cab_p, filas_p, (.38, .17, .17, .28), 3)
    cab = ["Inyección total", "PPA\n[MWh]", "Spot\n[MWh]", "Total\n[MWh]", "Carga\n[MWh]", "Budget\n[MWh]", "Cumplimiento\n[%]"]
    filas = [{"celdas": [_etq_semana(semana, ini, fin), fmt(pp["real_sem"], 1), fmt(sp["real_sem"], 1), fmt(t["real_sem"], 1), fmt(ca["real_sem"], 1),
                         fmt(t["bud_sem"], 1), fmt(t["cump_sem"], 1)], "cumpl": t["cump_sem"]},
             {"celdas": [f"Mes al {fin:%d-%m}", fmt(pp["real_mes"], 1), fmt(sp["real_mes"], 1), fmt(t["real_mes"], 1), fmt(ca["real_mes"], 1),
                         fmt(t["bud_acum"], 1), fmt(t["cump_acum"], 1)], "cumpl": t["cump_acum"]},
             {"celdas": [mes_c, "", "", fmt(t["real_mes"], 1), "", fmt(t["bud_mes"], 1), fmt(t["avance"], 1)], "cumpl": None}]
    y = _tabla_periodos(p, y, cab, filas, (.27, .10, .10, .11, .10, .11, .21), 6)
    alto = ANCHO * .30
    y = p.figura(y, grafico_acumulado(series["MARIA ELENA BESS"], budgets["MARIA ELENA BESS"], ini, fin, ini_mes, fin_mes, semana),
                 "Inyección acumulada vs budget acumulado", alto)
    y = p.figura(y, grafico_bess_diario(d["ppa"], d["spot"], d["carga"], ini, fin, ini_mes, fin_mes, semana), "Inyección diaria PPA / Spot y carga del BESS", alto)
    return y


def _armar_informe_corporativo(total_paginas, semana, tipo, ini, fin, ini_mes, fin_mes, datos, series, budgets, generado):
    cfg = {"planta": "", "proyecto": "", "cabecera": "Informe semanal de generación", "titulo_portada": "Informe semanal de generación"}
    p = InformeCorporativo(cfg, semana, ini, fin, tipo, total_paginas)
    p.portada()
    y = p.nueva_pagina()
    y = _seccion_bess(p, y, 1, datos["MARIA ELENA BESS"], semana, ini, fin, ini_mes, fin_mes, series, budgets)
    for num, n in enumerate(("MARIA ELENA PFV", "SAN PEDRO III", "DOÑA CARMEN"), start=2):
        y = p.pagina_si_falta(y - 14, 305 + (100 if datos[n].get("rec") is not None else 0))
        y = _seccion_pv(p, y, num, n, datos[n], semana, ini, fin, ini_mes, fin_mes, series, budgets, datos[n].get("curt"))
    for num, n in enumerate(PROYECTOS_PMGD, start=5):
        y = p.pagina_si_falta(y - 14, 305)
        y = _seccion_pv(p, y, num, n, datos[n], semana, ini, fin, ini_mes, fin_mes, series, budgets)
    p.notas(y, [f"Informe generado el {generado:%d-%m-%Y %H:%M} (hora de Chile)."])
    return p.cerrar(), p.pag


def _preparar_corporativo(fin, tipo, precios_t, df_bud_proy, df_bud_bess, df_curt=None, ytd=False, mensual=None):
    """Datos comunes del informe corporativo (PDF y PowerPoint). Devuelve (contexto, errores, advertencias_api)."""
    ini, fin, ini_mes = periodo_informe(fin)
    fin_mes = ini_mes + pd.offsets.MonthEnd(0)
    semana = int(fin.isocalendar().week)
    desde = min(ini, ini_mes)
    if ytd:  # PowerPoint: al menos 4 semanas hacia atrás (el YTD sale de los meses cerrados del Excel consolidado + el mes en curso diario)
        desde = min(desde, fin - pd.Timedelta(days=27))
    dias = pd.date_range(desde, fin_mes, freq="D")
    ids = tuple(r["id"] for r in REPORTES)  # mismo pedido que los informes por proyecto: comparte la caché
    horario, adv = construir_horario(desde.date().isoformat(), fin.date().isoformat(), tipo, ids, precios_t)
    pmgd, adv2 = cargar_diario_pmgd(desde.date().isoformat(), fin.date().isoformat())
    adv = sorted(set(adv) | set(adv2))

    series, budgets, datos, avisos = {}, {}, {}, []
    for n in ("MARIA ELENA PFV", "SAN PEDRO III", "DOÑA CARMEN"):
        series[n] = _dia_de(horario[n], COL_PFV_REPORTE if n == "MARIA ELENA PFV" else "Inyección kWh", dias)
    for n in PROYECTOS_PMGD:
        series[n] = pmgd[n].reindex(dias)
    if all(series[n][ini:fin].isna().all() for n in series):
        return None, ["Sin datos de inyección para el periodo."], adv
    for n in PLANTAS_FV:
        budgets[n] = budget_diario(df_bud_proy[df_bud_proy["Proyecto"] == n], dias)
        datos[n] = {"m": metricas(series[n], budgets[n], ini, fin, ini_mes, fin_mes), "curt": None}
        if df_curt is not None and not df_curt.empty:
            sub = df_curt[df_curt["Proyecto"] == n].set_index("Fecha")["Curtailment_MWh"]
            if not sub.empty:
                datos[n]["curt"] = sub[~sub.index.duplicated(keep="last")].reindex(dias)
                s_y = sub[~sub.index.duplicated(keep="last")]
                s_y = s_y[(s_y.index >= pd.Timestamp(fin.year, 1, 1)) & (s_y.index <= fin)].dropna()
                datos[n]["curt_ytd"] = (float(s_y.sum()), int(len(s_y)))
            suj = df_curt[df_curt["Proyecto"] == n].drop_duplicates("Fecha", keep="last").set_index("Fecha")
            if "Radiacion_kWhm2" in suj and suj["Radiacion_kWhm2"].notna().any() and n in POTENCIA_MWP:
                datos[n]["rec"] = suj["Radiacion_kWhm2"].reindex(dias)
                if "Inversores_MWh" in suj and suj["Inversores_MWh"].notna().any():
                    datos[n]["inv"] = suj["Inversores_MWh"].reindex(dias)
                datos[n]["pot"] = POTENCIA_MWP[n]
                pp = suj["Ppto_Recurso_Mes"].dropna()
                datos[n]["rec_ppto"] = pp.groupby(pp.index.to_period("M")).first().to_dict()
    # BESS
    hb = horario["BESS MARIA ELENA"]
    ppa, spot, carga = (_dia_de(hb, c, dias) for c in ("Energía PPA kWh", "Energía Spot kWh", "Carga BESS kWh"))
    total_b = ppa.add(spot, fill_value=0).where(ppa.notna() | spot.notna())
    b_gen, b_ppa = budget_diario(df_bud_bess, dias, "Budget_Generacion_MWh"), budget_diario(df_bud_bess, dias, "Budget_PPA_MWh")
    series["MARIA ELENA BESS"], budgets["MARIA ELENA BESS"] = total_b, b_gen
    m_c = {"real_sem": carga[ini:fin].sum(), "real_mes": carga[ini_mes:fin].sum()}
    m_b = {"ppa": metricas(ppa, b_ppa, ini, fin, ini_mes, fin_mes), "spot": metricas(spot, b_gen - b_ppa, ini, fin, ini_mes, fin_mes),
           "total": metricas(total_b, b_gen, ini, fin, ini_mes, fin_mes), "carga": m_c}
    datos["MARIA ELENA BESS"] = {"m": m_b, "ppa": ppa, "spot": spot, "carga": carga, "b_ppa": b_ppa, "aviso": None}

    ytd_d = {}
    if ytd and mensual is not None:  # YTD = meses cerrados (Excel consolidado + API mensual) + mes en curso (diario)
        meses = list(range(1, ini_mes.month))
        df_p, df_b = mensual

        def previo(df, col, proy=None):
            s = df if proy is None else df[df["Proyecto"] == proy]
            s = s[(s["Anio"] == fin.year) & (s["Mes"].isin(meses))].drop_duplicates("Mes", keep="last")
            return float(s[col].sum()) if len(s) == len(meses) and s[col].notna().all() else None

        def bud_prev(df, col="Budget_Generacion_MWh"):
            s = df[(df["Anio"] == fin.year) & (df["Mes"].isin(meses))]
            return float(s[col].sum()) if len(s) == len(meses) else None

        for n in PLANTAS_FV:
            ytd_d[n] = {"real": previo(df_p, "Generacion_MWh", n), "bud": bud_prev(df_bud_proy[df_bud_proy["Proyecto"] == n])}
        ytd_d["MARIA ELENA BESS"] = {"ppa": previo(df_b, "Energia_PPA_MWh"), "spot": previo(df_b, "Energia_Spot_MWh"), "tot": previo(df_b, "Energia_Total_MWh"),
                                     "b_tot": bud_prev(df_bud_bess), "b_ppa": bud_prev(df_bud_bess, "Budget_PPA_MWh")}
    ctx = {"ini": ini, "fin": fin, "ini_mes": ini_mes, "fin_mes": fin_mes, "semana": semana, "dias": dias, "series": series, "budgets": budgets, "datos": datos, "ytd": ytd_d}
    return ctx, [], adv


def generar_informe_corporativo(fin, tipo, precios_t, df_bud_proy, df_bud_bess, df_curt=None):
    """Un solo PDF con BESS, 3 plantas y 7 PMGD, cada proyecto en su sección. Devuelve (pdf, errores, advertencias_api, avisos_cmg)."""
    ctx, err, adv = _preparar_corporativo(fin, tipo, precios_t, df_bud_proy, df_bud_bess, df_curt)
    if ctx is None:
        return None, err, adv, []
    args = (ctx["semana"], tipo, ctx["ini"], ctx["fin"], ctx["ini_mes"], ctx["fin_mes"], ctx["datos"], ctx["series"], ctx["budgets"], ahora())
    pdf, paginas = _armar_informe_corporativo(9, *args)
    if paginas != 9:  # el pie dice "Página X de N": se recompone con el total real
        pdf, _ = _armar_informe_corporativo(paginas, *args)
    return pdf, [], adv, []


# =========================================================
# POWERPOINT CORPORATIVO SEMANAL
# =========================================================
# Una diapositiva por proyecto sobre la plantilla corporativa de Atlantica (4:3, Gadugi). Las tablas son nativas (se pueden editar),
# los gráficos van como imagen y cada diapositiva trae un cuadro de comentarios para completar en PowerPoint.
# Necesita plantilla_atlantica.pptx en la raíz del repositorio y python-pptx en requirements.txt.
PLANTILLA_PPT = RAIZ / "plantilla_atlantica.pptx"
try:
    import copy  # noqa: E402
    from pptx import Presentation  # noqa: E402
    from pptx.dml.color import RGBColor  # noqa: E402
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN  # noqa: E402
    from pptx.oxml.ns import qn  # noqa: E402
    from pptx.opc.packuri import PackURI  # noqa: E402
    from pptx.util import Emu, Inches, Pt  # noqa: E402
    PPTX_OK = True
except Exception:  # sin python-pptx el resto del dashboard sigue funcionando
    PPTX_OK = False

P_TEAL, P_TINTA, P_GRIS, P_BANDA, P_SEMANA, P_ZEBRA, P_BORDE = "004F5F", "1F2A30", "637076", "1DA88A", "2E9E3E", "EEF5F4", "9DB7BD"
P_FONT = "Gadugi"
P_OK, P_AMBAR, P_ROJO = "2E7D32", "B26A00", "C62828"


def _ppt_color(h):
    return RGBColor.from_string(h.lstrip("#").upper())


def _ppt_escribir(frame, parrafos, alinear=None):
    """parrafos: lista de (texto, tamaño, negrita, color). Todo en Gadugi."""
    frame.word_wrap = True
    for i, (texto, tam, neg, col) in enumerate(parrafos):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        if alinear is not None:
            p.alignment = alinear
        r = p.add_run()
        r.text = texto
        r.font.name, r.font.size, r.font.bold = P_FONT, Pt(tam), neg
        r.font.color.rgb = _ppt_color(col)


def _ppt_reemplazar(frame, texto, blanco=False):
    """Cambia el texto de una forma de la plantilla conservando su formato."""
    p0 = frame.paragraphs[0]
    r0 = p0.runs[0] if p0.runs else None
    nombre, tam, neg, cur = (r0.font.name, r0.font.size, r0.font.bold, r0.font.italic) if r0 else (P_FONT, None, None, None)
    try:
        col = r0.font.color.rgb if r0 else None
    except Exception:
        col = None
    for p in list(frame.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    r = p0.add_run()
    r.text = texto
    r.font.name = nombre or P_FONT
    if tam is not None:
        r.font.size = tam
    if neg is not None:
        r.font.bold = neg
    if cur is not None:
        r.font.italic = cur
    if blanco:
        r.font.color.rgb = _ppt_color("FFFFFF")
    elif col is not None:
        r.font.color.rgb = col
    return p0


def _ppt_abrir():
    """Abre la plantilla, deja portada y cierre, y guarda una copia de la diapositiva de contenido para repetirla."""
    prs = Presentation(str(PLANTILLA_PPT))
    origen = prs.slides[2]
    copia = (origen.slide_layout, [copy.deepcopy(s.element) for s in origen.shapes])
    ids = list(prs.slides._sldIdLst)
    for i in range(len(ids) - 2, 0, -1):  # fuera las diapositivas de ejemplo (todas menos la primera y la última)
        prs.part.drop_rel(ids[i].get(qn("r:id")))
        prs.slides._sldIdLst.remove(ids[i])
    for k, sl in enumerate(prs.slides):  # nombres propios para portada y cierre: evita choques con las diapositivas nuevas
        sl.part.partname = PackURI(f"/ppt/slides/slide{900 + k}.xml")
    return prs, copia


def _ppt_nueva(prs, copia, titulo, nota=""):
    layout, formas = copia
    sl = prs.slides.add_slide(layout)
    for sp in list(sl.shapes):
        sp.element.getparent().remove(sp.element)
    for el in formas:
        sl.shapes._spTree.append(copy.deepcopy(el))
    lista = prs.slides._sldIdLst  # antes de la contraportada
    nuevo, cierre = list(lista)[-1], list(lista)[-2]
    lista.remove(nuevo)
    lista.insert(list(lista).index(cierre), nuevo)
    for sh in list(sl.shapes):
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if t.startswith("Title (All Slides"):
            _ppt_reemplazar(sh.text_frame, titulo)
        elif t.startswith("Titles in English") or t.startswith("•"):
            sh.element.getparent().remove(sh.element)
        elif t == "Footnote example":
            if nota:
                p = _ppt_reemplazar(sh.text_frame, nota)
                ppr = p._p.get_or_add_pPr()  # sin numeración "(1)": es un aviso, no una nota
                for h in list(ppr):
                    if h.tag in (qn("a:buAutoNum"), qn("a:buChar"), qn("a:buNone")):
                        ppr.remove(h)
                ppr.set("marL", "0")
                ppr.set("indent", "0")
                ppr.append(ppr.makeelement(qn("a:buNone"), {}))
            else:
                sh.element.getparent().remove(sh.element)
    return sl


def _ppt_tramos(fin, n=4):
    """Las últimas n semanas (tramos de 7 días) que terminan en el último día del informe; pueden cruzar de mes."""
    return [(fin - pd.Timedelta(days=7 * k + 6), fin - pd.Timedelta(days=7 * k)) for k in range(n - 1, -1, -1)]


def _ppt_suma(serie, a, b):
    if serie is None:
        return None
    v = serie[a:b]
    return float(v.sum()) if v.notna().any() else None


def _ppt_pct(a, b):
    return None if a is None or b is None else pct(a, b)


def _ppt_suma2(a, b):
    return None if a is None or b is None else a + b


def _ppt_tabla(slide, x, y, tramos, extra, filas, ancho=5.6):
    """Tabla por semanas + columnas de acumulados (extra: encabezados). filas: (etiqueta, valores_texto, porcentajes o None, colorear)."""
    n, k = len(tramos), len(extra)
    w_lab, w_ex = 1.7, .66
    w_tr = (ancho - w_lab - w_ex * k) / n
    anchos = [w_lab] + [w_tr] * n + [w_ex] * k
    alto_fila = .25
    gf = slide.shapes.add_table(2 + len(filas), n + k + 1, Inches(x), Inches(y), Inches(sum(anchos)), Inches(.64 + alto_fila * len(filas)))
    tbl = gf.table
    for atrib in ("firstRow", "bandRow"):
        gf._element.graphic.graphicData.tbl.tblPr.set(atrib, "0")
    for i, w in enumerate(anchos):
        tbl.columns[i].width = Inches(w)
    tbl.rows[0].height, tbl.rows[1].height = Inches(.22), Inches(.42)
    for i in range(len(filas)):
        tbl.rows[2 + i].height = Inches(alto_fila)

    def celda(r, c, texto, tam=9, neg=False, col=P_TINTA, fondo=None, alinear=PP_ALIGN.CENTER):
        ce = tbl.cell(r, c)
        ce.margin_left = ce.margin_right = Inches(.03)
        ce.margin_top = ce.margin_bottom = Inches(.01)
        ce.vertical_anchor = MSO_ANCHOR.MIDDLE
        if fondo:
            ce.fill.solid()
            ce.fill.fore_color.rgb = _ppt_color(fondo)
        else:
            ce.fill.background()
        _ppt_escribir(ce.text_frame, [(linea, tam, neg, col) for linea in str(texto).split("\n")], alinear)
        return ce

    celda(0, 0, "")
    for c in range(1, n + 1):
        celda(0, c, "Últimas 4 semanas" if c == 1 else "", 9, False, "FFFFFF", P_BANDA)
    tbl.cell(0, 1).merge(tbl.cell(0, n))
    for c in range(n + 1, n + k + 1):
        celda(0, c, "")
    celda(1, 0, "MWh / %", 9, True, "FFFFFF", P_TEAL, PP_ALIGN.LEFT)
    for c, (a, b) in enumerate(tramos, start=1):
        celda(1, c, f"{a:%d-%m}\nal {b:%d-%m}", 8, True, "FFFFFF", P_SEMANA if c == n else P_TEAL)  # el último tramo es la semana del informe
    for c, t in enumerate(extra, start=n + 1):
        celda(1, c, t, 8, True, "FFFFFF", P_TEAL)
    for i, (etq, vals, pcts, colorear) in enumerate(filas):
        fondo = P_ZEBRA if i % 2 else "FFFFFF"
        celda(2 + i, 0, etq, 9, False, P_TINTA, fondo, PP_ALIGN.LEFT)
        for c, v in enumerate(vals, start=1):
            col = P_TINTA
            if colorear and pcts[c - 1] is not None:
                col = P_OK if pcts[c - 1] >= 100 else (P_AMBAR if pcts[c - 1] >= 90 else P_ROJO)
            celda(2 + i, c, v, 9, c > n, col, fondo)
    return slide


def _ppt_comentarios(slide, x, y, w, h):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.line.color.rgb = _ppt_color(P_BORDE)
    tb.line.width = Pt(.75)
    tf = tb.text_frame
    tf.auto_size = MSO_AUTO_SIZE.NONE  # conserva el alto del cuadro aunque tenga poco texto
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(.08)
    _ppt_escribir(tf, [("Comentarios", 11, True, P_TEAL), ("[pendiente: agregar comentarios]", 10, False, P_GRIS)])
    return tb


def _ppt_imagen(slide, fig, x, y, w):
    slide.shapes.add_picture(_png_fijo(fig), Inches(x), Inches(y), width=Inches(w))


def _ppt_proyecto(prs, copia, n, ctx):
    ini, fin, ini_mes, fin_mes, semana = (ctx[k] for k in ("ini", "fin", "ini_mes", "fin_mes", "semana"))
    series, budgets, d = ctx["series"], ctx["budgets"], ctx["datos"][n]
    es_bess = n == "MARIA ELENA BESS"
    tramos = _ppt_tramos(fin)
    yt = ctx["ytd"].get(n, {})
    sin = int(series[n][tramos[0][0]:fin].isna().sum())
    notas = [f"{sin} {'día' if sin == 1 else 'días'} de las últimas 4 semanas sin medidas en datos del coordinador"] if sin else []
    sl_titulo = f"{NOMBRES_CORP[n]} semanal"
    mes = MESES_CORTOS[fin.month - 1]
    extra = (f"{mes}\nacum.", "YTD")
    fmt1 = lambda v: fmt(v, 1)  # noqa: E731
    fmtp = lambda v: f"{fmt(v, 1)}%" if v is not None else "–"  # noqa: E731

    def con_previo(previo, mtd):  # YTD = meses cerrados + mes en curso
        return None if previo is None else previo + (mtd or 0.0)

    def real(serie, previo=None, con_ytd=True):  # 4 semanas + acumulado del mes + YTD
        mtd = _ppt_suma(serie, ini_mes, fin)
        return [_ppt_suma(serie, a, b) for a, b in tramos] + [mtd, con_previo(previo, mtd) if con_ytd else None]

    def bud(serie, previo=None):  # el mes se compara con el budget del mes completo; el YTD, con el budget hasta el último día del informe
        return [_ppt_suma(serie, a, b) for a, b in tramos] + [_ppt_suma(serie, ini_mes, fin_mes), con_previo(previo, _ppt_suma(serie, ini_mes, fin))]

    filas = []
    if es_bess:
        ppa, spot, tot = d["ppa"], d["spot"], series[n]
        b_ppa, b_gen = d["b_ppa"], budgets[n]
        r_ppa, r_spot, r_tot = real(ppa, yt.get("ppa")), real(spot, yt.get("spot")), real(tot, yt.get("tot"))
        bp, bg = bud(b_ppa, yt.get("b_ppa")), bud(b_gen, yt.get("b_tot"))
        pp = [_ppt_pct(a, b) for a, b in zip(r_ppa, bp)]
        pt = [_ppt_pct(a, b) for a, b in zip(r_tot, bg)]
        filas = [("Energía PPA [MWh]", [fmt1(v) for v in r_ppa], None, False),
                 ("Energía Spot [MWh]", [fmt1(v) for v in r_spot], None, False),
                 ("Total inyectado [MWh]", [fmt1(v) for v in r_tot], None, False),
                 ("Budget PPA [MWh]", [fmt1(v) for v in bp], None, False),
                 ("PPA v/s Budget PPA", [fmtp(v) for v in pp], pp, True),
                 ("Budget total [MWh]", [fmt1(v) for v in bg], None, False),
                 ("Total v/s Budget total", [fmtp(v) for v in pt], pt, True)]
    else:
        serie, curt = series[n], d.get("curt")
        con_curt = curt is not None and curt[tramos[0][0]:fin].notna().any()
        r, b = real(serie, yt.get("real")), bud(budgets[n], yt.get("bud"))
        filas.append(("Generación real [MWh]", [fmt1(v) for v in r], None, False))
        if con_curt:
            c_ytd, n_ytd = d.get("curt_ytd", (None, 0))
            c = real(curt, con_ytd=False)
            c[-1] = c_ytd
            filas.append(("Curtailment [MWh]", [fmt1(v) for v in c], None, False))
            falta = (fin - pd.Timestamp(fin.year, 1, 1)).days + 1 - n_ytd
            if falta:
                notas.append(f"Curtailment YTD: {falta} {'día' if falta == 1 else 'días'} sin informe diario cargado")
        filas.append(("Budget [MWh]", [fmt1(v) for v in b], None, False))
        p1 = [_ppt_pct(a, bb) for a, bb in zip(r, b)]
        filas.append(("Real v/s Budget", [fmtp(v) for v in p1], p1, True))
        if con_curt:
            p2 = [_ppt_pct(_ppt_suma2(a, cc), bb) for a, cc, bb in zip(r, c, b)]
            filas.append(("Real + Curt. v/s Budget", [fmtp(v) for v in p2], p2, True))
    alto_tabla = .64 + .25 * len(filas)
    sl = _ppt_nueva(prs, copia, sl_titulo, " · ".join(notas))
    tb = sl.shapes.add_textbox(Inches(.5), Inches(1.2), Inches(9), Inches(.3))
    tb.text_frame.margin_left = tb.text_frame.margin_top = tb.text_frame.margin_bottom = 0
    _ppt_escribir(tb.text_frame, [(f"Periodo del informe: {ini:%d-%m-%Y} al {fin:%d-%m-%Y} · Semana {semana}", 11, False, P_GRIS)])
    _ppt_tabla(sl, .5, 1.6, tramos, extra, filas)
    _ppt_comentarios(sl, 6.25, 1.6, 3.25, max(alto_tabla, 1.95))

    if es_bess:
        y0 = 1.6 + max(alto_tabla, 1.95) + .12
        fig = grafico_acumulado(series[n], budgets[n], ini, fin, ini_mes, fin_mes, semana, figsize=(9.0, 7.0 - y0))
    else:
        y0 = 3.68
        fig = grafico_acumulado(series[n], budgets[n], ini, fin, ini_mes, fin_mes, semana, curt if con_curt else None, figsize=(9.0, 3.3))
    _ppt_imagen(sl, fig, .5, y0, 9.0)


def _armar_ppt_corporativo(ctx):
    prs, copia = _ppt_abrir()
    ini, fin, semana = ctx["ini"], ctx["fin"], ctx["semana"]
    portada = prs.slides[0]
    for sh in portada.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t.startswith("Power Point Corporate"):
                _ppt_reemplazar(sh.text_frame, "Informe semanal de generación", blanco=True)
            elif t == "November 2023":
                _ppt_reemplazar(sh.text_frame, f"Periodo {ini:%d-%m-%Y} al {fin:%d-%m-%Y} · Semana {semana}", blanco=True)
    for n in ORDEN_CORPORATIVO:
        _ppt_proyecto(prs, copia, n, ctx)
    cp = prs.core_properties  # sin autor ni datos de quien lo generó
    cp.author = cp.last_modified_by = cp.comments = cp.keywords = cp.category = cp.subject = ""
    cp.title = "Informe semanal de generación"
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def generar_ppt_corporativo(fin, tipo, precios_t, df_bud_proy, df_bud_bess, df_curt=None, mensual=None):
    """Un solo PowerPoint con BESS, 3 plantas y 7 PMGD (una diapositiva por proyecto). Devuelve (pptx, errores, advertencias_api, avisos)."""
    if not PPTX_OK:
        return None, ["Falta la librería python-pptx: agrégala a requirements.txt."], [], []
    if not PLANTILLA_PPT.exists():
        return None, [f"Falta {PLANTILLA_PPT.name} en la raíz del repositorio (junto a app.py)."], [], []
    ctx, err, adv = _preparar_corporativo(fin, tipo, precios_t, df_bud_proy, df_bud_bess, df_curt, ytd=True, mensual=mensual)
    if ctx is None:
        return None, err, adv, []
    return _armar_ppt_corporativo(ctx), [], adv, []


# =========================================================
# CARGA DE DATOS Y UNIONES
# =========================================================
try:
    df_bud_bess, df_con_bess, df_bud_proy, df_con_proy, PRECIOS_PPA, HOJA_PPA_OK = cargar_excel(ARCHIVO_EXCEL.stat().st_mtime if ARCHIVO_EXCEL.exists() else 0)
except Exception as error:
    st.error("No fue posible validar budgets.xlsx.")
    st.info(str(error))
    st.stop()

print("[INICIO] budgets.xlsx leído", flush=True)
PRECIOS_T = tuple(sorted(PRECIOS_PPA.items()))  # hashable: invalida la caché si cambia algún precio
existentes_p = {(r.Proyecto, f"{r.Anio:04d}{r.Mes:02d}") for r in df_con_proy.itertuples()}
pend_proy = tuple((p, per) for p in PROYECTOS for per in PERIODOS_ANIO if (p, per) not in existentes_p)
existentes_b = {f"{r.Anio:04d}{r.Mes:02d}" for r in df_con_bess.itertuples()}
pend_bess = tuple(per for per in PERIODOS_ANIO if per not in existentes_b)

# Actualización programada: un GitHub Action abre la app con ?actualizar=<TOKEN_ACTUALIZACION> a las 8:00 y 12:00 (hora de Chile).
# Con el token correcto se vacía la caché antes de cargar los datos, una sola vez por sesión.
try:
    _token = str(st.secrets.get("TOKEN_ACTUALIZACION", ""))
except Exception:
    _token = ""
if _token and st.query_params.get("actualizar") == _token and not st.session_state.get("actualizado_por_token"):
    with ALM["lock"]:
        ALM["datos"].clear()
    st.cache_data.clear()
    st.session_state.actualizado_por_token = True

_t0 = time.time()
print(f"[CARGA] consultando API: {len(pend_proy)} pares proyecto-mes y {len(pend_bess)} meses de BESS pendientes", flush=True)
with st.spinner("Consultando datos a las API del Coordinador…"):
    api_proy, api_bess, api_bess_diario, adv_mensual = cargar_mensuales_api(pend_proy, pend_bess, PRECIOS_T)
    print(f"[CARGA] mensuales listos en {time.time() - _t0:.0f} s", flush=True)
    df_carrusel, adv_carrusel = cargar_diarios_carrusel(tuple(PERIODOS_CARRUSEL), CARRUSEL_INI.isoformat(), CARRUSEL_FIN.isoformat())
    print(f"[CARGA] carrusel listo en {time.time() - _t0:.0f} s", flush=True)


def unir(excel, api, claves):
    """El Excel consolidado tiene prioridad sobre la API si un mes existe en ambos."""
    df = pd.concat([excel] + ([api] if not api.empty else []), ignore_index=True)
    df["_p"] = df["Fuente"].map({"API": 1, "Excel consolidado": 2}).fillna(2)
    return df.sort_values("_p").drop_duplicates(claves, keep="last").drop(columns="_p").sort_values(claves)


df_proy = unir(df_con_proy, api_proy, ["Anio", "Mes", "Proyecto"])
df_bess = unir(df_con_bess, api_bess, ["Anio", "Mes"])


def validar_precios_ppa():
    """Avisa si falta la hoja o un mes en Precios_PPA, o si el Excel consolidado no calza con el precio del mes."""
    adv = []
    if not HOJA_PPA_OK:
        return [f"No se encontró la hoja Precios_PPA en budgets.xlsx: se usa USD {fmt(PRECIO_PPA, 2)}/MWh en todos los meses."]
    faltan = [periodo_a_texto(per) for per in PERIODOS_ANIO if (int(per[:4]), int(per[4:6])) not in PRECIOS_PPA]
    if faltan:
        adv.append(f"Precios_PPA no tiene precio para {', '.join(faltan)}: se usa USD {fmt(PRECIO_PPA, 2)}/MWh.")
    for r in df_con_bess.itertuples():
        esperado = PRECIOS_PPA.get((r.Anio, r.Mes))
        if not esperado or r.Energia_PPA_MWh <= 0:
            continue
        implicito = r.Ingreso_PPA_USD / r.Energia_PPA_MWh
        if abs(implicito / esperado - 1) <= 0.02:
            continue
        cruzado = r.Ingreso_Spot_USD / r.Energia_PPA_MWh
        if abs(cruzado / esperado - 1) <= 0.02:
            adv.append(f"Consolidado BESS {MESES[r.Mes - 1]} {r.Anio}: Ingreso_PPA_USD e Ingreso_Spot_USD parecen estar intercambiados en budgets.xlsx "
                       f"(Ingreso_Spot ÷ Energía_PPA da {fmt(cruzado, 2)} USD/MWh, igual al precio PPA del mes).")
        else:
            adv.append(f"Consolidado BESS {MESES[r.Mes - 1]} {r.Anio}: Ingreso_PPA ÷ Energía_PPA da {fmt(implicito, 2)} USD/MWh y el precio PPA del mes es {fmt(esperado, 2)}.")
    return adv


advertencias = sorted(set(adv_mensual + adv_carrusel + validar_precios_ppa()))
st.session_state.setdefault("carga_ts", time.time())

# =========================================================
# SIDEBAR
# =========================================================
st.sidebar.header("Filtros")
anio = st.sidebar.selectbox("Año operacional", [ANIO_OPERACIONAL], index=0)
st.sidebar.divider()
st.sidebar.subheader("Datos")
ultima = ALM["ultima"]
st.sidebar.caption("Última consulta a las API: " + (pd.Timestamp(ultima, unit="s", tz="UTC").tz_convert(TZ).strftime("%d-%m-%Y %H:%M") if ultima else "–"))
if st.sidebar.button("Actualizar datos ahora", width="stretch", icon=":material/refresh:",
                     help="Vuelve a consultar las API del Coordinador. Puede tardar unos segundos."):
    with ALM["lock"]:
        ALM["datos"].clear()
    st.cache_data.clear()
    st.session_state.carga_ts = time.time()
    st.session_state.pop("prmte_archivo", None)
    st.session_state.pop("reportes", None)
    st.rerun()
st.sidebar.caption("Los meses cerrados vienen de budgets.xlsx. Las API se consultan en paralelo y se guardan en caché "
                   f"(se refrescan solas cada {TTL_DATOS // 3600} horas).")

# =========================================================
# ENCABEZADO Y RESUMEN
# =========================================================
col_t, col_e = st.columns([3.4, 1.2], vertical_alignment="center")
with col_t:
    st.title("Dashboard de operación")
    st.caption(f"BESS María Elena y portafolio de generación · Período {ANIO_OPERACIONAL}-01 a {FECHA_FIN}")
with col_e:
    if advertencias:
        st.markdown(f'<div class="chip aviso">⚠ {len(advertencias)} advertencias de datos</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="chip">● Datos completos</div>', unsafe_allow_html=True)
if advertencias:
    with st.expander("Detalle de advertencias"):
        st.warning("Algunas consultas no estuvieron disponibles. Los meses consolidados del Excel no se ven afectados.")
        for a in advertencias:
            st.markdown(f"- {a}")

bess_anio = df_bess[df_bess["Anio"] == anio].copy()
proy_anio = df_proy[df_proy["Anio"] == anio].copy()
bud_proy_anio = df_bud_proy[df_bud_proy["Anio"] == anio].copy()
bud_bess_anio = df_bud_bess[df_bud_bess["Anio"] == anio].copy()

gen_mes = proy_anio.groupby("Mes")["Generacion_MWh"].sum()
bud_mes = bud_proy_anio.groupby("Mes")["Budget_Generacion_MWh"].sum()
ultimo_mes_gen = int(gen_mes[gen_mes > 0].index.max()) if (gen_mes > 0).any() else 0
# Los indicadores comparan contra budget solo hasta el último mes cerrado (el del Excel), no contra un mes a medias
cierre_p = int(df_con_proy[df_con_proy["Anio"] == anio]["Mes"].max()) if (df_con_proy["Anio"] == anio).any() else 0
cierre_b = int(df_con_bess[df_con_bess["Anio"] == anio]["Mes"].max()) if (df_con_bess["Anio"] == anio).any() else 0
k1, k2, k3, k4 = st.columns(4)
if cierre_p:
    g_ac = gen_mes[gen_mes.index <= cierre_p].sum()
    b_ac = bud_mes[bud_mes.index <= cierre_p].sum()
    k1.metric(f"Generación (acum. a {MESES_CORTOS[cierre_p - 1]})", f"{fmt(g_ac)} MWh", f"{fmt_signo((g_ac / b_ac - 1) * 100 if b_ac else 0)} % vs budget")
if cierre_b:
    cerr_b = bess_anio[bess_anio["Mes"] <= cierre_b]
    bb_ac = bud_bess_anio[bud_bess_anio["Mes"] <= cierre_b]["Budget_Generacion_MWh"].sum()
    be_ac = cerr_b["Energia_Total_MWh"].sum()
    k2.metric(f"Inyección BESS (acum. a {MESES_CORTOS[cierre_b - 1]})", f"{fmt(be_ac)} MWh", f"{fmt_signo((be_ac / bb_ac - 1) * 100 if bb_ac else 0)} % vs budget")
    k3.metric(f"Ingreso BESS (acum. a {MESES_CORTOS[cierre_b - 1]})", f"USD {fmt(cerr_b['Ingreso_Total_USD'].sum(), 0)}")
k4.metric("Mes en curso", MESES[HOY.month - 1] if HOY.year == anio else "–", f"PPA {fmt(precio_ppa(PRECIOS_PPA, HOY.year, HOY.month), 2)} USD/MWh", delta_color="off")


# =========================================================
# GRAFICOS (plotly)
# =========================================================
def estilo(fig, alto, leyenda_abajo=False, leyenda=True):
    fig.update_layout(
        height=alto, paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF", font=dict(family=FUENTE_WEB, color=COLOR_TEXTO),
        title=dict(font=dict(size=16, color=COLOR_TEXTO), x=.01, xanchor="left"), hovermode="x unified", showlegend=leyenda,
        separators=",.", margin=dict(l=65, r=30, t=70, b=110 if leyenda_abajo else 55),
        legend=(dict(orientation="h", yanchor="top", y=-.2, xanchor="center", x=.5) if leyenda_abajo
                else dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0)))
    fig.update_xaxes(showgrid=False, showline=True, linecolor=COLOR_BORDE, tickfont=dict(color=COLOR_TEXTO_2))
    fig.update_yaxes(showgrid=True, gridcolor=COLOR_REJILLA, zeroline=True, zerolinecolor=COLOR_BORDE, tickfont=dict(color=COLOR_TEXTO_2))
    return fig


def mostrar(fig, clave):
    st.plotly_chart(fig, width="stretch", key=clave, config={"displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d"]})


# =========================================================
# PESTAÑAS
# =========================================================
tab_car, tab_bess, tab_port, tab_rep = st.tabs(["Monitoreo diario", "BESS María Elena", "Portafolio", "Reportes y descargas"])

# ---------------- Monitoreo diario ----------------
with tab_car:
    st.caption(f"Rotación automática cada {SEGUNDOS_ROTACION_GRAFICOS} segundos · últimos {DIAS_CARRUSEL} días "
               f"({CARRUSEL_INI:%d-%m-%Y} al {CARRUSEL_FIN:%d-%m-%Y}) · Fuente: API")
    for llave, valor in {"car_i": 0, "car_pausa": False, "car_init": False, "car_manual": False}.items():
        st.session_state.setdefault(llave, valor)
    disponibles = [p for p in ORDEN_CARRUSEL if p in set(df_carrusel["Proyecto"])]

    def car_mover(paso):
        if disponibles:
            st.session_state.car_i = (st.session_state.car_i + paso) % len(disponibles)
            st.session_state.car_manual = True

    def car_pausa():
        st.session_state.car_pausa = not st.session_state.car_pausa
        st.session_state.car_manual = True

    def car_elegir():
        sel = st.session_state.car_sel
        if sel in disponibles:
            st.session_state.car_i = disponibles.index(sel)
        st.session_state.car_manual = True

    @st.fragment(run_every=SEGUNDOS_ROTACION_GRAFICOS)
    def carrusel():
        if time.time() - st.session_state.carga_ts > TTL_DATOS:   # pantallas fijas: refresco completo periódico
            st.session_state.carga_ts = time.time()
            st.rerun()
        if not disponibles:
            st.info("No hay datos diarios disponibles para mostrar.")
            return
        n = len(disponibles)
        st.session_state.car_i %= n
        if not st.session_state.car_init:
            st.session_state.car_init = True
        elif st.session_state.car_manual:
            st.session_state.car_manual = False
        elif not st.session_state.car_pausa:
            st.session_state.car_i = (st.session_state.car_i + 1) % n
        proyecto = disponibles[st.session_state.car_i]
        st.session_state.car_sel = proyecto
        b1, b2, b3, b4 = st.columns([1, 1, 1, 3])
        b1.button("◀ Anterior", width="stretch", key="car_prev", on_click=car_mover, args=(-1,))
        b2.button("▶ Reanudar" if st.session_state.car_pausa else "⏸ Pausar", width="stretch", key="car_pause", on_click=car_pausa)
        b3.button("Siguiente ▶", width="stretch", key="car_next", on_click=car_mover, args=(1,))
        b4.selectbox("Ir al proyecto", disponibles, key="car_sel", on_change=car_elegir, label_visibility="collapsed")
        d = df_carrusel[df_carrusel["Proyecto"] == proyecto][["Fecha_Dia", "Energia_MWh"]]
        d = pd.DataFrame({"Fecha_Dia": pd.date_range(CARRUSEL_INI, CARRUSEL_FIN, freq="D")}).merge(d, on="Fecha_Dia", how="left")
        fig = go.Figure(go.Bar(x=d["Fecha_Dia"], y=d["Energia_MWh"], marker_color=COLOR_PRIMARIO, width=.58 * 864e5,
                               hovertemplate="<b>%{x|%d-%m-%Y}</b><br>Energía: %{y:,.2f} MWh<extra></extra>"))
        fig.update_layout(title=f"Energía diaria · {proyecto}", xaxis_title="Fecha", yaxis_title="Energía [MWh]")
        fig.update_xaxes(dtick=864e5, tickformat="%d-%m", range=[CARRUSEL_INI - pd.Timedelta(hours=12), CARRUSEL_FIN + pd.Timedelta(hours=12)])
        fig.update_yaxes(rangemode="tozero")
        mostrar(estilo(fig, 500, leyenda=False), f"car_{slug(proyecto)}")
        estado = "Pausado" if st.session_state.car_pausa else f"Rotación automática cada {SEGUNDOS_ROTACION_GRAFICOS} s"
        st.caption(f"Vista {st.session_state.car_i + 1} de {n} · {estado}")

    carrusel()

# ---------------- BESS ----------------
with tab_bess:
    if bess_anio.empty:
        st.info("No hay información disponible del BESS.")
    else:
        meses_b = sorted(bess_anio["Mes"].unique().tolist(), reverse=True)
        mes_b = st.selectbox("Mes para indicadores", meses_b, format_func=lambda m: MESES[m - 1], key="mes_kpi_bess")
        f = bess_anio[bess_anio["Mes"] == mes_b].iloc[0]
        bm = bud_bess_anio[bud_bess_anio["Mes"] == mes_b]
        dif = f["Energia_Total_MWh"] - bm.iloc[0]["Budget_Generacion_MWh"] if not bm.empty else 0
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Inyección total del mes", f"{fmt(f['Energia_Total_MWh'])} MWh", f"{fmt_signo(dif)} MWh vs budget")
        c2.metric("Energía PPA del mes", f"{fmt(f['Energia_PPA_MWh'])} MWh")
        c3.metric("Energía Spot del mes", f"{fmt(f['Energia_Spot_MWh'])} MWh")
        c4.metric("Ingreso del mes", f"USD {fmt(f['Ingreso_Total_USD'], 0)}")
        st.caption(f"Fuente: {f['Fuente']} · Precio PPA: USD {fmt(precio_ppa(PRECIOS_PPA, anio, mes_b), 2)}/MWh")

    st.subheader("Distribución diaria de energía")
    if api_bess_diario.empty:
        st.info("No hay información diaria desde la API. Los meses del Excel contienen información mensual.")
    else:
        opciones = sorted({(int(a), int(m)) for a, m in zip(api_bess_diario["Anio"], api_bess_diario["Mes"])}, reverse=True)
        ad, md = st.selectbox("Mes para gráfico diario", opciones, format_func=lambda x: f"{MESES[x[1] - 1]} {x[0]}", key="mes_diario_bess")
        primero, ultimo = pd.Timestamp(ad, md, 1), min(pd.Timestamp(ad, md, calendar.monthrange(ad, md)[1]), HOY)
        dm = api_bess_diario[(api_bess_diario["Anio"] == ad) & (api_bess_diario["Mes"] == md)]
        if "Carga_MWh" not in dm.columns:
            dm = dm.assign(Carga_MWh=np.nan)
        dm = pd.DataFrame({"Fecha_Dia": pd.date_range(primero, ultimo, freq="D")}).merge(
            dm[["Fecha_Dia", "Energia_PPA_MWh", "Energia_Spot_MWh", "Carga_MWh"]], on="Fecha_Dia", how="left")
        dm[["Energia_PPA_MWh", "Energia_Spot_MWh"]] = dm[["Energia_PPA_MWh", "Energia_Spot_MWh"]].fillna(0)
        fig = go.Figure()
        fig.add_bar(x=dm["Fecha_Dia"], y=dm["Energia_PPA_MWh"], name="PPA real", marker_color=COLOR_PRIMARIO, width=.4 * 864e5)
        fig.add_bar(x=dm["Fecha_Dia"], y=dm["Energia_Spot_MWh"], name="Spot real", marker_color=COLOR_SECUNDARIO, width=.4 * 864e5)
        fig.add_scatter(x=dm["Fecha_Dia"], y=dm["Carga_MWh"], name="Carga BESS", mode="lines+markers", connectgaps=False,
                        line=dict(color=COLOR_BUDGET_PROYECTO, width=3), marker=dict(size=6),
                        hovertemplate="%{x|%d-%m}: %{y:,.1f} MWh<extra>Carga BESS</extra>")
        fig.update_layout(title=f"Inyección diaria BESS · {MESES[md - 1]} {ad}", barmode="stack", xaxis_title="Día del mes", yaxis_title="Energía [MWh]")
        fig.update_xaxes(dtick=864e5, tickformat="%d", range=[primero - pd.Timedelta(hours=12), ultimo + pd.Timedelta(hours=12)])
        fig.update_yaxes(rangemode="tozero")
        mostrar(estilo(fig, 520, leyenda_abajo=True), "g_bess_diario")
        st.caption("Versión del gráfico: barras PPA/Spot + línea de carga BESS (canal 1) · "
                   + ("carga disponible" if dm["Carga_MWh"].notna().any() else "sin datos de carga en la API para este mes"))

    cb = pd.DataFrame({"Mes": range(1, 13)}).merge(bess_anio, on="Mes", how="left").merge(
        bud_bess_anio[["Mes", "Budget_Generacion_MWh", "Budget_PPA_MWh"]], on="Mes", how="left")
    for col in ("Energia_PPA_MWh", "Energia_Spot_MWh"):
        cb[col] = cb[col].fillna(0)
    nombres = cb["Mes"].map(lambda m: MESES_CORTOS[m - 1])
    fig = go.Figure()
    fig.add_bar(x=nombres, y=cb["Energia_PPA_MWh"], name="PPA real", marker_color=COLOR_PRIMARIO, width=.58)
    fig.add_bar(x=nombres, y=cb["Energia_Spot_MWh"], name="Spot real", marker_color=COLOR_SECUNDARIO, width=.58)
    fig.add_scatter(x=nombres, y=cb["Budget_Generacion_MWh"], name="Budget generación", mode="lines+markers", line=dict(color=COLOR_BUDGET, width=3))
    fig.add_scatter(x=nombres, y=cb["Budget_PPA_MWh"], name="Budget PPA", mode="lines+markers", line=dict(color=COLOR_BUDGET_PPA, width=3))
    fig.update_layout(title="Consolidado anual BESS", barmode="stack", xaxis_title="Mes", yaxis_title="Energía [MWh]")
    fig.update_yaxes(rangemode="tozero")
    mostrar(estilo(fig, 600, leyenda_abajo=True), "g_bess_anual")
    if not bess_anio.empty:
        with st.expander("Ver acumulados del BESS"):
            a1, a2, a3, a4 = st.columns(4)
            a1.metric("Inyección acumulada", f"{fmt(bess_anio['Energia_Total_MWh'].sum())} MWh")
            a2.metric("PPA acumulado", f"{fmt(bess_anio['Energia_PPA_MWh'].sum())} MWh")
            a3.metric("Spot acumulado", f"{fmt(bess_anio['Energia_Spot_MWh'].sum())} MWh")
            a4.metric("Ingreso acumulado", f"USD {fmt(bess_anio['Ingreso_Total_USD'].sum(), 0)}")

# ---------------- Portafolio ----------------
with tab_port:
    total = pd.DataFrame({"Mes": range(1, 13)})
    total["Gen"] = total["Mes"].map(gen_mes).fillna(0)
    total["Bud"] = total["Mes"].map(bud_mes)
    if ultimo_mes_gen:
        fila = total[total["Mes"] == ultimo_mes_gen].iloc[0]
        ga = total.loc[total["Mes"] <= ultimo_mes_gen, "Gen"].sum()
        ba = total.loc[total["Mes"] <= ultimo_mes_gen, "Bud"].fillna(0).sum()
        t1, t2, t3, t4 = st.columns(4)
        t1.metric(f"Generación total {MESES[ultimo_mes_gen - 1]}", f"{fmt(fila['Gen'])} MWh")
        t2.metric(f"Budget total {MESES[ultimo_mes_gen - 1]}", f"{fmt(fila['Bud'])} MWh" if pd.notna(fila["Bud"]) else "Sin budget")
        t3.metric("Generación acumulada", f"{fmt(ga)} MWh")
        t4.metric("Diferencia acumulada", f"{fmt_signo(ga - ba)} MWh", f"{fmt_signo(ga - ba)} MWh vs budget")
    nombres = total["Mes"].map(lambda m: MESES_CORTOS[m - 1])
    fig = go.Figure()
    fig.add_bar(x=nombres, y=total["Gen"], name="Generación real total", marker_color=COLOR_PRIMARIO, offsetgroup="real", width=.38)
    fig.add_bar(x=nombres, y=total["Bud"], name="Budget total", marker_color=COLOR_BUDGET_PROYECTO, offsetgroup="budget", width=.38)
    fig.update_layout(title="Generación mensual total vs budget", barmode="group", xaxis_title="Mes", yaxis_title="Generación [MWh]")
    mostrar(estilo(fig, 520, leyenda_abajo=True), "g_total")

    st.subheader("Detalle mensual por proyecto")
    mes_actual = int(FECHA_FIN[5:7])
    cols = st.columns(2)
    for i, elemento in enumerate(ORDEN_GRAFICOS):
        pmgd = elemento == "CONSOLIDADO PMGDS"
        sel = (lambda d: d["Proyecto"].isin(PROYECTOS_PMGD)) if pmgd else (lambda d, e=elemento: d["Proyecto"] == e)
        g = proy_anio[sel(proy_anio)].groupby("Mes")["Generacion_MWh"].sum()
        b = bud_proy_anio[sel(bud_proy_anio)].groupby("Mes")["Budget_Generacion_MWh"].sum()
        meses = list(range(1, mes_actual + 1))
        fig = go.Figure()
        fig.add_bar(x=[MESES_CORTOS[m - 1] for m in meses], y=[g.get(m, 0) for m in meses], name="Generación", marker_color=COLOR_PRIMARIO, width=.52)
        fig.add_scatter(x=[MESES_CORTOS[m - 1] for m in meses], y=[b.get(m) for m in meses], name="Budget", mode="lines+markers",
                        line=dict(color=COLOR_BUDGET_PROYECTO, width=2), marker=dict(size=5))
        fig.update_layout(title="Consolidado PMGDs" if pmgd else elemento, yaxis_title="MWh", bargap=.38)
        with cols[i % 2]:
            mostrar(estilo(fig, 340, leyenda=(i == 0)), f"g_{slug(elemento)}")
    with st.expander("Fuentes utilizadas por proyecto"):
        fuentes = proy_anio[["Proyecto", "Mes", "Fuente"]].sort_values(["Proyecto", "Mes"]).copy()
        fuentes["Mes"] = fuentes["Mes"].map(lambda m: MESES[m - 1])
        st.dataframe(fuentes, width="stretch", hide_index=True)

# ---------------- Reportes y descargas ----------------
with tab_rep:
    st.subheader("Informe semanal")
    st.caption(f"Un PDF por proyecto en el formato de la empresa: generación de la semana y del mes, y gráficos de energía vs costo marginal. "
               f"Cubre los últimos {DIAS_PERIODO} días hasta el último día completo. El BESS separa la energía PPA y Spot.")
    ayer = HOY.date() - timedelta(days=1)
    r1, r2, r3 = st.columns([2, 1, 1], vertical_alignment="bottom")
    fin_sel = r1.date_input("Último día del periodo", value=ayer, min_value=date(ANIO_OPERACIONAL, 1, 1), max_value=ayer, key="fin_informe",
                            help="Por defecto es ayer, porque el día de hoy aún no termina.")
    tipo_sem = r2.selectbox("Tipo de CMG", list(TIPOS_CMG), index=1, key="tipo_cmg_semana")
    ini_i, fin_i, _ = periodo_informe(fin_sel)
    n_sem = int(fin_i.isocalendar().week)
    st.caption(f"Periodo: {DIAS_SEMANA[ini_i.weekday()].lower()} {ini_i:%d-%m-%Y} a {DIAS_SEMANA[fin_i.weekday()].lower()} {fin_i:%d-%m-%Y} · Semana {n_sem}")
    clave_sel = (fin_sel, tipo_sem)
    if r3.button("Generar informes", type="primary", width="stretch", key="b_generar_reportes"):
        with st.spinner(f"Generando informes de la semana {n_sem}… (las consultas de CMG se espacian {PAUSA_CMG_SEGUNDOS} segundos; puede tardar uno o dos minutos)"):
            bud_proy = {r.Proyecto: float(r.Budget_Generacion_MWh) for r in
                        df_bud_proy[(df_bud_proy["Anio"] == fin_i.year) & (df_bud_proy["Mes"] == fin_i.month)].itertuples()}
            bb = df_bud_bess[(df_bud_bess["Anio"] == fin_i.year) & (df_bud_bess["Mes"] == fin_i.month)]
            bud_bess = {"gen": float(bb.iloc[0]["Budget_Generacion_MWh"]), "ppa": float(bb.iloc[0]["Budget_PPA_MWh"])} if not bb.empty else {}
            pdfs, errores, adv_rep, avisos_rep = generar_reportes_semana(fin_i, tipo_sem, PRECIOS_T, bud_proy, bud_bess)
            zip_buf = io.BytesIO()
            if pdfs:
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as z:
                    for nombre, datos in pdfs.items():
                        z.writestr(nombre, datos)
            st.session_state.reportes = {"clave": clave_sel, "pdfs": pdfs, "zip": zip_buf.getvalue(), "errores": errores, "adv": adv_rep, "avisos": avisos_rep}
    rep = st.session_state.get("reportes")
    if rep and rep["clave"] == clave_sel:
        for e in rep["errores"]:
            st.error(e)
        if rep["pdfs"]:
            st.success(f"Semana {n_sem}: {len(rep['pdfs'])} informe(s) listo(s) (CMG {tipo_sem}).")
            for aviso_ in rep["avisos"]:
                st.warning(aviso_, icon=":material/warning:")
            bcols = st.columns(len(rep["pdfs"]) + 1)
            for col, (nombre, datos) in zip(bcols, rep["pdfs"].items()):
                col.download_button(f"PDF {nombre.split('_', 2)[2].replace('_', ' ')[:-4]}", datos, file_name=nombre, mime="application/pdf",
                                    width="stretch", key=f"dl_{nombre}", on_click="ignore", icon=":material/picture_as_pdf:")
            bcols[-1].download_button("Todos (ZIP)", rep["zip"], file_name=f"Reportes_Semana{n_sem}.zip", mime="application/zip",
                                      width="stretch", key="dl_zip_reportes", on_click="ignore", icon=":material/folder_zip:")
        if rep["adv"]:
            with st.expander("Advertencias de la consulta"):
                for a_ in rep["adv"]:
                    st.markdown(f"- {a_}")
    elif rep:
        st.info("Cambió la selección: pulsa «Generar informes» para actualizar los archivos.")

    st.divider()
    st.subheader("Informe corporativo semanal")
    st.caption("Una diapositiva por proyecto (BESS María Elena, María Elena PFV, San Pedro III, Doña Carmen y los 7 PMGD) con el avance por tramos de 7 días "
               "y del mes frente al budget, su gráfico acumulado diario y un cuadro de comentarios para completar en PowerPoint. "
               "Usa el periodo elegido arriba.")
    with st.expander("Curtailment diario (opcional): cargar informes diarios", expanded=False):
        st.caption("Sube los informes diarios (.xlsm) de María Elena, Doña Carmen, San Pedro III y los PMGD. De cada uno se leen solo el curtailment, la radiación "
                   "y el budget de recurso de las hojas mensuales, sin IA y sin cargar el libro completo. El proyecto se reconoce por el nombre del archivo "
                   "(por ejemplo «Informe Diario La Quinta»). Con eso el informe añade el curtailment y la curva «real + curtailment».")
        subidos = st.file_uploader("Informes diarios", type=["xlsm", "xlsx"], accept_multiple_files=True, key="up_curt")
        partes = []
        for arch in subidos or []:
            d_, p_, av_ = leer_curtailment_informe(arch.getvalue(), arch.name)
            partes.append(d_)
            for x_ in av_:
                st.warning(x_)
            if p_ and not d_.empty:
                st.success(f"{arch.name}: {p_} · {len(d_)} días con curtailment ({d_['Fecha'].min():%d-%m-%Y} a {d_['Fecha'].max():%d-%m-%Y}).")
        df_curt = unir_curtailment(cargar_curtailment_repo(), *partes)
        if not df_curt.empty:
            per = pd.date_range(ini_i, fin_i, freq="D")
            for n_ in PROYECTOS_FV_Y_PMGD:
                f_ = set(df_curt.loc[(df_curt["Proyecto"] == n_) & df_curt["Curtailment_MWh"].notna(), "Fecha"])
                if f_:
                    st.caption(f"{NOMBRES_CORP.get(n_, n_)}: {sum(d in f_ for d in per)} de {len(per)} días del periodo con curtailment.")
            st.download_button("Descargar base curtailment_diario.csv", df_curt.to_csv(index=False).encode("utf-8"),
                               file_name="curtailment_diario.csv", mime="text/csv", key="dl_curt", on_click="ignore")
            st.caption("Sube ese CSV a la raíz del repositorio y los meses anteriores quedan disponibles sin volver a cargar los informes.")
        else:
            df_curt = None
    formato = st.radio("Formato", ["PowerPoint", "PDF"], horizontal=True, key="formato_corp")
    if st.button(f"Generar informe corporativo ({formato})", type="primary", key="b_generar_corp"):
        with st.spinner(f"Generando el informe corporativo de la semana {n_sem}… (puede tardar uno o dos minutos)"):
            gen = generar_ppt_corporativo if formato == "PowerPoint" else generar_informe_corporativo
            arch_c, err_c, adv_c, avisos_c = gen(fin_i, tipo_sem, PRECIOS_T, df_bud_proy, df_bud_bess, df_curt, **({"mensual": (df_proy, df_bess)} if formato == "PowerPoint" else {}))
        st.session_state.corporativo = {"clave": clave_sel, "formato": formato, "archivo": arch_c, "errores": err_c, "adv": adv_c, "avisos": avisos_c}
    corp = st.session_state.get("corporativo")
    if corp and corp["clave"] == clave_sel:
        for e in corp["errores"]:
            st.error(e)
        if corp["archivo"]:
            st.success(f"Semana {n_sem}: informe corporativo listo en {corp['formato']} (CMG {tipo_sem}).")
            for aviso_ in corp["avisos"]:
                st.warning(aviso_, icon=":material/warning:")
            if corp["formato"] == "PowerPoint":
                st.download_button("Descargar informe corporativo (PowerPoint)", corp["archivo"], file_name=f"Informe_Corporativo_Semana{n_sem}.pptx",
                                   mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", key="dl_corp", on_click="ignore",
                                   icon=":material/slideshow:")
            else:
                st.download_button("Descargar informe corporativo (PDF)", corp["archivo"], file_name=f"Informe_Corporativo_Semana{n_sem}.pdf",
                                   mime="application/pdf", key="dl_corp", on_click="ignore", icon=":material/picture_as_pdf:")
        if corp["adv"]:
            with st.expander("Advertencias de la consulta (corporativo)"):
                for a_ in corp["adv"]:
                    st.markdown(f"- {a_}")
    elif corp:
        st.info("Cambió la selección: pulsa «Generar informe corporativo» para actualizar el archivo.")

    st.divider()
    st.subheader("Consolidados Excel")
    st.caption("Usan los valores ya cargados en el dashboard; no vuelven a consultar la API.")
    periodos_rep = sorted({(int(r.Anio), int(r.Mes)) for r in df_proy.itertuples()} | {(int(r.Anio), int(r.Mes)) for r in df_bess.itertuples()}, reverse=True)
    d1, d2, d3 = st.columns([2, 1, 1], vertical_alignment="bottom")
    per_desc = d1.selectbox("Mes del consolidado mensual", periodos_rep, format_func=lambda x: f"{MESES[x[1] - 1]} {x[0]}", key="periodo_mensual")
    d2.download_button("Consolidado mensual", generar_excel_consolidado_mes(df_bess, df_proy, per_desc[0], per_desc[1]),
                       file_name=f"{per_desc[1]:02d}{per_desc[0]:04d}.xlsx", width="stretch", key="dl_mensual", on_click="ignore",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", icon=":material/download:")
    d3.download_button("Consolidado anual", generar_excel_consolidado_anual(df_bess, df_proy, anio),
                       file_name=f"Consolidado Anual {anio}.xlsx", width="stretch", key="dl_anual", on_click="ignore",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", icon=":material/download:")

    st.divider()
    st.subheader("PRMTE horario con CMG")
    st.caption("Inyección horaria de todos los parques. Doña Carmen, San Pedro III, María Elena y BESS incluyen el CMG horario del tipo elegido. "
               "Se consulta la API solo para el rango pedido.")
    p1, p2, p3, p4 = st.columns([1, 1, 1, 1], vertical_alignment="bottom")
    min_f, max_f = date(ANIO_OPERACIONAL, 1, 1), HOY.date()
    f_ini = p1.date_input("Fecha inicial", value=max(HOY.replace(day=1).date(), min_f), min_value=min_f, max_value=max_f, key="f_ini_prmte")
    f_fin = p2.date_input("Fecha final", value=max_f, min_value=min_f, max_value=max_f, key="f_fin_prmte")
    tipo_prmte = p3.selectbox("Tipo de CMG", list(TIPOS_CMG), key="tipo_cmg_prmte")
    if p4.button("Preparar archivo PRMTE", width="stretch", key="b_prmte"):
        if f_fin < f_ini:
            st.error("La fecha final debe ser igual o posterior a la inicial.")
        else:
            with st.spinner("Descargando y consolidando PRMTE horario…"):
                datos_x, adv_x = generar_excel_prmte(f_ini.isoformat(), f_fin.isoformat(), tipo_prmte, PRECIOS_T)
            st.session_state.prmte_archivo = {"datos": datos_x, "adv": adv_x, "clave": (f_ini, f_fin, tipo_prmte)}
    arch = st.session_state.get("prmte_archivo")
    if arch:
        i, f_, t_ = arch["clave"]
        st.download_button(f"Descargar PRMTE {i:%d-%m-%Y} a {f_:%d-%m-%Y} (CMG {t_})", arch["datos"],
                           file_name=f"PRMTE_{i:%Y%m%d}_{f_:%Y%m%d}_CMG{t_}.xlsx", key="dl_prmte", on_click="ignore",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", icon=":material/download:")
        if arch["adv"]:
            with st.expander(f"Advertencias del archivo ({len(arch['adv'])})"):
                for a in arch["adv"]:
                    st.markdown(f"- {a}")

st.divider()
st.caption(f"Dashboard de operación · Atlantica Sustainable Infrastructure · Última carga: {ahora():%d-%m-%Y %H:%M} (hora de Chile)")
