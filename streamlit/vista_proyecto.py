"""Vista de un proyecto (Milán Campestre, Da Porto) dentro de Streamlit.
Los datos son solo totales (sin nombres, cédulas ni salarios por persona) y viven en un Google Sheet
compartido por enlace; su ID va en los secretos de Streamlit, nunca en el repositorio público.

Secretos esperados (Settings > Secrets de cada app):
    [sheets]
    milan   = "ID_DEL_SHEET_DE_MILAN"
    daporto = "ID_DEL_SHEET_DE_DA_PORTO"
    # opcional: pide un código antes de mostrar el tablero
    codigo_acceso = "palabra-clave"
"""
import io
import json
import os
import urllib.parse

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

_BASE = os.path.dirname(os.path.abspath(__file__))

PROYECTOS = {
    "milan": {
        "nombre": "Milán Campestre",
        "ruta": os.path.join(_BASE, "componentes", "proyecto_milan"),
        "hojas": ["avance_frente", "nomina_mes", "personal_maestro", "movimientos", "personal_resumen",
                  "capitulos", "mo_mensual", "actividades", "proximas", "necesidad_t20", "mo_frente"],
    },
    "daporto": {
        "nombre": "Da Porto",
        "ruta": os.path.join(_BASE, "componentes", "proyecto_daporto"),
        "hojas": ["personal_cargo", "programacion", "horas_quincena", "actividades_horas", "capitulos",
                  "horas_mes", "mo_mensual", "calidad_dato"],
    },
}

_componentes = {}


def _componente(clave):
    if clave not in _componentes:
        _componentes[clave] = components.declare_component(f"proyecto_{clave}", path=PROYECTOS[clave]["ruta"])
    return _componentes[clave]


def _leer_hoja(sheet_id, hoja):
    url = ("https://docs.google.com/spreadsheets/d/%s/gviz/tq?tqx=out:csv&sheet=%s"
           % (sheet_id, urllib.parse.quote(hoja)))
    return pd.read_csv(url, dtype=str, keep_default_na=False)


@st.cache_data(ttl=600, show_spinner="Cargando datos del proyecto…")
def datos(clave):
    """Devuelve {hoja: [filas]}. Con la variable DATOS_LOCAL_<CLAVE> apunta a un .xlsx local (pruebas)."""
    local = os.environ.get("DATOS_LOCAL_" + clave.upper())
    salida = {}
    if local:
        xl = pd.read_excel(local, sheet_name=None, dtype=str, keep_default_na=False)
        for h in PROYECTOS[clave]["hojas"]:
            salida[h] = xl[h].to_dict("records")
        return salida
    try:
        sheet_id = st.secrets["sheets"][clave]
    except Exception:
        st.error(f"Falta el secreto sheets.{clave} con el ID del Google Sheet del proyecto.")
        st.stop()
    for h in PROYECTOS[clave]["hojas"]:
        salida[h] = _leer_hoja(sheet_id, h).to_dict("records")
    return salida


def _pedir_codigo():
    """Si existe el secreto codigo_acceso, pide el código una vez por sesión."""
    try:
        esperado = st.secrets["codigo_acceso"]
    except Exception:
        return
    if st.session_state.get("_ok_codigo"):
        return
    st.markdown("### Acceso restringido")
    c = st.text_input("Código de acceso", type="password")
    if c and c == esperado:
        st.session_state["_ok_codigo"] = True
        st.rerun()
    if c:
        st.error("Código incorrecto.")
    st.stop()


def mostrar(clave):
    _pedir_codigo()
    d = datos(clave)
    _componente(clave)(data_json=json.dumps(d, ensure_ascii=False), key=f"proy_{clave}", default=None)
