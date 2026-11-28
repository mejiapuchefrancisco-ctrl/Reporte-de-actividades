"""App de un solo proyecto. Se despliega una vez por proyecto en Streamlit Cloud.
Secreto: PROYECTO = "milan" o "daporto" (además de [sheets] y, si se quiere, codigo_acceso)."""
import os

import streamlit as st

import vista_proyecto as vp

clave = os.environ.get("PROYECTO") or st.secrets.get("PROYECTO", "milan")
st.set_page_config(page_title=f"{vp.PROYECTOS[clave]['nombre']} · Control de obra", page_icon="🏗️", layout="wide",
                   initial_sidebar_state="collapsed")
st.markdown("<style>header,footer,#MainMenu{visibility:hidden}.block-container{padding:0}</style>",
            unsafe_allow_html=True)
vp.mostrar(clave)
