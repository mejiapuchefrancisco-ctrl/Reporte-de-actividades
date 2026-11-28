import streamlit as st

import vista_proyecto as vp

st.set_page_config(page_title="Da Porto · Control de obra", page_icon="🏗️", layout="wide",
                   initial_sidebar_state="collapsed")
st.markdown("<style>header,footer,#MainMenu{visibility:hidden}.block-container{padding:0}</style>",
            unsafe_allow_html=True)
vp.mostrar("daporto")
