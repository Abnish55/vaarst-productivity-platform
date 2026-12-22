"""Unified Vaarst thesis application. Run: streamlit run app.py"""
import streamlit as st

st.set_page_config(page_title="Vaarst | Construction Equipment Productivity",page_icon="🏗️",layout="wide",initial_sidebar_state="expanded")

pg=st.navigation([
    st.Page("pages/home.py",title="Home · Vaarst Study",icon="🏠",default=True),
    st.Page("pages/volvo.py",title="Volvo ECR235EL",icon="🚜"),
    st.Page("pages/hydrema.py",title="Hydrema 912FS",icon="🚛"),
],position="sidebar")
pg.run()
