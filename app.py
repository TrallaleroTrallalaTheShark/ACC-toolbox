from pathlib import Path
from PIL import Image
import streamlit as st

from core import odoo_conn, pixel_icons, registry, secrets_store, theme

ROOT = Path(__file__).resolve().parent
FAVICON = ROOT / "static" / "icons" / "favicon.png"
fav_icon = Image.open(FAVICON) if FAVICON.exists() else "📊"

st.set_page_config(page_title="Dashboard", page_icon=fav_icon, layout="wide")
theme.inject()

home = st.Page("views/home.py", title="Dashboard", icon="📊", url_path="dashboard", default=True)
tool_pages = [st.Page(t.page, title=t.title, icon=t.icon, url_path=t.url_path) for t in registry.TOOLS]
nav = st.navigation([home, *tool_pages], position="hidden")

with st.sidebar:
    theme.sidebar_brand()
    st.page_link(home, label="Dashboard", icon="📊")
    for t, p in zip(registry.TOOLS, tool_pages):
        st.page_link(p, label=t.title, icon=t.icon)
    odoo_conn.sidebar()
    theme.sidebar_darkness_control()
    theme.sidebar_note()

nav.run()
