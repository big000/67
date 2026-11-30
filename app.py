from pathlib import Path
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(layout="wide")

html_path = Path(__file__).parent / "index.html"
html_code = html_path.read_text(encoding="utf-8")

components.html(html_code, height=3200, scrolling=True)
