from pathlib import Path
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Python 通用互動回測平台", layout="wide")

# 移除 Streamlit 預設白色背景、邊框留白與頂部工具列
st.markdown("""
<style>
  html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
    background-color: #070d19 !important;
    margin: 0 !important;
    padding: 0 !important;
  }
  header[data-testid="stHeader"], footer {
    display: none !important;
  }
  .block-container {
    padding: 0 !important;
    margin: 0 !important;
    max-width: 100% !important;
  }
  iframe {
    display: block;
    width: 100vw !important;
    height: 100vh !important;
    border: none !important;
  }
</style>
""", unsafe_allow_html=True)

html_path = Path(__file__).parent / "LAMBO.txt"
html_code = html_path.read_text(encoding="utf-8")

components.html(html_code, height=900, scrolling=True)
