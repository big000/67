from pathlib import Path
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Python 通用互動回測與 K 線視覺化平台",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container { padding: 0 !important; max-width: 100% !important; }
        header[data-testid="stHeader"] { display: none; }
        iframe { border: none; width: 100%; }
    </style>
    """,
    unsafe_allow_html=True,
)

html_content = Path("LAMBO.txt").read_text(encoding="utf-8")
components.html(html_content, height=2600, scrolling=True)
