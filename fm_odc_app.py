from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="FM-to-ODC-Dashboard-48hrs-NCR", layout="wide")
st.markdown(
    "<style>.block-container{padding-top:1rem;padding-left:0.5rem;padding-right:0.5rem;max-width:100%}</style>",
    unsafe_allow_html=True,
)

# The whole dashboard runs inside the user's browser (index.html in the same folder).
# Files are NOT uploaded to the Streamlit server, so the 200 MB upload limit and server RAM do not apply.
html = (Path(__file__).parent / "index.html").read_text(encoding="utf-8")
components.html(html, height=1600, scrolling=True)
