"""Streamlit web UI for the scenario summary box builder."""

import io
import streamlit as st
from build_scenario_box_docx import build_doc

st.set_page_config(page_title="בונה קופסאות תרחיש", page_icon="📄", layout="centered")

st.title("בונה קופסאות תרחיש")
st.write("העלה קבצי תרחיש, בחר מספר עותקים, והורד את המסמך המוכן להדפסה.")

uploaded = st.file_uploader(
    "קבצי תרחיש (.docx)",
    type="docx",
    accept_multiple_files=True,
    label_visibility="visible",
)

copies = st.radio(
    "עותקים לעמוד",
    options=[1, 2],
    format_func=lambda x: "1 — חצי עמוד (השאר ריק)" if x == 1 else "2 — שתי קופסאות, חתוך לשניים",
    horizontal=True,
)

if st.button("בנה מסמך ◀", type="primary", disabled=not uploaded):
    output = io.BytesIO()
    jobs = [(f, copies) for f in uploaded]
    try:
        build_doc(output, jobs)
        output.seek(0)
        st.success(f"המסמך מוכן — {len(uploaded)} עמוד/ים, {copies} קופסה/ות לעמוד")
        st.download_button(
            label="📥 הורד output.docx",
            data=output,
            file_name="output.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    except Exception as e:
        st.error(f"שגיאה: {e}")
