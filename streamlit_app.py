"""Streamlit web UI for the scenario summary box builder."""

import io
import streamlit as st
from build_scenario_box_docx import build_doc

st.set_page_config(page_title="בונה קופסאות תרחיש", page_icon="📄", layout="centered")

st.markdown("""
<style>
    html, body, [class*="css"] { direction: rtl; text-align: right; }
    .stRadio > div { flex-direction: row-reverse; justify-content: flex-end; }
    .stFileUploader, .stButton, .stDownloadButton { direction: rtl; }
    h1, h2, h3, p, label { text-align: right; }
    /* big, dark up/down arrows */
    .stButton button span[data-testid="stIconMaterial"] { font-size: 2rem; color: #1E2761; }
    .stButton button:disabled span[data-testid="stIconMaterial"] { color: #c5c9d6; }
    .stButton button:has(span[data-testid="stIconMaterial"]) { min-height: 2.8rem; border: 2px solid #1E2761; }
    /* hide the empty label so the icon sits dead-center */
    .stButton button:has(span[data-testid="stIconMaterial"]) div[data-testid="stMarkdownContainer"] { display: none; }
    .stButton button:has(span[data-testid="stIconMaterial"]) { justify-content: center; padding: 0; width: 3.2rem; }
    .stButton button:disabled:has(span[data-testid="stIconMaterial"]) { border-color: #c5c9d6; }
</style>
""", unsafe_allow_html=True)

col1, col2 = st.columns([3, 1])
with col1:
    st.title("בונה קופסאות תרחיש")
    st.write("העלה קבצי תרחיש, בחר מספר עותקים, והורד את המסמך המוכן להדפסה.")
with col2:
    st.image("kitaktika_LOGO-02.png")

uploaded = st.file_uploader(
    "קבצי תרחיש (.docx)",
    type="docx",
    accept_multiple_files=True,
    label_visibility="visible",
)

# ---- ordering: the list order is the scenario number --------------------------

if "order" not in st.session_state:
    st.session_state.order = []

by_id = {f.file_id: f for f in uploaded}
# drop removed files, keep existing order, append newly uploaded ones
st.session_state.order = [i for i in st.session_state.order if i in by_id]
st.session_state.order += [i for i in by_id if i not in st.session_state.order]
order = st.session_state.order


def move(idx, delta):
    j = idx + delta
    if 0 <= j < len(order):
        order[idx], order[j] = order[j], order[idx]


if order:
    st.subheader("סדר התרחישים")
    st.caption("המספר נקבע לפי הסדר ברשימה. השתמשו בחצים כדי לשנות.")
    for idx, fid in enumerate(order):
        c_name, c_up, c_down = st.columns([8, 1, 1])
        c_name.markdown(f"**תרחיש {idx + 1}** — {by_id[fid].name}")
        c_up.button(" ", key=f"up_{fid}", icon=":material/arrow_upward:", on_click=move,
                    args=(idx, -1), disabled=idx == 0, help="הזז למעלה")
        c_down.button(" ", key=f"down_{fid}", icon=":material/arrow_downward:", on_click=move,
                      args=(idx, 1), disabled=idx == len(order) - 1, help="הזז למטה")

copies = st.radio(
    "עותקים לעמוד",
    options=[1, 2],
    format_func=lambda x: "1 — חצי עמוד (השאר ריק)" if x == 1 else "2 — שתי קופסאות, חתוך לשניים",
    horizontal=True,
)

if st.button("בנה מסמך ◀", type="primary", disabled=not uploaded):
    output = io.BytesIO()
    jobs = [(by_id[i], copies) for i in order]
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
