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
    /* big pink up/down arrows */
    .stButton button span[data-testid="stIconMaterial"] { font-size: 2rem; color: #ff3d9a; }
    .stButton button:disabled span[data-testid="stIconMaterial"] { color: #f3cfe0; }
    .stButton button:has(span[data-testid="stIconMaterial"]) { min-height: 2.8rem; border: 2px solid #ff3d9a; }
    /* hide the empty label so the icon sits dead-center */
    .stButton button:has(span[data-testid="stIconMaterial"]) div[data-testid="stMarkdownContainer"] { display: none; }
    .stButton button:has(span[data-testid="stIconMaterial"]) { justify-content: center; padding: 0; width: 3.2rem; }
    .stButton button:disabled:has(span[data-testid="stIconMaterial"]) { border-color: #f3cfe0; }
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


# ---- celebration effects on the arrow buttons -----------------------------------
# up arrow = fireworks, down arrow = confetti shower. Runs in the parent page
# (same-origin iframe) and is installed once, using event delegation.
import streamlit.components.v1 as components

components.html("""
<script>
// Build the effect code as a function, then inject it into the PARENT page so it
// keeps running when Streamlit tears down this (invisible) iframe on rerun.
function effects() {
  const P = window, D = document;
  if (P.__sparkleInstalled) return;
  P.__sparkleInstalled = true;

  const cv = D.createElement('canvas');
  cv.style.cssText = 'position:fixed;inset:0;width:100vw;height:100vh;pointer-events:none;z-index:99999';
  D.body.appendChild(cv);
  const ctx = cv.getContext('2d');
  const fit = () => { cv.width = P.innerWidth; cv.height = P.innerHeight; };
  fit(); P.addEventListener('resize', fit);

  const PINKS = ['#ff3d9a', '#ff7ab8', '#ffb3d6', '#ffd700', '#ffffff'];
  const MIX = ['#ff3d9a', '#ffd700', '#4cc9f0', '#7bd88f', '#b388ff', '#ff9f1c'];
  const pick = a => a[Math.floor(Math.random() * a.length)];
  let parts = [], running = false;

  function burst(x, y) {                       // fireworks
    for (let i = 0; i < 70; i++) {
      const a = Math.random() * Math.PI * 2, s = 2 + Math.random() * 5;
      parts.push({k: 'spark', x, y, vx: Math.cos(a) * s, vy: Math.sin(a) * s,
                  g: 0.07, life: 1, decay: 0.012 + Math.random() * 0.01,
                  c: pick(PINKS), r: 1.5 + Math.random() * 2});
    }
  }
  function fireworks(x, y) {
    burst(x, y - 60);
    setTimeout(() => burst(x - 70, y - 150), 150);
    setTimeout(() => burst(x + 70, y - 200), 300);
  }
  function confetti(x, y) {                    // confetti shower
    for (let i = 0; i < 110; i++) {
      const a = Math.PI / 2 + (Math.random() - 0.5) * 2.2, s = 2 + Math.random() * 6;
      parts.push({k: 'conf', x, y, vx: Math.cos(a) * s, vy: Math.sin(a) * s,
                  g: 0.12, life: 1, decay: 0.006 + Math.random() * 0.006,
                  c: pick(MIX), w: 5 + Math.random() * 6, h: 3 + Math.random() * 4,
                  rot: Math.random() * 6, vr: (Math.random() - 0.5) * 0.4});
    }
  }

  function tick() {
    ctx.clearRect(0, 0, cv.width, cv.height);
    parts = parts.filter(p => p.life > 0 && p.y < cv.height + 40);
    for (const p of parts) {
      p.vy += p.g; p.x += p.vx; p.y += p.vy; p.vx *= 0.99; p.life -= p.decay;
      ctx.globalAlpha = Math.max(p.life, 0);
      ctx.fillStyle = p.c;
      if (p.k === 'spark') {
        ctx.beginPath(); ctx.arc(p.x, p.y, p.r, 0, 6.3); ctx.fill();
      } else {
        p.rot += p.vr;
        ctx.save(); ctx.translate(p.x, p.y); ctx.rotate(p.rot);
        ctx.fillRect(-p.w / 2, -p.h / 2, p.w, p.h); ctx.restore();
      }
    }
    ctx.globalAlpha = 1;
    if (parts.length) requestAnimationFrame(tick); else running = false;
  }
  const go = () => { if (!running) { running = true; requestAnimationFrame(tick); } };

  D.addEventListener('click', e => {
    const b = e.target.closest && e.target.closest('button');
    if (!b || b.disabled) return;
    const t = (b.textContent || '');
    const r = b.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
    if (t.includes('arrow_upward')) { fireworks(x, y); go(); }
    else if (t.includes('arrow_downward')) { confetti(x, y); go(); }
  }, true);
}
const parentDoc = window.parent.document;
if (!window.parent.__sparkleInstalled) {
  const s = parentDoc.createElement('script');
  s.textContent = '(' + effects.toString() + ')()';
  parentDoc.head.appendChild(s);
}
</script>
""", height=0)
