import io
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from zoneinfo import ZoneInfo

import requests
import streamlit as st
from openpyxl import load_workbook

# ---- Settings ---------------------------------------------------------------
TITLE = "Dynamic Center of Gravity - Data Collection"
SHEET = "CG Locations"
DONE_CELL, TOTAL_CELL = "B5", "C5"     # percentage = B5 / C5
REFRESH_SECONDS = 60
TIMEZONE = "America/Chicago"
URL = st.secrets["EXCEL_URL"]          # "Anyone with the link" download link, set in Secrets
# -----------------------------------------------------------------------------

st.set_page_config(page_title=TITLE, layout="wide")
st.markdown("""
<style>
#MainMenu, header, footer, [data-testid="stToolbar"], [data-testid="stDecoration"],
[data-testid="stStatusWidget"] { display: none !important; }
.stApp { background: #fff; }
.block-container { max-width: 100%; padding: 1.5rem 3rem 0.5rem 3rem; }
.title  { background:#1f3a5f; color:#fff; text-align:center; font-size:2.6rem; font-weight:700; padding:.8rem; }
.big    { text-align:center; color:#1f3a5f; font-weight:800; font-size:9rem; line-height:1.15; margin-top:2rem; }
.track  { background:#d9d9d9; height:4.5rem; width:100%; }
.fill   { background:#1f3a5f; height:100%; }
.status { text-align:right; color:#888; font-size:.9rem; margin-top:.6rem; }
.err    { text-align:right; color:#e74c3c; font-size:1rem; font-weight:700; margin-top:.6rem; }
.msg    { text-align:center; color:#e74c3c; font-size:2.5rem; font-weight:700; margin-top:3rem; }
.why    { text-align:center; color:#888; font-size:1rem; }
</style>
""", unsafe_allow_html=True)


@st.cache_data(ttl=REFRESH_SECONDS, show_spinner=False)
def load():
    r = requests.get(URL, timeout=30, allow_redirects=True)
    r.raise_for_status()
    if r.content[:2] != b"PK":
        raise ValueError("The link did not return an Excel file (is it set to Anyone with the link?)")
    wb = load_workbook(io.BytesIO(r.content), data_only=True)
    if SHEET not in wb.sheetnames:
        raise ValueError(f'Sheet "{SHEET}" not found. Sheets in the file: {", ".join(wb.sheetnames)}')
    ws = wb[SHEET]
    done, total = ws[DONE_CELL].value, ws[TOTAL_CELL].value
    if not isinstance(done, (int, float)) or not isinstance(total, (int, float)):
        raise ValueError(f"{DONE_CELL} and {TOTAL_CELL} must both be numbers "
                         f"(found {done!r} and {total!r})")
    if total == 0:
        raise ValueError(f"{TOTAL_CELL} is 0, so the percentage can't be calculated")

    tz = ZoneInfo(TIMEZONE)
    saved = wb.properties.modified
    if saved is not None:
        saved = saved.replace(tzinfo=timezone.utc)
    elif r.headers.get("Last-Modified"):
        saved = parsedate_to_datetime(r.headers["Last-Modified"])
    return {
        "pct": done / total,
        "changed": saved.astimezone(tz).strftime("%b %-d, %-I:%M %p") if saved else "unknown",
        "fetched": datetime.now(tz).strftime("%-I:%M:%S %p"),
    }


@st.fragment(run_every=REFRESH_SECONDS)
def dashboard():
    error, reason = False, ""
    try:
        d = load()
        st.session_state["last"] = d
    except Exception as e:
        d = st.session_state.get("last")
        error, reason = True, str(e)

    st.markdown(f'<div class="title">{TITLE}</div>', unsafe_allow_html=True)
    if d is None:
        st.markdown(f'<div class="msg">Can\'t reach file</div><div class="why">{reason}</div>',
                    unsafe_allow_html=True)
        return

    width = max(0.0, min(1.0, d["pct"])) * 100
    h = (f'<div class="big">{d["pct"]:.1%}</div>'
         f'<div class="track"><div class="fill" style="width:{width:.1f}%"></div></div>')
    if error:
        h += f'<div class="err">Connection lost \u2014 showing data from {d["changed"]}</div>'
    else:
        h += (f'<div class="status">Data last changed {d["changed"]} '
              f'&nbsp;\u00b7&nbsp; checked {d["fetched"]}</div>')
    st.markdown(h, unsafe_allow_html=True)


dashboard()
