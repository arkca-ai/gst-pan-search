"""
GST Search by PAN - Streamlit tool
Looks up all GSTINs registered against a PAN on the GST portal
(services.gst.gov.in/services/searchtpbypan) and exports them to Excel / PDF.

The GST portal requires a CAPTCHA for every search; this app shows the
portal's CAPTCHA image and you type it in, exactly as on the website.
"""

import io
import re
from datetime import datetime

import pandas as pd
import requests
import streamlit as st
from fpdf import FPDF

BASE = "https://services.gst.gov.in"
PAGE_URL = f"{BASE}/services/searchtpbypan"
CAPTCHA_URL = f"{BASE}/services/captcha"
API_URL = f"{BASE}/services/api/get/gstndtls"

PAN_RE = re.compile(r"^[A-Z]{5}[0-9]{4}[A-Z]$")

STATUS_MAP = {"A": "Active", "I": "Inactive", "C": "Cancelled", "S": "Suspended", "P": "Provisional"}

STATE_CODES = {
    "01": "Jammu and Kashmir", "02": "Himachal Pradesh", "03": "Punjab", "04": "Chandigarh",
    "05": "Uttarakhand", "06": "Haryana", "07": "Delhi", "08": "Rajasthan", "09": "Uttar Pradesh",
    "10": "Bihar", "11": "Sikkim", "12": "Arunachal Pradesh", "13": "Nagaland", "14": "Manipur",
    "15": "Mizoram", "16": "Tripura", "17": "Meghalaya", "18": "Assam", "19": "West Bengal",
    "20": "Jharkhand", "21": "Odisha", "22": "Chhattisgarh", "23": "Madhya Pradesh", "24": "Gujarat",
    "25": "Daman and Diu", "26": "Dadra and Nagar Haveli and Daman and Diu", "27": "Maharashtra",
    "28": "Andhra Pradesh (Old)", "29": "Karnataka", "30": "Goa", "31": "Lakshadweep", "32": "Kerala",
    "33": "Tamil Nadu", "34": "Puducherry", "35": "Andaman and Nicobar Islands", "36": "Telangana",
    "37": "Andhra Pradesh", "38": "Ladakh", "96": "Foreign Country", "97": "Other Territory",
    "99": "Centre Jurisdiction",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/131.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Origin": BASE,
    "Referer": PAGE_URL,
}

ERRORS = {
    "SWEB_9000": "Invalid CAPTCHA. A new CAPTCHA has been loaded - please try again.",
    "SWEB_9032": "PAN entered is invalid.",
    "SWEB_9035": "PAN entered is invalid.",
    "SWEB_9034": "PAN and CAPTCHA are mandatory.",
    "SWEB_9021": "The GST portal returned an error (SWEB_9021). Please try again later.",
    "SWEB_8000": "The GST portal is busy (SWEB_8000). Please try again later.",
}


# ---------------------------------------------------------------- portal calls
def new_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(HEADERS)
    try:
        s.get(PAGE_URL, timeout=20)  # picks up the portal's session cookies
    except requests.RequestException:
        pass
    return s


def load_captcha() -> None:
    """Fetch a fresh CAPTCHA image (bound to the session cookie)."""
    if "http" not in st.session_state:
        st.session_state.http = new_session()
    s: requests.Session = st.session_state.http
    try:
        r = s.get(CAPTCHA_URL, params={"rnd": datetime.now().timestamp()}, timeout=20)
        r.raise_for_status()
        st.session_state.captcha_img = r.content
        st.session_state.captcha_err = None
    except requests.RequestException as e:
        st.session_state.captcha_img = None
        st.session_state.captcha_err = f"Could not load CAPTCHA from the GST portal: {e}"


def search_pan(pan: str, captcha: str):
    s: requests.Session = st.session_state.http
    r = s.post(
        API_URL,
        json={"panNO": pan, "captcha": captcha},
        headers={"Content-Type": "application/json;charset=UTF-8"},
        timeout=30,
    )
    r.raise_for_status()
    return r.json()


COLS = ["PAN", "GSTIN/UIN", "GSTIN/UIN Status", "State Code", "State"]


def to_dataframe(pan: str, items: list) -> pd.DataFrame:
    rows = []
    for it in items or []:
        gstin = str(it.get("gstin", "")).strip()
        status = it.get("authStatus", "")
        code = gstin[:2] if gstin[:2].isdigit() else str(it.get("stateCd", ""))[:2]
        state = it.get("stateName") or STATE_CODES.get(code, "")
        rows.append({
            "PAN": pan,
            "GSTIN/UIN": gstin,
            "GSTIN/UIN Status": STATUS_MAP.get(status, status),
            "State Code": code,
            "State": state,
        })
    return pd.DataFrame(rows, columns=COLS)


# ---------------------------------------------------------------- exports
def _style_sheet(ws) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B5CAE6")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E3A5F")
        cell.alignment = Alignment(horizontal="left", vertical="center")
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            if cell.row > 1:
                cell.alignment = Alignment(horizontal="left")
                cell.number_format = "@"
    for col in ws.columns:
        width = max(len(str(c.value or "")) for c in col) + 5
        ws.column_dimensions[col[0].column_letter].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions  # Excel filter buttons on every column


def make_excel(df: pd.DataFrame, summary=None) -> bytes:
    out = df[COLS].copy()
    out.insert(0, "S. No.", range(1, len(out) + 1))
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        out.to_excel(xw, index=False, sheet_name="GSTIN by PAN")
        _style_sheet(xw.sheets["GSTIN by PAN"])
        if summary is not None and not summary.empty:
            summary.to_excel(xw, index=False, sheet_name="PAN Summary")
            _style_sheet(xw.sheets["PAN Summary"])
    return buf.getvalue()


def make_pdf(df: pd.DataFrame, summary=None) -> bytes:
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 15)
    pdf.set_text_color(30, 58, 95)
    pdf.cell(0, 10, "GSTIN Search Result by PAN", new_x="LMARGIN", new_y="NEXT", align="L")
    pdf.set_text_color(70, 80, 100)
    pdf.set_font("Helvetica", "", 9)
    pans = ", ".join(df["PAN"].unique())
    pdf.multi_cell(0, 5, f"PAN: {pans}", new_x="LMARGIN", new_y="NEXT", align="L")
    if summary is not None and not summary.empty:
        missing = summary[~summary["Result"].str.contains("GSTIN", na=False)]
        if not missing.empty:
            txt = "; ".join(f"{r.PAN} - {r.Result}" for r in missing.itertuples(index=False))
            pdf.multi_cell(0, 5, f"No GSTIN found: {txt}", new_x="LMARGIN", new_y="NEXT", align="L")
    pdf.cell(0, 5, f"Source: GST Portal (services.gst.gov.in) | Generated: "
                   f"{datetime.now():%d-%m-%Y %H:%M}", new_x="LMARGIN", new_y="NEXT", align="L")
    pdf.ln(3)

    cols = ["S. No.", "PAN", "GSTIN/UIN", "Status", "State Code", "State"]
    widths = [14, 28, 40, 26, 22, 60]

    def header():
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.set_fill_color(30, 58, 95)
        pdf.set_text_color(255, 255, 255)
        for c, w in zip(cols, widths):
            pdf.cell(w, 8, " " + c, border=1, align="L", fill=True)
        pdf.ln()
        pdf.set_font("Helvetica", "", 9.5)
        pdf.set_text_color(30, 43, 60)

    header()
    for i, r in enumerate(df[COLS].itertuples(index=False), start=1):
        if pdf.get_y() > 270:
            pdf.add_page()
            header()
        pdf.set_fill_color(241, 246, 252)
        vals = [str(i), *r]
        for v, w in zip(vals, widths):
            text = " " + str(v).encode("latin-1", "replace").decode("latin-1")
            pdf.cell(w, 7.5, text, border=1, align="L", fill=i % 2 == 0)
        pdf.ln()
    return bytes(pdf.output())


# ---------------------------------------------------------------- UI
import html as _html
import json as _json

import streamlit.components.v1 as components

st.set_page_config(page_title="GST Search by PAN", page_icon="🔎", layout="wide")

st.markdown(
    """
    <style>
      html {font-size: 17px;}
      .block-container {padding-top: 1.6rem; padding-bottom: 1rem; max-width: 1360px;}
      header[data-testid="stHeader"] {height: 0; background: transparent;}
      h1 {font-size: 1.9rem !important; color: #1e3a5f !important; margin-bottom: .55rem !important; padding-bottom: 0 !important;}
      div[data-testid="stWidgetLabel"] p {font-size: 1rem !important; font-weight: 600;}
      div[data-testid="stTextInput"] input, div[data-testid="stTextArea"] textarea {font-size: 1.02rem; letter-spacing: .03em;}
      div[data-testid="stCaptionContainer"] p {font-size: .92rem; color: #7a8ba3;}
      div[data-testid="stCaptionContainer"] {margin-bottom: .9rem;}
      div[data-testid="stVerticalBlockBorderWrapper"] {border-color: #c9d8ec !important; background: #fbfdff;}
      div[data-testid="stTextInput"] div[data-baseweb="input"],
      div[data-testid="stTextArea"] div[data-baseweb="textarea"] {border: 1px solid #c3d3ea; border-radius: 8px;}
      .stDownloadButton button, .stButton button[kind="secondary"] {border-color: #c3d3ea; color: #1e3a5f; background: #fff;}
      .stDownloadButton button:hover, .stButton button[kind="secondary"]:hover {border-color: #1e3a5f; color: #1e3a5f; background: #eaf1fa;}
      div[data-testid="stImage"] img {border: 1px solid #c3d3ea; border-radius: 6px;}
      div[data-testid="stVerticalBlock"] {gap: .55rem;}
      .stDownloadButton button, .stButton button {padding: .25rem .6rem; min-height: 2.2rem;}
      .stDownloadButton button p, .stButton button p {font-size: 1rem; font-weight: 600;}
      div[data-testid="stExpander"] details {border-color: #c9d8ec; border-radius: 8px;}
      div[data-testid="stExpander"] summary p {font-size: .92rem;}
      .now {background: #eaf1fa; border: 1px solid #c3d3ea; border-radius: 8px; padding: .45rem .7rem;
            color: #1e3a5f; font-size: .95rem;}
      .now b {font-family: Consolas, monospace; font-size: 1.05rem; letter-spacing: .04em;}
      .chips {display: flex; flex-wrap: wrap; gap: 6px; max-height: 150px; overflow-y: auto;}
      .chip {font-size: .78rem; border-radius: 999px; padding: 2px 9px; border: 1px solid #c3d3ea;
             background: #fff; color: #4a6283; font-family: Consolas, monospace;}
      .chip.cur {background: #1e3a5f; color: #fff; border-color: #1e3a5f;}
      .chip.ok {background: #e3f6e8; color: #18794e; border-color: #b7e4c7;}
      .chip.none, .chip.skip {background: #fff4e5; color: #9a5b00; border-color: #f5d9a8;}
      .chip.bad {background: #fde8e8; color: #b42318; border-color: #f5c2c2;}
      .empty-box {border: 1px dashed #a9c0e0; border-radius: 10px; padding: 2.5rem 1rem;
                  text-align: center; color: #5b6f8c; background: #eef4fb;}
    </style>
    """,
    unsafe_allow_html=True,
)

for k, v in {"results": pd.DataFrame(columns=COLS), "status": {}, "pans_in": ""}.items():
    if k not in st.session_state:
        st.session_state[k] = v
if "captcha_img" not in st.session_state:
    load_captcha()


# ---------------- PAN list helpers
def parse_pans(text: str):
    """PANs in the order typed; a pasted GSTIN gives its PAN. Returns (pans, invalid)."""
    pans, bad = [], []
    for tok in re.split(r"[\s,;|]+", (text or "").upper()):
        tok = tok.strip().strip("'\"")
        if not tok:
            continue
        if len(tok) == 15 and PAN_RE.match(tok[2:12]):
            tok = tok[2:12]
        if PAN_RE.match(tok):
            if tok not in pans:
                pans.append(tok)
        elif tok not in bad:
            bad.append(tok)
    return pans, bad


def current_pan():
    pans, _ = parse_pans(st.session_state.pans_in)
    return next((p for p in pans if p not in st.session_state.status), None), pans


def _load_file():
    f = st.session_state.get("upl")
    if f is None:
        return
    try:
        if f.name.lower().endswith((".xlsx", ".xls")):
            sheets = pd.read_excel(f, header=None, dtype=str, sheet_name=None)
            data = pd.concat(sheets.values()) if sheets else pd.DataFrame()
        else:
            data = pd.read_csv(f, header=None, dtype=str, sep=None, engine="python")
        text = " ".join(data.fillna("").astype(str).values.ravel())
    except Exception as e:  # noqa: BLE001
        st.session_state.msg = ("error", f"Could not read {f.name}: {e}")
        return
    found, _ = parse_pans(text)
    have, _ = parse_pans(st.session_state.pans_in)
    add = [p for p in found if p not in have]
    st.session_state.pans_in = "\n".join(have + add)
    st.session_state.msg = ("success", f"Added {len(add)} PAN(s) from {f.name}.") if add else \
        ("warning", f"No new PANs found in {f.name}.")


def _request_search():
    st.session_state.do_search = True


def _captcha_enter():
    c = (st.session_state.get("captcha_in") or "").strip()
    if re.fullmatch(r"\d{6}", c) and current_pan()[0]:
        st.session_state.do_search = True


def _skip():
    pan, _ = current_pan()
    if pan:
        st.session_state.status[pan] = ("skip", "Skipped")


def _reset_status():
    st.session_state.status = {}


def _clear_all():
    st.session_state.results = pd.DataFrame(columns=COLS)
    st.session_state.status = {}


def run_search():
    pan, pans = current_pan()
    captcha = (st.session_state.get("captcha_in") or "").strip()
    if not pans:
        return ("error", "Enter at least one valid PAN (e.g. ABCDE1234F).")
    if not pan:
        return ("info", "All PANs in the list are done. Add more PANs or click Redo.")
    if not re.fullmatch(r"\d{6}", captcha):
        return ("error", "CAPTCHA must be the 6 digits shown in the image.")
    status = st.session_state.status
    try:
        with st.spinner(f"Searching {pan} on the GST portal..."):
            resp = search_pan(pan, captcha)
        code = resp.get("errorCode")
        if code == "SWEB_9000":
            return ("error", f"Wrong CAPTCHA for {pan}. Type the new one to retry.")
        if code in ("SWEB_9032", "SWEB_9035"):
            status[pan] = ("bad", "Invalid PAN")
            msg = ("warning", f"{pan}: PAN is invalid on the GST portal.")
        elif code == "SWEB_10001":
            status[pan] = ("none", "No records")
            msg = ("warning", f"{pan}: no GSTIN found.")
        elif code:
            return ("error", ERRORS.get(code, f"GST portal error: {code}") + f" ({pan} not done - retry.)")
        else:
            new_df = to_dataframe(pan, resp.get("gstinResList", []))
            if new_df.empty:
                status[pan] = ("none", "No records")
                msg = ("warning", f"{pan}: no GSTIN found.")
            else:
                old = st.session_state.results
                st.session_state.results = pd.concat([old[old["PAN"] != pan], new_df], ignore_index=True)
                status[pan] = ("ok", f"{len(new_df)} GSTIN")
                msg = ("success", f"{pan}: found {len(new_df)} GSTIN(s).")
        nxt, _ = current_pan()
        if not nxt:
            msg = ("success", msg[1] + f"  All {len(pans)} PAN(s) done.")
        return msg
    except requests.RequestException as e:
        return ("error", f"Could not reach the GST portal: {e}")
    except ValueError:
        return ("error", "The GST portal returned an unexpected response. Please try again.")
    finally:
        st.session_state.captcha_in = ""  # each CAPTCHA works only once
        load_captcha()


# ---------------- results table (Excel-style filters, copy)
TABLE_TEMPLATE = r"""
<style>
  * {box-sizing: border-box;}
  body {margin:0; background:transparent; font-family:"Source Sans Pro","Segoe UI",sans-serif; color:#1e2b3c;}
  .wrap {border:1px solid #c3d3ea; border-radius:10px; overflow:hidden; background:#fff;}
  .bar {display:flex; justify-content:space-between; align-items:center; gap:8px;
        padding:8px 12px 8px 16px; background:#c9daf0; border-bottom:1px solid #b5cae6;}
  .bar .t {font-weight:700; color:#1e3a5f; font-size:17px;} .bar .n {color:#4a6283; font-weight:400;}
  .btn {cursor:pointer; background:#fff; color:#1e3a5f; border:1px solid #1e3a5f; border-radius:6px;
        padding:4px 12px; font-size:14px; font-weight:600;}
  .btn:hover {background:#1e3a5f; color:#fff;}
  #clr {display:none; border-color:#b42318; color:#b42318;} #clr:hover {background:#b42318; color:#fff;}
  .scroll {max-height:__MAXH__px; overflow:auto;}
  table {width:100%; border-collapse:collapse; font-size:16px;}
  th {position:sticky; top:0; background:#1e3a5f; color:#fff; font-weight:600; padding:9px 8px 9px 12px;
      text-align:left; white-space:nowrap; z-index:1;}
  th .fb {margin-left:8px; cursor:pointer; border:1px solid rgba(255,255,255,.45); background:rgba(255,255,255,.08);
          color:#fff; border-radius:4px; font-size:11px; padding:1px 5px; vertical-align:middle;}
  th .fb.on {background:#f5c542; color:#1e3a5f; border-color:#f5c542;}
  td {padding:9px 8px 9px 12px; text-align:left; border-top:1px solid #dbe5f2; background:#fff; white-space:nowrap;}
  tr:nth-child(even) td {background:#f1f6fc;}
  tr:hover td {background:#e2ecf8;}
  td.mono {font-family:Consolas,monospace; color:#1e3a5f; font-weight:700;}
  .badge {padding:2px 11px; border-radius:999px; font-size:13.5px; font-weight:600;}
  .ok {background:#e3f6e8; color:#18794e;} .bad {background:#fde8e8; color:#b42318;}
  .none td {text-align:center; color:#5b6f8c; padding:18px;}
  #pop {position:fixed; display:none; width:240px; background:#fff; border:1px solid #9fb6d6; border-radius:8px;
        box-shadow:0 8px 24px rgba(30,58,95,.25); z-index:10; font-size:14px; padding:6px 0;}
  #pop .it {padding:6px 12px; cursor:pointer;} #pop .it:hover {background:#eaf1fa;}
  #pop hr {border:0; border-top:1px solid #e1e9f4; margin:4px 0;}
  #pop input[type=text] {width:calc(100% - 20px); margin:4px 10px; padding:5px 8px; border:1px solid #c3d3ea;
        border-radius:6px; font-size:14px;}
  #pop .list {max-height:150px; overflow:auto; padding:2px 10px;}
  #pop label {display:block; padding:3px 0; white-space:nowrap; cursor:pointer;}
  #pop .act {display:flex; justify-content:flex-end; gap:6px; padding:6px 10px 2px;}
</style>
<div class="wrap">
  <div class="bar"><span class="t">__TITLE__ <span class="n" id="cnt"></span></span>
    <span><button class="btn" id="clr" title="Remove all column filters">✕ Clear filters</button>
    <button class="btn" id="copy" title="Copy the rows shown (paste into Excel / Word / email)">📋 Copy</button></span></div>
  <div class="scroll"><table><thead><tr id="hd"></tr></thead><tbody id="bd"></tbody></table></div>
</div>
<div id="pop"></div>
<script>
const H = __HEAD__, R = __ROWS__, STATUS_COL = 2, MONO = [0, 1];
let filt = {}, sort = null, openCol = null;
const pop = document.getElementById("pop");

function visible() {
  let rows = R.filter(r => Object.entries(filt).every(([c, s]) => s.has(r[c])));
  if (sort) {
    const [c, d] = sort;
    rows = rows.slice().sort((a, b) => a[c].localeCompare(b[c], undefined, {numeric: true}) * d);
  }
  return rows;
}
function draw() {
  const hd = document.getElementById("hd"); hd.innerHTML = "";
  const th0 = document.createElement("th"); th0.textContent = "S. No."; hd.appendChild(th0);
  H.forEach((h, c) => {
    const th = document.createElement("th"); th.textContent = h;
    const b = document.createElement("button");
    b.className = "fb" + (filt[c] || (sort && sort[0] === c) ? " on" : "");
    b.textContent = sort && sort[0] === c ? (sort[1] > 0 ? "▲" : "▼") : "▾";
    b.title = "Sort / filter"; b.onclick = e => { e.stopPropagation(); openPop(c, th); };
    th.appendChild(b); hd.appendChild(th);
  });
  const bd = document.getElementById("bd"); bd.innerHTML = "";
  const rows = visible();
  rows.forEach((r, i) => {
    const tr = document.createElement("tr");
    const td0 = document.createElement("td"); td0.textContent = i + 1; tr.appendChild(td0);
    r.forEach((v, c) => {
      const td = document.createElement("td");
      if (c === STATUS_COL) {
        const s = document.createElement("span");
        s.className = "badge " + (v.toLowerCase() === "active" ? "ok" : "bad"); s.textContent = v; td.appendChild(s);
      } else { td.textContent = v; if (MONO.includes(c)) td.className = "mono"; }
      tr.appendChild(td);
    });
    bd.appendChild(tr);
  });
  if (!rows.length) bd.innerHTML = '<tr class="none"><td colspan="' + (H.length + 1) + '">No rows match the filters</td></tr>';
  document.getElementById("cnt").textContent = rows.length === R.length ? "(" + R.length + ")" : "(" + rows.length + " of " + R.length + ")";
  document.getElementById("clr").style.display = Object.keys(filt).length ? "inline-block" : "none";
}
function openPop(c, th) {
  if (openCol === c && pop.style.display === "block") { closePop(); return; }
  openCol = c;
  const vals = [...new Set(R.map(r => r[c]))].sort((a, b) => a.localeCompare(b, undefined, {numeric: true}));
  const cur = filt[c];
  pop.innerHTML = "";
  const it = (txt, fn) => { const d = document.createElement("div"); d.className = "it"; d.textContent = txt; d.onclick = fn; pop.appendChild(d); };
  it("↑ Sort A to Z", () => { sort = [c, 1]; closePop(); draw(); });
  it("↓ Sort Z to A", () => { sort = [c, -1]; closePop(); draw(); });
  if (sort) it("Remove sort", () => { sort = null; closePop(); draw(); });
  pop.appendChild(document.createElement("hr"));
  const q = document.createElement("input"); q.type = "text"; q.placeholder = "Search"; pop.appendChild(q);
  const list = document.createElement("div"); list.className = "list"; pop.appendChild(list);
  const all = document.createElement("label"); const allBox = document.createElement("input"); allBox.type = "checkbox";
  all.appendChild(allBox); all.append(" (Select All)"); list.appendChild(all);
  const boxes = vals.map(v => {
    const l = document.createElement("label"); const b = document.createElement("input"); b.type = "checkbox";
    b.checked = !cur || cur.has(v); b.value = v; l.appendChild(b); l.append(" " + (v || "(Blanks)")); list.appendChild(l);
    b.onchange = sync; return [l, b];
  });
  function sync() { const shown = boxes.filter(([l]) => l.style.display !== "none"); allBox.checked = shown.every(([, b]) => b.checked); }
  allBox.onchange = () => boxes.forEach(([l, b]) => { if (l.style.display !== "none") b.checked = allBox.checked; });
  q.oninput = () => { const t = q.value.toLowerCase(); boxes.forEach(([l, b]) => { const m = b.value.toLowerCase().includes(t); l.style.display = m ? "" : "none"; b.checked = m; }); sync(); };
  sync();
  const act = document.createElement("div"); act.className = "act";
  const ok = document.createElement("button"); ok.className = "btn"; ok.textContent = "OK";
  const cl = document.createElement("button"); cl.className = "btn"; cl.textContent = "Clear";
  ok.onclick = () => { const s = new Set(boxes.filter(([, b]) => b.checked).map(([, b]) => b.value));
    if (s.size === vals.length) delete filt[c]; else filt[c] = s; closePop(); draw(); };
  cl.onclick = () => { delete filt[c]; closePop(); draw(); };
  act.append(cl, ok); pop.appendChild(act);
  const r = th.getBoundingClientRect();
  pop.style.display = "block";
  pop.style.left = Math.max(4, Math.min(r.left, window.innerWidth - 248)) + "px";
  pop.style.top = (r.bottom + 2) + "px";
  q.focus();
}
function closePop() { pop.style.display = "none"; openCol = null; }
document.addEventListener("click", e => { if (!pop.contains(e.target)) closePop(); });
document.getElementById("clr").onclick = () => { filt = {}; draw(); };
const copyBtn = document.getElementById("copy");
copyBtn.onclick = () => {
  const rows = visible();
  const data = ["S. No.\t" + H.join("\t")].concat(rows.map((r, i) => (i + 1) + "\t" + r.join("\t"))).join("\n");
  const done = () => { copyBtn.textContent = "✔ Copied " + rows.length; setTimeout(() => copyBtn.textContent = "📋 Copy", 1600); };
  const fb = () => { const t = document.createElement("textarea"); t.value = data; document.body.appendChild(t);
    t.select(); document.execCommand("copy"); t.remove(); done(); };
  if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(data).then(done, fb); else fb();
};
draw();
</script>
"""


def results_table(df: pd.DataFrame, title: str) -> None:
    rows = df[COLS].fillna("").astype(str).values.tolist()
    max_h = 520
    table_h = min(44 + 42 * len(rows), max_h)
    height = max(52 + table_h + 4, 380)  # room for the filter menu on short tables
    page = (TABLE_TEMPLATE.replace("__TITLE__", _html.escape(title))
            .replace("__MAXH__", str(max_h))
            .replace("__HEAD__", _json.dumps(COLS))
            .replace("__ROWS__", _json.dumps(rows).replace("</", "<\\/")))
    components.html(page, height=height)


def summary_frame() -> pd.DataFrame:
    pans, _ = parse_pans(st.session_state.pans_in)
    allp = pans + [p for p in st.session_state.status if p not in pans]
    return pd.DataFrame(
        [{"PAN": p, "Result": st.session_state.status.get(p, ("", "Pending"))[1]} for p in allp],
        columns=["PAN", "Result"],
    )


# ---------------- page
st.title("🔎 GST Search by PAN")
st.caption("All GSTIN/UIN registered against one or many PANs, fetched live from the GST portal.")

# run before the input boxes are drawn, so the used CAPTCHA box can be cleared
_msg = run_search() if st.session_state.pop("do_search", False) else st.session_state.pop("msg", None)

left, right = st.columns([1, 2.25], gap="large")

with left:
    with st.container(border=True):
        st.text_area("PAN(s)", key="pans_in", height=96,
                     placeholder="One per line, or separated by commas\nABCDE1234F\nPQRSX5678K",
                     help="Paste PANs (or GSTINs - their PAN is used). Duplicates are ignored.")
        with st.expander("📎 Upload PAN list (Excel / CSV)"):
            st.file_uploader("PAN list", type=["xlsx", "xls", "csv", "txt"], key="upl",
                             on_change=_load_file, label_visibility="collapsed")

        pan, pans = current_pan()
        _, invalid = parse_pans(st.session_state.pans_in)
        if invalid:
            st.caption("⚠️ Ignored (not a PAN): " + ", ".join(invalid[:8]) + (" ..." if len(invalid) > 8 else ""))
        if pans:
            done = sum(p in st.session_state.status for p in pans)
            if pan:
                st.markdown(f"<div class='now'>Now: <b>{pan}</b> &nbsp;·&nbsp; {done + 1} of {len(pans)}</div>",
                            unsafe_allow_html=True)
            else:
                st.markdown(f"<div class='now'>✔ All {len(pans)} PAN(s) done</div>", unsafe_allow_html=True)
            if len(pans) > 1:
                st.progress(done / len(pans))

        ci, cr = st.columns([3, 1], vertical_alignment="center")
        with ci:
            if st.session_state.get("captcha_img"):
                st.image(st.session_state.captcha_img, use_container_width=True)
            elif st.session_state.get("captcha_err"):
                st.error(st.session_state.captcha_err)
        with cr:
            st.button("🔄", help="Load a new CAPTCHA", on_click=load_captcha, use_container_width=True)
        st.text_input("CAPTCHA", max_chars=6, placeholder="6 digits, then Enter",
                      key="captcha_in", on_change=_captcha_enter, disabled=bool(pans) and not pan)
        b1, b2, b3 = st.columns([1.6, 1, 1])
        with b1:
            st.button("SEARCH", type="primary", use_container_width=True, on_click=_request_search,
                      disabled=bool(pans) and not pan)
        with b2:
            st.button("Skip", use_container_width=True, on_click=_skip, disabled=not pan,
                      help="Skip this PAN and move to the next")
        with b3:
            st.button("Redo", use_container_width=True, on_click=_reset_status,
                      disabled=not st.session_state.status, help="Search every PAN in the list again")

        if len(pans) > 1 or st.session_state.status:
            chips = []
            for p in pans:
                kind, label = st.session_state.status.get(p, ("cur" if p == pan else "", ""))
                tip = _html.escape(label or ("current" if p == pan else "pending"))
                chips.append(f"<span class='chip {kind}' title='{tip}'>{p}{' · ' + _html.escape(label) if label else ''}</span>")
            st.markdown(f"<div class='chips'>{''.join(chips)}</div>", unsafe_allow_html=True)

    if _msg:
        getattr(st, _msg[0])(_msg[1])

# ---------------- results panel
with right:
    df = st.session_state.results
    if df.empty:
        st.markdown(
            "<div class='empty-box'>Enter one or more PANs and the CAPTCHA, then press <b>Enter</b>.<br>"
            "Each PAN needs its own CAPTCHA - the next PAN loads automatically.<br>"
            "Results will appear here.</div>",
            unsafe_allow_html=True,
        )
    else:
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        npan = df["PAN"].nunique()
        name = df["PAN"].iloc[0] if npan == 1 else f"{npan}_PANs"
        summ = summary_frame()
        _, b1, b2, b3 = st.columns([3, 1.1, 1.1, 0.9], vertical_alignment="bottom")
        with b1:
            st.download_button("⬇ Excel", data=make_excel(df, summ), file_name=f"GSTIN_{name}_{stamp}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)
        with b2:
            st.download_button("⬇ PDF", data=make_pdf(df, summ), file_name=f"GSTIN_{name}_{stamp}.pdf",
                               mime="application/pdf", use_container_width=True)
        with b3:
            st.button("🗑 Clear", use_container_width=True, on_click=_clear_all)
        title = f"Search Result · {df['PAN'].iloc[0]}" if npan == 1 else f"Search Result · {npan} PANs"
        results_table(df, title)
