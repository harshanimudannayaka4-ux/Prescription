# =====================================================================
# Nawaloka Hospitals PLC - Doctor Performance Explorer  (Streamlit website)
#
# Run locally :  py -m streamlit run streamlit_app.py
# Deploy      :  push this file + requirements.txt (+ .streamlit/config.toml) to GitHub,
#                then create the app at share.streamlit.io  -> you get a URL.
# Data        :  upload the monthly master Excel in the sidebar, or deploy it as
#                data/master.xlsx so it opens automatically.
# Optional    :  set APP_PASSWORD in Streamlit "Secrets" to require a password.
# =====================================================================
import datetime as dt
import io, os, re
import numpy as np
import pandas as pd

_EXPL_METHODS = {"Web": "Web", "PhoneConfirm": "Phone confirmation", "Walking": "Walk-in",
                 "Webex": "Webex", "Manual": "Other (Manual)"}
_EXPL_STATUS = {"A": "Active", "CancelByHos": "Hospital cancelled", "Notcome": "Patient not attended",
                "RefundByHos": "Hospital refunded", "WebCancel": "Web cancelled",
                "PatientReturn": "Patient return"}


def _expl_doctor(name):
    s = str(name).upper().strip()
    if s in ("", "NAN", "NONE", "(BLANK)"):
        return "(blank)"
    prefix = "Dr."
    m = re.match(r"^(PROF|DR\(MRS\)|DR\(MS\)|DR)\.?\s+", s)
    if m:
        prefix = "Prof." if m[1] == "PROF" else "Dr."
        s = s[m.end():]
    def fix(w):
        if re.fullmatch(r"[A-Z](?:\.[A-Z])+\.?", w):
            return w if w.endswith(".") else w + "."
        if re.fullmatch(r"[A-Z]\.?", w):
            return w
        return w.capitalize()
    return f"{prefix} " + " ".join(fix(w) for w in s.split())


def _expl_spec(s):
    s = " ".join(str(s).split())
    if s.upper() in ("", "NAN", "NONE", "(BLANK)"):
        return "(blank)"
    keep_upper, keep_lower = {"Ent": "ENT"}, {"And", "Of"}
    return " ".join(keep_upper.get(w, w.lower() if w in keep_lower else w) for w in s.title().split())


_L_COLS = ["Appointment Date", "Hospital", "Channel Type", "Patient Name", "Doctor Code", "Doctor Name",
           "Specialization", "Status", "TXN Date", "Hospital Reference", "ECH Reference", "Booking Charge",
           "Doctor Fee Cancel", "Hospital Fee Cancel", "Doctor Fee All", "Hospital Fee All",
           "Doctor Fee Refund", "Hospital Fee Refund", "TXN Confirmed User", "Cancel Date", "Refund Date",
           "Cancel User", "Refund User", "Total", "Report Type"]
_L_TYPES = {"Transaction", "Cancellation", "Refund"}
_L_STATUS = {"A", "Active", "CancelByHos", "RefundByHos", "Notcome", "WebCancel", "PatientReturn"}


def _l_date(v):
    if v is None or v is pd.NaT or (isinstance(v, float) and np.isnan(v)):
        return pd.NaT
    if hasattr(v, "year"):
        return pd.Timestamp(v).normalize()
    if isinstance(v, (int, float, np.integer, np.floating)) and 30000 < v < 60000:
        return pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(v))
    t = str(v).strip()
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", t)
    if m:
        return pd.Timestamp(int(m[3]), int(m[2]), int(m[1]))
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", t)
    if m:
        return pd.Timestamp(int(m[1]), int(m[2]), int(m[3]))
    return pd.NaT


def _src(p):
    return io.BytesIO(p) if isinstance(p, (bytes, bytearray)) else p


def load_records_df(path):
    """Read the master workbook and return records_df (record_type, appt_date, cancel_date, refund_date ...)."""
    names = pd.ExcelFile(_src(path)).sheet_names
    sheet = "All" if "All" in names else names[0]
    raw = pd.read_excel(_src(path), sheet_name=sheet)
    vals, nc = raw.values, raw.shape[1]
    get = lambda r, i: r[i] if i < nc else np.nan
    rows, n_shift = [], 0
    for r in vals:
        sh = (get(r, 27) in _L_TYPES) or (get(r, 8) in _L_STATUS and get(r, 7) not in _L_STATUS)
        if sh:   # extra phone-number column after Patient Name pushed the values one place right
            rows.append((list(r[:4]) + list(r[5:20]) + [get(r, 20), get(r, 21), get(r, 22), get(r, 23),
                                                      get(r, 26), get(r, 27)])[:25])
            n_shift += 1
        else:
            rows.append(list(r[:25]))
    df = pd.DataFrame(rows, columns=_L_COLS)
    df["record_type"] = df["Report Type"].replace({"Cansellation": "Cancellation"})
    n_total = int((~df["record_type"].isin(_L_TYPES)).sum())
    df = df[df["record_type"].isin(_L_TYPES)].copy()          # total / blank rows dropped
    for c, new in [("Appointment Date", "appt_date"), ("Cancel Date", "cancel_date"), ("Refund Date", "refund_date")]:
        df[new] = df[c].map(_l_date)
    for c in ["Booking Charge", "Doctor Fee Cancel", "Hospital Fee Cancel", "Doctor Fee All", "Hospital Fee All",
              "Doctor Fee Refund", "Hospital Fee Refund", "Total"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in ["Hospital", "Channel Type", "Doctor Name", "Specialization", "Status"]:
        df[c] = df[c].astype("object").where(df[c].notna(), None)
    df["Status"] = df["Status"].replace({"Active": "A"})
    print(f"Loaded {len(df):,} records from '{sheet}'  (shifted rows realigned: {n_shift:,}; total/blank rows dropped: {n_total:,})")
    print(df["record_type"].value_counts().to_string())
    return df.reset_index(drop=True)



# =====================================================================
#  STREAMLIT APP  (dashboard layout: left menu, card grid, calendar, alerts)
# =====================================================================
import base64
import calendar
import functools
import html as _html
import streamlit as st
import plotly.graph_objects as go
from plotly.subplots import make_subplots

def _asset_path(name):
    """assets/<name> next to this file (or in the working folder); None when it is not there."""
    here = os.path.dirname(os.path.abspath(globals().get("__file__", "streamlit_app.py")))
    for base in (os.path.join(here, "assets"), "assets"):
        p = os.path.join(base, name)
        if os.path.exists(p):
            return p
    return None


@functools.lru_cache(maxsize=None)
def asset_b64(name):
    p = _asset_path(name)
    if p is None:
        return None
    with open(p, "rb") as fh:
        return base64.b64encode(fh.read()).decode("ascii")


st.set_page_config(page_title="Nawaloka Doctor Explorer", page_icon=_asset_path("logo.png") or "🩺",
                   layout="wide", initial_sidebar_state="expanded")

INK, MUTED = "#1B2B34", "#7B8A94"
G1, G2, G3 = "#2B7A6B", "#6CC0AA", "#DCEFEA"          # dark / mid / pale green
BLUE, ORANGE, PURPLE, RED, GREY = "#1E88E5", "#FB8C00", "#7E57C2", "#D32F2F", "#94A3B8"
C_ACT, C_CAN, C_REF = G1, ORANGE, PURPLE              # active / cancellations / refunds
SEQ = [G1, BLUE, PURPLE, ORANGE, G2, INK]
CHANNEL_COLORS = {"Web": "#2B7A6B", "Walk-in": "#1E88E5", "Phone confirmation": "#6CC0AA",
                  "Webex": "#0B5FA5", "Other (Manual)": "#94A3B8", "(blank)": "#CBD5DC"}
PAL = [G1, G2, BLUE, GREY, "#F2B705", PURPLE, "#0B5FA5"]
SUMCOLS = ["book", "act", "can", "ref", "gh", "ch", "rh", "gd", "cd", "rd"]
CFG = {"displayModeBar": False}
DEFAULT_HOSPITAL = "23 Nawaloka Hospital Colombo"
BUNDLED = ["data/master.xlsx", "master.xlsx", "data/nov master excel.xlsx"]
NAV = ["Dashboard", "Doctor-wise", "Doctor profile", "Speciality-wise", "Speciality Insights", "Compare doctors",
       "Notes & reports"]
NAV_ICONS = {"Dashboard": ":material/dashboard:", "Doctor-wise": ":material/groups:",
             "Doctor profile": ":material/person:", "Speciality-wise": ":material/category:",
             "Speciality Insights": ":material/insights:",
             "Compare doctors": ":material/compare_arrows:", "Notes & reports": ":material/description:"}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.markdown("""
<style>
.stApp{background:#F4F7F7}
.block-container{padding:3.6rem 2.2rem 3rem 2.2rem;max-width:1560px}
footer{visibility:hidden}
[data-testid="stToolbar"],[data-testid="stDecoration"],#MainMenu{display:none !important}
header[data-testid="stHeader"]{background:transparent}
/* ---------- sidebar ---------- */
section[data-testid="stSidebar"]{background:#FFFFFF;border-right:1px solid #E6ECEC}
section[data-testid="stSidebar"] .block-container{padding-top:1rem}
.brand{display:flex;align-items:center;gap:10px;margin:2px 0 14px}
.brand .logo{width:38px;height:38px;border-radius:11px;background:#2B7A6B;color:#fff;font-weight:800;
             display:flex;align-items:center;justify-content:center;font-size:1.2rem}
.brand img{height:40px;width:auto}
.brand .bn{font-weight:800;color:#2B7A6B;font-size:1.05rem;line-height:1.1}
.brand .bs{font-size:.72rem;color:#7B8A94}
section[data-testid="stSidebar"] .stButton > button{width:100%;justify-content:flex-start;gap:.5rem;
    border-radius:12px;padding:.55rem .9rem;font-weight:600;border:1px solid #E6ECEC;background:#fff;color:#1B2B34}
section[data-testid="stSidebar"] .stButton > button p{color:inherit;margin:0;text-align:left}
section[data-testid="stSidebar"] .stButton > button > div,
section[data-testid="stSidebar"] .stButton > button [data-testid="stMarkdownContainer"]{justify-content:flex-start !important;text-align:left}
section[data-testid="stSidebar"] .stButton{width:100%}
section[data-testid="stSidebar"] .stButton > button:hover{border-color:#2B7A6B;color:#2B7A6B}
section[data-testid="stSidebar"] .stButton > button[kind="primary"],
section[data-testid="stSidebar"] .stButton > [data-testid="stBaseButton-primary"]{background:#2B7A6B;
    border-color:#2B7A6B;color:#fff}
section[data-testid="stSidebar"] .stButton > button[kind="primary"]:hover,
section[data-testid="stSidebar"] .stButton > [data-testid="stBaseButton-primary"]:hover{color:#fff;background:#236858}
section[data-testid="stSidebar"] .stElementContainer{margin-bottom:-.35rem}
.st-key-signout button{color:#D32F2F !important;border:1px solid #F2B8B8 !important;background:#fff !important}
.st-key-signout button:hover{background:#FDF1F1 !important}
.fl{font-size:.875rem;color:#31333F;margin-bottom:.3rem}
.perchip{background:#F1F8F6;border:1px solid #D9EAE5;color:#2B7A6B;border-radius:10px;padding:.48rem .8rem;
         font-size:.88rem;font-weight:600}
.tile .tt{font-weight:700;color:#1B2B34;font-size:.98rem}.tile .ts{color:#7B8A94;font-size:.78rem;
         min-height:34px;margin:2px 0 6px}
.side-h{font-size:.7rem;font-weight:700;letter-spacing:.08em;color:#9AA7B0;text-transform:uppercase;margin:16px 0 4px}
.me{display:flex;align-items:center;gap:10px;background:#F4F7F7;border-radius:12px;padding:10px 14px;margin-top:12px;margin-bottom:.9rem}
.me .a{width:34px;height:34px;border-radius:9px;background:#2B7A6B;color:#fff;font-weight:700;
       display:flex;align-items:center;justify-content:center;font-size:.8rem}
.me b{display:block;font-size:.82rem;color:#1B2B34}.me span{font-size:.7rem;color:#7B8A94}
/* ---------- cards ---------- */
div[data-testid="stVerticalBlockBorderWrapper"]{background:#fff;border:1px solid #E6ECEC !important;
    border-radius:16px !important;box-shadow:0 1px 4px rgba(20,60,50,.06)}
div[data-baseweb="select"] > div{border-radius:12px}
[data-testid="stColumn"]:has(.phr) [data-testid="stVerticalBlock"],[data-testid="column"]:has(.phr) [data-testid="stVerticalBlock"]{
    align-items:flex-end}
[data-testid="stColumn"]:has(.phr) [data-testid="stElementContainer"]:has([data-testid="stDownloadButton"]),
[data-testid="stColumn"]:has(.phr) .stDownloadButton,[data-testid="column"]:has(.phr) .stDownloadButton{
    margin-left:auto;display:flex;justify-content:flex-end}
[data-testid="stColumn"]:has(.phr) [data-testid="stSelectbox"]{width:100%}
[data-testid="stElementContainer"]:has(.phr),.element-container:has(.phr){display:none}
.ph h2{margin:0;font-size:1.6rem;color:#1B2B34;font-weight:800}
.ph p{margin:2px 0 8px;color:#7B8A94;font-size:.88rem}
.kpi{background:#fff;border:1px solid #E6ECEC;border-radius:16px;padding:14px 16px;min-height:118px;
     box-shadow:0 1px 4px rgba(20,60,50,.06);margin-bottom:12px}
.kpi .l{font-size:.8rem;color:#5B6B76;font-weight:600}
.kpi .vrow{display:flex;align-items:center;gap:10px;margin:2px 0 4px}
.kpi .v{font-size:1.7rem;font-weight:800;color:#1B2B34;line-height:1.2}
.kpi .s{font-size:.74rem;color:#2B7A6B}
.pill{font-size:.72rem;font-weight:700;border-radius:8px;padding:2px 8px}
.pill.good{background:#DDF3E8;color:#1E8E5A}.pill.bad{background:#FDE3E3;color:#C62828}
.pill.flat{background:#ECEFF1;color:#607D8B}
.ctitle{font-weight:700;color:#1B2B34;font-size:1.02rem}.csub{color:#7B8A94;font-size:.78rem;margin-bottom:6px}
.alert{display:flex;gap:8px;background:#EAF5F2;border-radius:10px;padding:9px 11px;font-size:.82rem;
       color:#1B2B34;margin-bottom:8px;line-height:1.35}
.alert i{font-style:normal;color:#2B7A6B;font-weight:800}
.stat{display:flex;justify-content:space-between;align-items:center;border:1px solid #E6ECEC;border-radius:10px;
      padding:9px 12px;margin-bottom:8px;font-size:.84rem;color:#1B2B34}
.stat b{color:#2B7A6B;font-size:1rem}
.drow{display:flex;align-items:center;gap:12px;padding:9px 2px;border-bottom:1px solid #EEF2F2}
.drow:last-child{border-bottom:none}
.av{min-width:36px;height:36px;border-radius:50%;background:#DCEFEA;color:#2B7A6B;font-weight:700;
    display:flex;align-items:center;justify-content:center;font-size:.8rem}
.av.lg{min-width:56px;height:56px;font-size:1.1rem;background:#2B7A6B;color:#fff}
.di{flex:1;line-height:1.25}.di b{display:block;font-size:.88rem;color:#1B2B34}
.di span{font-size:.74rem;color:#7B8A94}
.dn{text-align:right;font-weight:700;color:#1B2B34;font-size:.95rem;min-width:62px;line-height:1.1}
.dn span{display:block;font-size:.66rem;color:#7B8A94;font-weight:500}
.bd{font-size:.7rem;font-weight:700;border-radius:7px;padding:3px 9px;white-space:nowrap}
.bd.g{background:#DDF3E8;color:#1E8E5A}.bd.a{background:#FFF1D6;color:#B26A00}
.bd.r{background:#FDE3E3;color:#C62828}.bd.n{background:#ECEFF1;color:#607D8B}
.phead{display:flex;align-items:center;gap:16px;padding:4px 2px}
.phead .pn{font-size:1.25rem;font-weight:800;color:#1B2B34}.phead .ps{color:#7B8A94;font-size:.88rem}
.chip{display:inline-block;background:#E6F3EF;color:#2B7A6B;border-radius:999px;padding:3px 12px;
      font-size:.78rem;margin:6px 6px 0 0;font-weight:700}
.cal table{width:100%;border-collapse:separate;border-spacing:2px;text-align:center;table-layout:fixed}
.cal th{font-size:.6rem;color:#9AA7B0;font-weight:700;padding:4px 0}
.cal td{font-size:.8rem;color:#1B2B34;padding:0;height:34px;position:relative}
.cal td span{display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;border-radius:50%}
.cal td.sel span{background:#2B7A6B;color:#fff;font-weight:700}
.cal td.rng span{background:#DCEFEA}
.cal td.hd:after{content:"";position:absolute;bottom:0;left:50%;width:4px;height:4px;margin-left:-2px;
                 border-radius:50%;background:#6CC0AA}
.calh{text-align:center;font-weight:700;color:#1B2B34;margin-bottom:6px}
button[data-baseweb="tab"]{font-weight:600}
.sec{font-size:1.05rem;font-weight:700;color:#1B2B34;margin:.5rem 0 .3rem}
[data-testid="stMain"] .stButton > button[kind="tertiary"],[data-testid="stMain"] [data-testid="stBaseButton-tertiary"]{
    color:#2B7A6B;font-weight:600;padding:.25rem 0;text-align:left;justify-content:flex-start}
[data-testid="stMain"] [data-testid="stBaseButton-tertiary"]:hover{color:#0F4037;text-decoration:underline;background:transparent}
</style>""", unsafe_allow_html=True)


# ------------------------------------------------------------------ helpers
def nf(x):
    return f"{int(round(float(x))):,}"


def rs(x):
    return "Rs. " + nf(x)


def pc(a, b):
    return f"{a / b * 100:.1f}%" if b else "–"


def esc(x):
    return _html.escape(str(x))


def card():
    try:
        return st.container(border=True)
    except TypeError:
        return st.container()


def section(title):
    st.markdown(f'<div class="sec">{esc(title)}</div>', unsafe_allow_html=True)


def ctitle(title, sub=""):
    st.markdown(f'<div class="ctitle">{esc(title)}</div><div class="csub">{esc(sub)}</div>', unsafe_allow_html=True)


def page_head(title, sub):
    left, right = st.columns([3, 2])
    left.markdown(f'<div class="ph"><h2>{esc(title)}</h2><p>{esc(sub)}</p></div>', unsafe_allow_html=True)
    right.markdown('<span class="phr"></span>', unsafe_allow_html=True)
    return right


def brand_html(sub="Doctor Explorer"):
    mark = asset_b64("logo.png")
    icon = (f'<img alt="Nawaloka" src="data:image/png;base64,{mark}">' if mark else '<div class="logo">N</div>')
    return (f'<div class="brand">{icon}<div><div class="bn">Nawaloka</div>'
            f'<div class="bs">{esc(sub)}</div></div></div>')


def initials(name):
    n = str(name)
    while re.match(r"^(prof|dr|mrs|mr|ms|miss)\.?\s+", n, re.I):
        n = re.sub(r"^(prof|dr|mrs|mr|ms|miss)\.?\s+", "", n, flags=re.I)
    w = [x for x in n.split() if x and x[0].isalpha()]
    if not w:
        return "?"
    return (w[0][0] + (w[-1][0] if len(w) > 1 else "")).upper()


def style(fig, h=380, legend=True):
    fig.update_layout(template="plotly_white", height=h, margin=dict(l=10, r=10, t=44, b=10),
                      paper_bgcolor="white", plot_bgcolor="white",
                      font=dict(family="Inter, Segoe UI, Arial, sans-serif", size=13, color=INK),
                      showlegend=legend, legend=dict(orientation="h", y=-0.18),
                      title=dict(font=dict(size=14, color=INK), x=0.01))
    return fig


def show(fig):
    try:
        st.plotly_chart(fig, width="stretch", config=CFG)
    except TypeError:                       # older Streamlit
        st.plotly_chart(fig, use_container_width=True, config=CFG)


def show_df(df, **kw):
    try:
        return st.dataframe(df, width="stretch", hide_index=True, **kw)
    except TypeError:
        return st.dataframe(df, use_container_width=True, hide_index=True, **kw)


# colours per series: (normal, dark for the selected day(s), light for the other days)
SERIES = {"act": (G1, "#0F4037", "#B7D9D1"), "can": (ORANGE, "#B35F00", "#FDD9AE"),
          "ref": (PURPLE, "#4B2F8A", "#D3C8EE"), "nh": (G1, "#0F4037", "#B7D9D1"),
          "nd": (G2, "#3E9C86", "#DDF0EA")}


def day_colors(idx, d0, d1, series):
    """Bar colours: selected day(s) dark, the rest light. Everything normal when all days are selected."""
    base, dark, light = SERIES[series]
    if d0 <= idx.min() and d1 >= idx.max():
        return base
    return [dark if d0 <= x <= d1 else light for x in idx]


def add_net(t):
    t = t.copy()
    t["net"] = t["book"] - t["can"] - t["ref"]
    t["nh"] = t["gh"] - t["ch"] - t["rh"]
    t["nd"] = t["gd"] - t["cd"] - t["rd"]
    return t


def window_totals(df, a, b):
    sub = df[(df["date"] >= a) & (df["date"] <= b)]
    return add_net(sub[SUMCOLS].sum().to_frame().T).iloc[0]


def rank_range(label, total, default):
    """Type the first and last rank to show (1 = best). Returns (first, last)."""
    if total <= 1:
        return 1, max(total, 1)
    st.markdown(f'<div class="fl">{esc(label)} <span style="color:#7B8A94">(1 – {total})</span></div>',
                unsafe_allow_html=True)
    a, b = st.columns(2)
    lo = a.number_input("From rank", min_value=1, max_value=total, value=1, step=1)
    hi = b.number_input("To rank", min_value=1, max_value=total, value=min(default, total), step=1)
    lo, hi = int(min(max(lo, 1), total)), int(min(max(hi, 1), total))
    return (lo, hi) if lo <= hi else (hi, lo)


def to_excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, d in sheets.items():
            d.to_excel(xw, sheet_name=name[:31], index=False)
    return buf.getvalue()


def trend_chart(d, d0, d1):
    """Three separate bar charts (own scale each) sharing one date axis; selected day(s) in dark colour."""
    f = make_subplots(rows=3, cols=1, shared_xaxes=True, vertical_spacing=0.09, row_heights=[0.4, 0.3, 0.3],
                      subplot_titles=("Active bookings", "Cancellations", "Refunds"))
    for i, (col, name) in enumerate([("act", "Active bookings"), ("can", "Cancellations"), ("ref", "Refunds")],
                                    start=1):
        f.add_trace(go.Bar(x=d.index, y=d[col], name=name, marker_color=day_colors(d.index, d0, d1, col)),
                    row=i, col=1)
    f.update_yaxes(rangemode="tozero", gridcolor="#E8EEF0")
    f.update_xaxes(tickformat="%d %b", gridcolor="#EEF2F3")
    f.update_layout(hovermode="x unified", bargap=0.25)
    f = style(f, 640, False)
    f.update_layout(margin=dict(l=10, r=10, t=40, b=10))
    return f


def show_trend(d, d0, d1):
    show(trend_chart(d, d0, d1))
    full = d0 <= d.index.min() and d1 >= d.index.max()
    st.caption("All days are selected." if full else "The dark bars are the selected day(s).")


def fee_chart(d, d0, d1, highlight=True, h=340):
    """Grouped bars of net hospital and consultant fees; selected day(s) dark."""
    f = go.Figure()
    for col, name in (("nh", "Net hospital fee"), ("nd", "Net consultant fee")):
        f.add_trace(go.Bar(x=d.index, y=d[col], name=name, showlegend=False,
                           marker_color=day_colors(d.index, d0, d1, col) if highlight else SERIES[col][0]))
        f.add_trace(go.Bar(x=[None], y=[None], name=name, marker_color=SERIES[col][0]))   # clean legend swatch
    f.update_layout(barmode="group", bargap=0.25, hovermode="x unified",
                    yaxis=dict(tickformat=",d", rangemode="tozero", gridcolor="#E8EEF0"),
                    xaxis=dict(tickformat="%d %b"))
    return style(f, h)


def donut(series, title, h=380, centre="Bookings"):
    """Donut with the count and the percentage on every slice and the total in the middle."""
    names = [str(n) for n in series.index]
    colours = [CHANNEL_COLORS.get(n, PAL[i % len(PAL)]) for i, n in enumerate(names)]
    f = go.Figure(go.Pie(labels=names, values=[int(v) for v in series.values], hole=.62, sort=False,
                         marker=dict(colors=colours, line=dict(color="white", width=2)),
                         texttemplate="<b>%{label}</b><br>%{value:,} · %{percent:.1%}",
                         textposition="outside", automargin=True,
                         hovertemplate="%{label}<br>%{value:,} bookings (%{percent:.1%})<extra></extra>"))
    f.add_annotation(text=f"<b>{int(series.sum()):,}</b><br>{esc(centre)}", x=0.5, y=0.5, showarrow=False,
                     font=dict(size=17, color=INK))
    f.update_layout(title=title)
    return style(f, h, False)


def hbar(names, values, title, colour, h=None):
    f = go.Figure(go.Bar(x=values, y=names, orientation="h", text=values, marker_color=colour))
    f.update_traces(textposition="outside", cliponaxis=False)
    f.update_layout(title=title, xaxis_title=None, yaxis_title=None, yaxis=dict(automargin=True))
    return style(f, h or max(340, 26 * len(names) + 100), False)


def calendar_html(d0, d1, with_data):
    y, m = d1.year, d1.month
    weeks = calendar.Calendar(firstweekday=6).monthdatescalendar(y, m)
    rows = ""
    for w in weeks:
        tds = ""
        for day in w:
            if day.month != m:
                tds += "<td></td>"
                continue
            ts, cls = pd.Timestamp(day), []
            if d0 <= ts <= d1:
                if d0 == d1 or ts == d0 or ts == d1:
                    cls.append("sel")
                elif (d1 - d0).days <= 13:          # only tint short ranges; long ranges stay clean
                    cls.append("rng")
            if ts in with_data:
                cls.append("hd")
            tds += f'<td class="{" ".join(cls)}"><span>{day.day}</span></td>'
        rows += f"<tr>{tds}</tr>"
    head = "".join(f"<th>{n}</th>" for n in ["SUN", "MON", "TUE", "WED", "THU", "FRI", "SAT"])
    return (f'<div class="cal"><div class="calh">{calendar.month_name[m]} {y}</div>'
            f"<table><tr>{head}</tr>{rows}</table></div>")



# ------------------------------------------------------------------ login page
LOGIN_CSS = """
<style>
.stApp{background:linear-gradient(180deg,#E7F3F0 0%,#F6FAF9 50%,#FFFFFF 100%)}
[data-testid="stSidebar"],[data-testid="stSidebarCollapsedControl"],[data-testid="collapsedControl"]{display:none}
.block-container{max-width:1240px;padding-top:.8rem}
.lnav{display:flex;align-items:center;justify-content:space-between;padding:6px 4px 18px}
.lnav .pill{background:#fff;border:1px solid #D5E6E1;color:#2B7A6B;border-radius:999px;padding:7px 16px;
            font-size:.82rem;font-weight:700}
.eyebrow{display:inline-block;background:#DCEFEA;color:#2B7A6B;border-radius:999px;padding:5px 14px;
         font-size:.8rem;font-weight:700;margin-top:26px}
.lh1{font-size:3rem;font-weight:800;color:#12332D;line-height:1.08;margin:16px 0 10px;letter-spacing:-.5px}
.lead{color:#51646B;font-size:1.02rem;line-height:1.55;max-width:520px;margin-bottom:18px}
div[data-testid="stForm"]{background:#fff;border:1px solid #E1ECE9 !important;border-radius:16px;padding:20px 22px;
    box-shadow:0 8px 26px rgba(20,60,50,.09);max-width:470px}
div[data-testid="stForm"] input{border-radius:10px}
.heroimg{width:100%;height:560px;object-fit:cover;object-position:50% 30%;border-radius:22px;
         box-shadow:0 14px 40px rgba(20,60,50,.18);margin-top:12px;display:block}
.heroph{height:560px;border-radius:22px;margin-top:12px;background:linear-gradient(135deg,#2B7A6B,#6CC0AA);
         color:#fff;display:flex;align-items:center;justify-content:center;font-weight:800;font-size:1.6rem}
.lnav img.full{height:88px;width:auto}
.feat{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-top:26px;background:#fff;
      border:1px solid #E1ECE9;border-radius:18px;padding:18px 20px;box-shadow:0 4px 18px rgba(20,60,50,.06)}
.feat .f{display:flex;gap:12px;align-items:flex-start;border-right:1px solid #EEF3F1;padding-right:10px}
.feat .f:last-child{border-right:none}
.feat .ic{min-width:42px;height:42px;border-radius:50%;background:#E6F3EF;display:flex;align-items:center;
          justify-content:center;font-size:1.15rem}
.feat b{display:block;color:#12332D;font-size:.92rem}.feat span{color:#6B7D84;font-size:.78rem;line-height:1.35}
@media (max-width:900px){.feat{grid-template-columns:1fr 1fr}.lh1{font-size:2.2rem}}
</style>"""

def login_nav():
    full = asset_b64("logo.png")
    left = (f'<img class="full" alt="Nawaloka Hospitals PLC Colombo" src="data:image/png;base64,{full}">' if full else
            '<div class="brand" style="margin:0"><div class="logo">N</div><div><div class="bn">Nawaloka</div>'
            '<div class="bs">HOSPITALS PLC</div></div></div>')
    return f'<div class="lnav">{left}<div class="pill">🔒 Secure staff access</div></div>'


LOGIN_HERO = ('<div class="eyebrow">Doctor Performance Explorer</div>'
              '<div class="lh1">Insight Into Every<br>Doctor, Every Day</div>'
              '<div class="lead">Doctor-wise and speciality-wise bookings, cancellations, refunds and fees '
              'for Nawaloka Hospitals PLC – all in one dashboard.</div>')

LOGIN_FEATURES = ('<div class="feat">'
                  '<div class="f"><div class="ic">👨‍⚕️</div><div><b>Doctor-wise insights</b>'
                  '<span>Bookings, cancellations and refunds for every doctor</span></div></div>'
                  '<div class="f"><div class="ic">🏷️</div><div><b>Speciality analytics</b>'
                  '<span>Compare departments side by side</span></div></div>'
                  '<div class="f"><div class="ic">💰</div><div><b>Fee tracking</b>'
                  '<span>Net hospital and consultant fees by day</span></div></div>'
                  '<div class="f"><div class="ic">🔒</div><div><b>Secure access</b>'
                  '<span>Signed-in staff only</span></div></div></div>')


def login_page(secret_pw, secret_user):
    st.markdown(LOGIN_CSS, unsafe_allow_html=True)
    st.markdown(login_nav(), unsafe_allow_html=True)
    left, right = st.columns([1, 1.1], gap="large")
    with left:
        st.markdown(LOGIN_HERO, unsafe_allow_html=True)
        with st.form("login_form"):
            st.markdown("**Sign in to your account**")
            user = st.text_input("Username", placeholder="Enter your username") if secret_user else ""
            pw_in = st.text_input("Password", type="password", placeholder="Enter your password")
            submitted = st.form_submit_button("Sign in", type="primary")
        if submitted:
            ok = (pw_in == secret_pw) and (not secret_user or
                                          str(user).strip().lower() == str(secret_user).strip().lower())
            if ok:
                st.session_state["auth"] = True
                st.session_state["user"] = str(secret_user) if secret_user else "Admin User"
                st.rerun()
            else:
                st.error("Incorrect username or password." if secret_user else "Incorrect password.")
        st.caption("Forgot your password? Please contact the data team.")
    with right:
        photo = asset_b64("hospital.jpg")
        if photo:
            st.markdown(f'<img class="heroimg" alt="Nawaloka Hospitals PLC Colombo" '
                        f'src="data:image/jpeg;base64,{photo}">', unsafe_allow_html=True)
        else:
            st.markdown('<div class="heroph">NAWALOKA HOSPITALS PLC · COLOMBO</div>', unsafe_allow_html=True)
    st.markdown(LOGIN_FEATURES, unsafe_allow_html=True)
    st.stop()



# --------------------------------------------------------------- data layer
@st.cache_data(show_spinner="Loading…")
def load_events(file_bytes):
    """Excel bytes -> one row per record with its own event date (booking / cancel / refund)."""
    df = load_records_df(file_bytes)
    df["Hospital"] = df["Hospital"].astype(str).str.strip()
    t = df["record_type"].map({"Transaction": 0, "Cancellation": 1, "Refund": 2}).astype(int)
    ev = pd.to_datetime(df["appt_date"].where(t == 0, df["cancel_date"].where(t == 1, df["refund_date"])))
    dropped = {k: int(((t == v) & ev.isna()).sum()) for k, v in
               {"Transaction": 0, "Cancellation": 1, "Refund": 2}.items()}
    keep = ev.notna()
    df, t, ev = df[keep], t[keep], ev[keep].dt.normalize()
    tv = t.values

    def num(c):
        return pd.to_numeric(df[c], errors="coerce").fillna(0)
    hf = np.select([tv == 0, tv == 1, tv == 2],
                   [num("Hospital Fee All"), num("Hospital Fee Cancel").abs(), num("Hospital Fee Refund").abs()])
    cf = np.select([tv == 0, tv == 1, tv == 2],
                   [num("Doctor Fee All"), num("Doctor Fee Cancel").abs(), num("Doctor Fee Refund").abs()])

    raw_doc = df["Doctor Name"].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    raw_doc = raw_doc.where(~raw_doc.str.upper().isin(["", "NAN", "NONE"]), "(blank)")
    dmap = {n: _expl_doctor(n) for n in raw_doc.unique()}
    ch = df["Channel Type"].astype(str).str.strip().where(df["Channel Type"].notna(), "(blank)")
    st_raw = df["Status"].astype(str).str.strip().where(df["Status"].notna(), "(blank)")

    out = pd.DataFrame({
        "date": ev.values, "t": tv, "hospital": df["Hospital"].values,
        "doctor": raw_doc.map(dmap).values, "spec": df["Specialization"].map(_expl_spec).values,
        "code": df["Doctor Code"].astype(str).values,
        "channel": ch.map(lambda v: _EXPL_METHODS.get(v, v)).values,
        "status": st_raw.map(lambda v: _EXPL_STATUS.get(v, v)).values,
    })
    out["book"] = (tv == 0).astype(int)
    out["act"] = ((tv == 0) & (st_raw.values == "A")).astype(int)
    out["can"] = (tv == 1).astype(int)
    out["ref"] = (tv == 2).astype(int)
    for name, k, arr in [("gh", 0, hf), ("ch", 1, hf), ("rh", 2, hf), ("gd", 0, cf), ("cd", 1, cf), ("rd", 2, cf)]:
        out[name] = np.where(tv == k, arr, 0)
    info = out.groupby("doctor").agg(spec=("spec", lambda s: s.value_counts().index[0]),
                                     code=("code", lambda s: ", ".join(pd.unique(s)[:3])))
    out["spec"] = out["doctor"].map(info["spec"])          # one speciality per doctor
    return out, info, dropped



# ------------------------------------------------------------------- access
def _secret(name):
    try:
        return st.secrets.get(name)
    except Exception:
        return None


SECRET_PW, SECRET_USER = _secret("APP_PASSWORD"), _secret("APP_USER")
PROTECTED = bool(SECRET_PW)
if PROTECTED and not st.session_state.get("auth"):
    login_page(SECRET_PW, SECRET_USER)          # draws the sign-in page, then stops


# ------------------------------------------------------------------ sidebar
st.session_state.setdefault("view", "Dashboard")


def _go(v):
    st.session_state["view"] = v


def _signout():
    st.session_state["auth"] = False


def nav_button(label):
    kw = dict(icon=NAV_ICONS[label], key=f"nav_{label}", on_click=_go, args=(label,),
              type="primary" if st.session_state.get("view") == label else "secondary")
    try:
        st.sidebar.button(label, width="stretch", **kw)
    except TypeError:                           # older Streamlit
        st.sidebar.button(label, use_container_width=True, **kw)


sb = st.sidebar
sb.markdown(brand_html(), unsafe_allow_html=True)
for _label in NAV:
    nav_button(_label)
view = st.session_state["view"]

has_bundled = any(os.path.exists(p) for p in BUNDLED)
with sb.expander("📁  Data source", expanded=not has_bundled):
    upload = st.file_uploader("Master Excel workbook", type=["xlsx", "xlsm"], label_visibility="collapsed",
                              help="Upload this month's master Excel. If a file named data/master.xlsx is "
                                   "deployed with the app it is used automatically.")

uname = st.session_state.get("user") or "Admin User"
sb.markdown(f'<div class="me"><div><b>{esc(uname)}</b>'
            f'<span>Nawaloka Hospitals PLC</span></div></div>', unsafe_allow_html=True)
if PROTECTED:
    sb.button("Sign out", icon=":material/logout:", key="signout", on_click=_signout)

data_bytes, source_name = None, None
if upload is not None:
    data_bytes, source_name = upload.getvalue(), upload.name
else:
    for p in BUNDLED:
        if os.path.exists(p):
            with open(p, "rb") as fh:
                data_bytes, source_name = fh.read(), os.path.basename(p)
            break
if data_bytes is None:
    st.markdown('<div class="ph"><h2>Dashboard</h2><p>Open <b>Data source</b> in the left menu and upload the '
                'monthly master Excel to begin.</p></div>', unsafe_allow_html=True)
    st.stop()

try:
    EV, INFO, DROPPED = load_events(data_bytes)
except Exception as e:
    st.error(f"Could not read this workbook: {e}")
    st.stop()


# ------------------------------------------------- search bar + filter bar
ALL_SPEC, ALL_DOC = "All specialities", "All doctors"


def _doc_picked():
    """Choosing a doctor in the top bar opens that doctor's profile."""
    if st.session_state.get("f_doc") not in (None, ALL_DOC):
        st.session_state["view"] = "Doctor profile"


def _step(n, lo, hi):
    st.session_state["day"] = min(max(st.session_state["day"] + dt.timedelta(days=n), lo), hi)


top_search = st.container()      # filled after the filters are known
top_filters = st.container()

MODES = ["Full period", "Day", "Last 7 days", "Custom range"]
hospitals = sorted(EV["hospital"].unique())
options = ["All locations"] + hospitals
with top_filters:
    with card():
        fc1, fc2, fc3 = st.columns([1.5, 1.2, 2.3])
        hosp = fc1.selectbox("Hospital", options,
                             index=options.index(DEFAULT_HOSPITAL) if DEFAULT_HOSPITAL in options else 0)
        scope_h = EV if hosp == "All locations" else EV[EV["hospital"] == hosp]
        if scope_h.empty:
            st.warning("No records for this hospital.")
            st.stop()
        dmin, dmax = scope_h["date"].min(), scope_h["date"].max()
        book_dates = scope_h.loc[scope_h["t"] == 0, "date"]
        dday = book_dates.max() if len(book_dates) else dmax
        mode = fc2.selectbox("Period", MODES)
        if mode == "Day":
            lo, hi = dmin.date(), dmax.date()
            cur = st.session_state.get("day")
            if cur is None or not (lo <= cur <= hi):
                st.session_state["day"] = min(max(dday.date(), lo), hi)
            with fc3:
                st.markdown('<div class="fl">Date</div>', unsafe_allow_html=True)
                n1, n2, n3 = st.columns([1, 3, 1])
                n1.button("◀", on_click=_step, args=(-1, lo, hi), key="day_prev")
                pick = n2.date_input("Date", min_value=lo, max_value=hi, key="day", label_visibility="collapsed")
                n3.button("▶", on_click=_step, args=(1, lo, hi), key="day_next")
            d0 = d1 = pd.Timestamp(pick)
        elif mode == "Custom range":
            start = max(dmin, dday - pd.Timedelta(days=6))
            pick = fc3.date_input("Date range", value=(start.date(), dday.date()),
                                  min_value=dmin.date(), max_value=dmax.date())
            if isinstance(pick, (tuple, list)) and len(pick) == 2:
                d0, d1 = pd.Timestamp(pick[0]), pd.Timestamp(pick[1])
            else:
                d0 = d1 = pd.Timestamp(pick[0] if isinstance(pick, (tuple, list)) else pick)
        else:
            if mode == "Last 7 days":
                d1 = dday
                d0 = max(dmin, d1 - pd.Timedelta(days=6))
            else:
                d0, d1 = dmin, dmax
            fc3.markdown(f'<div class="fl">Dates</div><div class="perchip">📅 {d0:%d %b %Y} – {d1:%d %b %Y}</div>',
                         unsafe_allow_html=True)

# Where the search card is drawn (change the tuple to add or remove a tab):
#   SEARCH_BOTH tabs -> Speciality box + Doctor box;  Doctor profile -> Doctor box only;  every other tab -> none.
SEARCH_BOTH = ("Doctor-wise", "Speciality Insights")
mode = "both" if view in SEARCH_BOTH else ("doc" if view == "Doctor profile" else None)

spec_opts = [ALL_SPEC] + sorted(scope_h["spec"].unique())
if st.session_state.get("f_spec") not in spec_opts:
    st.session_state["f_spec"] = ALL_SPEC
sel_spec = st.session_state["f_spec"] if mode == "both" else ALL_SPEC     # hidden filter is never applied
scope = scope_h if sel_spec == ALL_SPEC else scope_h[scope_h["spec"] == sel_spec]
doc_opts = [ALL_DOC] + sorted(scope["doctor"].unique())
if st.session_state.get("f_doc") not in doc_opts:
    keep_doc = st.session_state.get("f_doc") in set(scope_h["doctor"])
    st.session_state["f_doc"] = st.session_state["f_doc"] if (mode is None and keep_doc) else ALL_DOC

if mode is None:       # no search card on this tab: keep both values alive for the tabs that use them
    st.session_state["f_spec"] = st.session_state["f_spec"]
    st.session_state["f_doc"] = st.session_state["f_doc"]
else:
    with top_search:
        if mode == "doc":
            (s2,) = st.columns(1)
            st.session_state["f_spec"] = st.session_state["f_spec"]
        else:
            s1, s2 = st.columns(2)
            s1.selectbox("Speciality", spec_opts, key="f_spec",
                         help="Filters this page. Choose 'All specialities' to clear it.")
        s2.selectbox("Doctor", doc_opts, key="f_doc", on_change=_doc_picked,
                     format_func=lambda n: n if (n == ALL_DOC or (sel_spec != ALL_SPEC and mode == "both"))
                     else f"{n}  —  {INFO.loc[n, 'spec']}",
                     help="Type a name to search. Choosing a doctor opens the profile.")


# ------------------------------------------------------------- aggregates
plabel = f"{d0:%A, %d %b %Y}" if d0 == d1 else f"{d0:%d %b %Y} – {d1:%d %b %Y}"
PREV_NAME = {"Day": "the previous day", "Last 7 days": "the previous 7 days",
             "Custom range": "the previous period"}.get(mode)
n_days = (d1 - d0).days + 1
p1, p0 = d0 - pd.Timedelta(days=1), d0 - pd.Timedelta(days=n_days)
has_prev = PREV_NAME is not None and p0 >= dmin

inr = scope[(scope["date"] >= d0) & (scope["date"] <= d1)]
tot = window_totals(scope, d0, d1)
ptot = window_totals(scope, p0, p1) if has_prev else None
def n_codes(df):
    """Doctor count = number of unique Doctor Codes in the records."""
    return int(df["code"].astype(str).str.strip().nunique())


n_doc_prev = n_codes(scope[(scope["date"] >= p0) & (scope["date"] <= p1)]) if has_prev else None
all_days = pd.date_range(dmin, dmax, freq="D")
daily_all = add_net(scope.groupby("date")[SUMCOLS].sum().reindex(all_days, fill_value=0))
with_data = set(daily_all.index[(daily_all["book"] + daily_all["can"] + daily_all["ref"]) > 0])


def pv(key):
    return None if ptot is None else float(ptot[key])


def kcard(label, value, cur=None, prev=None, good_up=True, fmt=nf, note=""):
    chip, sub = "", note
    if prev is not None and cur is not None and PREV_NAME:
        if prev == 0:
            sub = f"nothing in {PREV_NAME}"
        else:
            ch = (cur - prev) / abs(prev) * 100
            up = ch > 0
            cls = "flat" if abs(ch) < 0.05 else ("good" if up == good_up else "bad")
            chip = f'<span class="pill {cls}">{"+" if up else "−"}{abs(ch):.1f}%</span>'
            diff = cur - prev
            sub = (f"{fmt(abs(diff))} {'more' if diff > 0 else 'less'} than {PREV_NAME}"
                   if round(diff) != 0 else f"same as {PREV_NAME}")
    return (f'<div class="kpi"><div class="l">{esc(label)}</div><div class="vrow"><span class="v">{value}</span>'
            f'{chip}</div><div class="s">{sub}</div></div>')


def kpi_row(cards):
    cols = st.columns(len(cards))
    for c, html_ in zip(cols, cards):
        c.markdown(html_, unsafe_allow_html=True)


if inr.empty:
    st.markdown(f'<div class="ph"><h2>{esc(view)}</h2><p>{esc(plabel)}</p></div>', unsafe_allow_html=True)
    st.warning("No bookings, cancellations or refunds in this period. Choose another period in the sidebar.")
    st.stop()

by_doc = add_net(inr.groupby("doctor")[SUMCOLS].sum()).join(INFO)


def doctor_table():
    t = by_doc.reset_index()
    t["rate"] = np.where(t["book"] > 0, t["can"] / t["book"] * 100, np.nan)
    t["share"] = np.where(tot.net > 0, t["act"] / tot.net * 100, np.nan)
    return t.sort_values(["act", "book"], ascending=False).reset_index(drop=True)


def doctor_named(t):
    return t[["doctor", "spec", "code", "book", "act", "can", "ref", "rate", "net", "gh", "nh", "nd", "share"]].rename(
        columns={"doctor": "Doctor", "spec": "Speciality", "code": "Code", "book": "Bookings", "act": "Active",
                 "can": "Cancel", "ref": "Refund", "rate": "Cancel rate %", "net": "Net",
                 "gh": "Gross hospital fee", "nh": "Net hospital fee", "nd": "Net consultant fee",
                 "share": "Share of net %"})


inr_h = scope_h[(scope_h["date"] >= d0) & (scope_h["date"] <= d1)]      # all specialities, same hospital + period


def spec_table():
    sp = add_net(inr_h.groupby("spec")[SUMCOLS].sum())
    sp["doctors"] = inr_h.assign(code=inr_h["code"].astype(str).str.strip()).groupby("spec")["code"].nunique()
    return sp.sort_values("act", ascending=False)


def spec_named(sp):
    out = sp.reset_index()[["spec", "doctors", "book", "act", "can", "ref", "net", "nh", "nd"]]
    out.columns = ["Speciality", "Doctors", "Bookings", "Active", "Cancel", "Refund", "Net",
                   "Net hospital fee", "Net consultant fee"]
    return out


def daily_named():
    d = daily_all[["book", "act", "can", "ref", "net", "gh", "nh", "nd"]].reset_index()
    d.columns = ["Date", "Bookings", "Active", "Cancel", "Refund", "Net", "Gross hospital fee",
                 "Net hospital fee", "Net consultant fee"]
    d["Date"] = d["Date"].dt.strftime("%Y-%m-%d")
    return d


def report_sheets():
    return {"Doctors": doctor_named(doctor_table()), "Specialities": spec_named(spec_table()),
            "Daily": daily_named()}


MONEY = {c: "{:,.0f}" for c in ["Bookings", "Active", "Cancel", "Refund", "Net", "Gross hospital fee",
                                 "Net hospital fee", "Net consultant fee", "Doctors"]}


def build_insights():
    out = []
    ranked = by_doc[by_doc["act"] > 0].sort_values("act", ascending=False)
    if len(ranked):
        r = ranked.iloc[0]
        out.append(f"<b>{esc(ranked.index[0])}</b> leads with {nf(r['act'])} active bookings "
                   f"({pc(r['act'], tot.act)} of all).")
    dr = daily_all.loc[d0:d1]
    if d1 > d0 and dr["act"].max() > 0:
        bd = dr["act"].idxmax()
        out.append(f"Busiest day: <b>{bd:%a, %d %b}</b> with {nf(dr.loc[bd, 'act'])} active bookings.")
    cand = by_doc[by_doc["book"] >= 20].copy()
    if len(cand):
        cand["rate"] = cand["can"] / cand["book"] * 100
        w = cand.sort_values("rate", ascending=False).iloc[0]
        if w["rate"] > 0:
            out.append(f"Highest cancellation rate: <b>{esc(w.name)}</b> at {w['rate']:.1f}% "
                       f"({nf(w['can'])} of {nf(w['book'])} bookings).")
    sp = inr.groupby("spec")["act"].sum()
    if len(sp) and sp.max() > 0:
        out.append(f"Top speciality: <b>{esc(sp.idxmax())}</b> with {nf(sp.max())} active bookings.")
    return out


# =============================================================== DASHBOARD
TILES = [("Doctor-wise", "👨‍⚕️", "Rankings, cancellation rates and fees for every doctor"),
         ("Speciality-wise", "🏷️", "Compare departments side by side"),
         ("Speciality Insights", "📊", "Every doctor's data grouped by speciality"),
         ("Compare doctors", "⚖️", "Put 2–4 doctors next to each other"),
         ("Notes & reports", "📄", "How numbers are built, plus Excel downloads")]


def page_dashboard():
    right = page_head("Dashboard", f"Welcome back! Here's what's happening · {plabel}")
    right.download_button("Download Excel report", to_excel(report_sheets()), "doctor_explorer_report.xlsx",
                          XLSX, key="dl_report_dash")
    main, side = st.columns([3.2, 1.1])
    web = int(inr[(inr["t"] == 0) & (inr["channel"] == "Web")].shape[0])

    with main:
        kpi_row([kcard("Total bookings", nf(tot.book), tot.book, pv("book")),
                 kcard("Net transactions", nf(tot.net), tot.net, pv("net")),
                 kcard("Cancellations", nf(tot.can), tot.can, pv("can"), good_up=False),
                 kcard("Refunds", nf(tot.ref), tot.ref, pv("ref"), good_up=False)])
        kpi_row([kcard("Doctors with activity", nf(n_codes(inr)), n_codes(inr), n_doc_prev, note="unique doctor codes"),
                 kcard("Net hospital fees", rs(tot.nh), tot.nh, pv("nh"), fmt=rs),
                 kcard("Net consultant fees", rs(tot.nd), tot.nd, pv("nd"), fmt=rs),
                 kcard("Online (Web) share", pc(web, tot.book), note="of total bookings")])
        codes = {k: n_codes(inr[inr["t"] == v]) for k, v in (("book", 0), ("can", 1), ("ref", 2))}
        kpi_row([kcard("Doctor codes with bookings", nf(codes["book"])),
                 kcard("Doctor codes with cancellations", nf(codes["can"])),
                 kcard("Doctor codes with refunds", nf(codes["ref"]))])

        with card():
            ctitle("Net fees", "Hospital and consultant fees after cancellations and refunds")
            gran = st.segmented_control("Granularity", ["Daily", "Weekly"], default="Daily", key="gran",
                                        label_visibility="collapsed") or "Daily"
            d = daily_all[["nh", "nd"]]
            if gran == "Weekly":
                d = d.resample("W").sum()
            show(fee_chart(d, d0, d1, highlight=(gran == "Daily"), h=330))

        ch = inr[inr["t"] == 0]["channel"].value_counts()
        g1, g2 = st.columns([3, 2])
        with g1:
            with card():
                ctitle("Booking channels", "Bookings by channel type – count and share of all bookings")
                if len(ch):
                    show(donut(ch, "", 400))
                else:
                    st.info("No bookings in this period.")
        with g2:
            with card():
                ctitle("Channel breakdown", "Same numbers as the donut")
                if len(ch):
                    tbl = pd.DataFrame({"Channel": list(ch.index), "Bookings": list(ch.values),
                                        "Share %": list(ch.values / ch.sum() * 100)})
                    tbl = pd.concat([tbl, pd.DataFrame([{"Channel": "Total", "Bookings": int(ch.sum()),
                                                         "Share %": 100.0}])], ignore_index=True)
                    show_df(tbl.style.format({"Bookings": "{:,.0f}", "Share %": "{:.1f}%"}))
                    st.caption("Bookings by appointment date in the selected period.")
                else:
                    st.info("No bookings in this period.")

        with card():
            ctitle("Daily trends", "Active bookings, cancellations and refunds – each on its own scale")
            show_trend(daily_all, d0, d1)

        section("Explore")
        tcols = st.columns(len(TILES))
        for col, (label, icon, text) in zip(tcols, TILES):
            with col:
                with card():
                    st.markdown(f'<div class="tile"><div class="tt">{icon}  {esc(label)}</div>'
                                f'<div class="ts">{esc(text)}</div></div>', unsafe_allow_html=True)
                    st.button("Open →", on_click=_go, args=(label,), key=f"tile_{label}")

    with side:
        with card():
            st.markdown(calendar_html(d0, d1, with_data), unsafe_allow_html=True)
            st.caption("Dark = selected day(s) · dot = day with records")
        with card():
            ctitle("Alerts & insights", "What stands out in this period")
            for t in build_insights():
                st.markdown(f'<div class="alert"><i>ⓘ</i><div>{t}</div></div>', unsafe_allow_html=True)
        with card():
            ctitle("Quick stats")
            days_rec = int(((daily_all.loc[d0:d1]["book"] + daily_all.loc[d0:d1]["can"]
                             + daily_all.loc[d0:d1]["ref"]) > 0).sum())
            st.markdown(f'<div class="stat"><span>Cancellation rate</span><b>{pc(tot.can, tot.book)}</b></div>'
                        f'<div class="stat"><span>Refund rate</span><b>{pc(tot.ref, tot.book)}</b></div>'
                        f'<div class="stat"><span>Active share</span><b>{pc(tot.act, tot.book)}</b></div>'
                        f'<div class="stat"><span>Days with records</span><b>{days_rec}</b></div>',
                        unsafe_allow_html=True)


# ================================================================== DOCTORS
SORTS = {"Active bookings": "act", "Total bookings": "book", "Cancellations": "can", "Refunds": "ref",
         "Net hospital fee": "nh", "Net consultant fee": "nd", "Cancel rate %": "rate", "Name (A–Z)": "doctor"}


def page_doctors():
    t = doctor_table()
    right = page_head("Doctor-wise performance", f"{n_codes(inr)} doctors with activity (unique doctor codes) · {plabel}")
    right.download_button("Download Excel", to_excel({"Doctors": doctor_named(t)}), "doctors.xlsx", XLSX,
                          key="dl_doctors_xlsx")
    with card():
        f1, f2, f3, f4 = st.columns([3, 1.4, 1.4, 1.2])
        q = f1.text_input("Search", placeholder="Name, speciality or code")
        sort_by = f2.selectbox("Sort by", list(SORTS))
        min_b = f3.number_input("Minimum bookings", min_value=0, value=0, step=5)
        t = t[t["book"] >= min_b]
        if q.strip():
            hay = (t["doctor"] + " " + t["spec"] + " " + t["code"]).str.lower()
            mask = pd.Series(True, index=t.index)
            for tok in q.lower().split():
                mask &= hay.str.contains(tok, regex=False)
            t = t[mask]
        key = SORTS[sort_by]
        t = t.sort_values(key, ascending=(key == "doctor"), na_position="last")
        shown = doctor_named(t).reset_index(drop=True)
        st.session_state["_names"] = list(shown["Doctor"])

        def _open():
            rows = st.session_state["doc_table"].selection.rows
            if rows and rows[0] < len(st.session_state["_names"]):
                st.session_state["f_doc"] = st.session_state["_names"][rows[0]]
                st.session_state["view"] = "Doctor profile"

        lim = f4.selectbox("Rows shown", [25, 50, 100, "All"], index=1)
        part = shown if lim == "All" else shown.head(int(lim))
        st.caption(f"{len(shown)} doctors · click a doctor's name to open the profile")
        W = [2.7, 2, 1, 1, 1, 1, 1.2, 1.6]
        hd = st.columns(W)
        for col, lab in zip(hd, ["Doctor", "Speciality", "Bookings", "Active", "Cancel", "Refund",
                                 "Cancel rate", "Net hospital fee"]):
            col.markdown(f'<div class="fl"><b>{lab}</b></div>', unsafe_allow_html=True)
        for i, row in part.iterrows():
            cols = st.columns(W)
            with cols[0]:
                name_button(row["Doctor"], row["Doctor"], f"docrow_{i}")
            vals = [esc(row["Speciality"]), nf(row["Bookings"]), nf(row["Active"]), nf(row["Cancel"]),
                    nf(row["Refund"]), "–" if pd.isna(row["Cancel rate %"]) else f"{row['Cancel rate %']:.1f}%",
                    rs(row["Net hospital fee"])]
            for col, v in zip(cols[1:], vals):
                col.markdown(f'<div style="padding-top:.45rem;font-size:.9rem">{v}</div>', unsafe_allow_html=True)
        if len(part) < len(shown):
            st.caption(f"Showing {len(part)} of {len(shown)} – raise 'Rows shown' or search to see others.")

    with st.expander("Full table (all columns, sortable) – click a row to open the profile"):
        fmt = dict(MONEY)
        fmt["Cancel rate %"] = "{:.1f}"
        top_share = float(shown["Share of net %"].max()) if len(shown) and shown["Share of net %"].notna().any() else 100.0
        show_df(shown.style.format(fmt, na_rep="–"), key="doc_table", on_select=_open,
                selection_mode="single-row",
                column_config={"Share of net %": st.column_config.ProgressColumn(
                    "Share of net %", format="%.1f%%", min_value=0, max_value=max(top_share, 1.0))})


# ========================================================== DOCTOR PROFILE
def page_profile():
    names = sorted(scope["doctor"].unique())
    ranked_names = by_doc.sort_values("act", ascending=False).index.tolist()
    picked = st.session_state.get("f_doc")
    doc = picked if picked in names else (ranked_names[0] if ranked_names else names[0])
    page_head("Doctor profile", plabel + ("" if picked in names else "  ·  showing the top doctor – choose one in the Doctor box above"))
    spec, code = INFO.loc[doc, "spec"], INFO.loc[doc, "code"]
    dd = scope[scope["doctor"] == doc]
    daily = add_net(dd.groupby("date")[SUMCOLS].sum().reindex(all_days, fill_value=0))
    r = daily.loc[d0:d1].sum()
    rp = daily.loc[p0:p1].sum() if has_prev else None
    dr = dd[(dd["date"] >= d0) & (dd["date"] <= d1)]
    rk = by_doc["act"].sort_values(ascending=False)
    rank = (int((rk > r.act).sum()) + 1) if r.act > 0 else None
    peers = by_doc[by_doc["spec"] == spec].sort_values("act", ascending=False)
    srank = (list(peers.index).index(doc) + 1) if doc in peers.index and r.act > 0 else None
    web = int(dr[(dr["t"] == 0) & (dr["channel"] == "Web")].shape[0])

    def pr(k):
        return None if rp is None else float(rp[k])

    with card():
        st.markdown(
            f'<div class="phead"><div class="av lg">{esc(initials(doc))}</div><div>'
            f'<div class="pn">{esc(doc)}</div><div class="ps">{esc(spec)} · Code {esc(code)}</div>'
            f'<span class="chip">{esc(plabel)}</span>'
            f'<span class="chip">Rank {"#" + str(rank) + " of " + str(int((rk > 0).sum())) if rank else "–"}</span>'
            f'<span class="chip">In speciality {"#" + str(srank) + " of " + str(len(peers)) if srank else "–"}</span>'
            f'</div></div>', unsafe_allow_html=True)

    kpi_row([kcard("Bookings", nf(r.book), r.book, pr("book")),
             kcard("Active bookings", nf(r.act), r.act, pr("act"), note=pc(r.act, r.book) + " of bookings"),
             kcard("Cancellations", nf(r.can), r.can, pr("can"), good_up=False),
             kcard("Refunds", nf(r.ref), r.ref, pr("ref"), good_up=False)])
    kpi_row([kcard("Net hospital fees", rs(r.nh), r.nh, pr("nh"), fmt=rs),
             kcard("Net consultant fees", rs(r.nd), r.nd, pr("nd"), fmt=rs),
             kcard("Contribution", pc(r.act, tot.net) if tot.net > 0 else "–",
                   note=f"active ÷ net transactions ({nf(tot.net)})"),
             kcard("Online (Web) share", pc(web, r.book), note="of this doctor's bookings")])

    t1, t2, t3, t4, t5 = st.tabs(["📈 Trends", "💰 Fees", "🧩 Mix", "🏆 Ranking & peers", "🗓 Day-by-day"])
    with t1:
        wd = daily[daily["book"] > 0]
        best = daily["act"].idxmax() if daily["act"].max() > 0 else None
        kpi_row([kcard("Whole period – bookings", nf(daily.book.sum()), note=f"{len(wd)} days with bookings"),
                 kcard("Whole period – active", nf(daily.act.sum()),
                       note=f"avg {daily.act.sum() / len(wd):.1f} per working day" if len(wd) else ""),
                 kcard("Whole period – net hospital fees", rs(daily.nh.sum())),
                 kcard("Busiest day", f"{best:%d %b}" if best is not None else "–",
                       note=f"{int(daily.act.max())} active bookings" if best is not None else "")])
        with card():
            show_trend(daily, d0, d1)
    with t2:
        with card():
            ctitle("Net fees per day (Rs.)", "Dark bars are the selected day(s)")
            show(fee_chart(daily, d0, d1, h=380))
    with t3:
        m1, m2 = st.columns(2)
        ch = dr[dr["t"] == 0]["channel"].value_counts()
        stt = dr[dr["t"] == 0]["status"].value_counts().iloc[::-1]
        with m1:
            with card():
                if len(ch):
                    show(donut(ch, "Booking method"))
                else:
                    st.info("No bookings for this doctor in the period.")
        with m2:
            with card():
                if len(stt):
                    show(hbar(list(stt.index), list(stt.values), "Transaction status", G1, 330))
    with t4:
        top = by_doc[by_doc["act"] > 0].sort_values("act", ascending=False)
        p1_, p2_ = st.columns([1.2, 1])
        with p1_:
            with card():
                if len(top):
                    lo_, hi_ = rank_range("Ranks shown", len(top), 15)
                    sel = top.iloc[lo_ - 1:hi_]
                    if doc in top.index and doc not in sel.index:
                        sel = pd.concat([sel, top.loc[[doc]]])
                    sel = sel.iloc[::-1]
                    labels = [f"#{list(top.index).index(n) + 1}  {n}" for n in sel.index]
                    f = go.Figure(go.Bar(x=sel["act"], y=labels, orientation="h", text=sel["act"],
                                         marker_color=[INK if n == doc else G1 for n in sel.index]))
                    f.update_traces(textposition="outside", cliponaxis=False)
                    f.update_layout(title="Active bookings – selected doctor in dark", yaxis=dict(automargin=True))
                    show(style(f, max(340, 26 * len(sel) + 110), False))
                else:
                    st.info("No active bookings in this period.")
        with p2_:
            with card():
                ctitle(f"Peers in {spec}", "Same speciality, same period")
                pt = peers.reset_index()[["doctor", "book", "act", "can", "ref"]]
                pt.columns = ["Doctor", "Bookings", "Active", "Cancel", "Refund"]
                show_df(pt.style.format({c: "{:,.0f}" for c in pt.columns[1:]}))
    with t5:
        with card():
            st.caption("Net can be negative when the cancellations or refunds dated that day belong to earlier appointments.")
            rows = daily[(daily.book + daily.can + daily.ref) > 0].reset_index().rename(columns={"index": "date"})
            tb = rows[["date", "book", "act", "can", "ref", "net", "gh", "nh", "nd"]].copy()
            tb["date"] = tb["date"].dt.strftime("%a, %d %b %Y")
            tb.columns = ["Date", "Bookings", "Active", "Cancel", "Refund", "Net", "Gross hospital fee",
                          "Net hospital fee", "Net consultant fee"]
            show_df(tb.style.format({c: "{:,.0f}" for c in tb.columns[1:]}))
            st.download_button("Download this doctor's daily record (CSV)", tb.to_csv(index=False).encode("utf-8-sig"),
                               re.sub(r"[^A-Za-z0-9]+", "_", doc) + "_daily.csv", "text/csv", key="dl_doc_daily")


# ================================================================= COMPARE
def page_compare():
    page_head("Compare doctors", f"Pick 2 to 4 doctors · {plabel}")
    names = sorted(scope["doctor"].unique())
    default = list(by_doc.sort_values("act", ascending=False).index[:3])
    picks = st.multiselect("Doctors to compare", names, default=default, max_selections=4)
    if len(picks) < 2:
        st.info("Choose at least two doctors to compare.")
        return
    cmp = add_net(inr[inr["doctor"].isin(picks)].groupby("doctor")[SUMCOLS].sum().reindex(picks, fill_value=0))
    colours = {n: SEQ[i % len(SEQ)] for i, n in enumerate(picks)}
    c1, c2 = st.columns(2)
    with c1:
        with card():
            f = go.Figure()
            for n in picks:
                f.add_bar(x=["Active", "Cancellations", "Refunds"],
                          y=[cmp.loc[n, "act"], cmp.loc[n, "can"], cmp.loc[n, "ref"]], name=n,
                          marker_color=colours[n])
            f.update_layout(barmode="group", title="Bookings, cancellations and refunds",
                            yaxis=dict(gridcolor="#E8EEF0"))
            show(style(f, 360))
    with c2:
        with card():
            f = go.Figure()
            for n in picks:
                f.add_bar(x=["Net hospital fee", "Net consultant fee"],
                          y=[cmp.loc[n, "nh"], cmp.loc[n, "nd"]], name=n, marker_color=colours[n])
            f.update_layout(barmode="group", title="Net fees (Rs.)", yaxis=dict(tickformat=",d", gridcolor="#E8EEF0"))
            show(style(f, 360))
    with card():
        tb = cmp.reset_index()[["doctor", "book", "act", "can", "ref", "net", "nh", "nd"]]
        tb.insert(1, "Speciality", [INFO.loc[n, "spec"] for n in tb["doctor"]])
        tb.columns = ["Doctor", "Speciality", "Bookings", "Active", "Cancel", "Refund", "Net",
                      "Net hospital fee", "Net consultant fee"]
        show_df(tb.style.format({c: "{:,.0f}" for c in tb.columns[2:]}))


# ============================================================= SPECIALITIES
def open_speciality(name):
    """Jump to the Speciality Insights page for this speciality."""
    st.session_state["f_spec"] = name
    st.session_state["f_doc"] = ALL_DOC
    st.session_state["view"] = "Speciality Insights"


def page_specs():
    sp = spec_table()
    right = page_head("Speciality-wise performance", f"{len(sp)} specialities · {plabel}")
    right.download_button("⬇  Download Excel", to_excel({"Specialities": spec_named(sp)}), "specialities.xlsx",
                          XLSX, key="dl_specs_xlsx")
    shown = spec_named(sp).reset_index(drop=True)
    q = st.text_input("Search speciality", key="spec_search", label_visibility="collapsed",
                      placeholder="🔍  Search a speciality – e.g. cardio, eye, paed")
    words = q.lower().split()
    if words:
        shown = shown[shown["Speciality"].str.lower().apply(lambda n: all(w in n for w in words))].reset_index(drop=True)
    with card():
        st.caption(f"{len(shown)} of {len(sp)} specialities · click a speciality name to open its insights"
                   if words else f"{len(shown)} specialities · click a speciality name to open its insights")
        if shown.empty:
            st.info("No speciality matches your search.")
        W = [2.8, 1, 1.1, 1, 1, 1, 1, 1.6, 1.7]
        hd = st.columns(W)
        for col, lab in zip(hd, ["Speciality", "Doctors", "Bookings", "Active", "Cancel", "Refund", "Net",
                                 "Net hospital fee", "Net consultant fee"]):
            col.markdown(f'<div class="fl"><b>{lab}</b></div>', unsafe_allow_html=True)
        for i, row in shown.iterrows():
            cols = st.columns(W)
            with cols[0]:
                kw = dict(on_click=open_speciality, args=(row["Speciality"],), key=f"specrow_{i}",
                          help="Open this speciality's insights")
                try:
                    st.button(row["Speciality"], type="tertiary", **kw)
                except Exception:
                    st.button(row["Speciality"], **kw)
            vals = [nf(row["Doctors"]), nf(row["Bookings"]), nf(row["Active"]), nf(row["Cancel"]),
                    nf(row["Refund"]), nf(row["Net"]), rs(row["Net hospital fee"]), rs(row["Net consultant fee"])]
            for col, v in zip(cols[1:], vals):
                col.markdown(f'<div style="padding-top:.45rem;font-size:.9rem">{v}</div>', unsafe_allow_html=True)
    with st.expander("Full table (sortable)"):
        show_df(shown.style.format(MONEY))


# ======================================================= SPECIALITY INSIGHTS
def open_profile(name):
    """Jump to the Doctor profile page for this doctor (stays in the same session, so data and login are kept)."""
    st.session_state["f_doc"] = name
    st.session_state["view"] = "Doctor profile"


def name_button(label, doc_name, key):
    kw = dict(on_click=open_profile, args=(doc_name,), key=key, help="Open this doctor's profile")
    try:
        st.button(label, type="tertiary", **kw)
    except Exception:                       # older Streamlit has no link-style button
        st.button(label, **kw)


def clickable_chart(fig, key):
    """Plotly chart where clicking a bar opens that doctor's profile (falls back to a plain chart)."""
    try:
        ev = st.plotly_chart(fig, width="stretch", config=CFG, on_select="rerun", selection_mode="points", key=key)
    except TypeError:
        try:
            ev = st.plotly_chart(fig, use_container_width=True, config=CFG, on_select="rerun",
                                 selection_mode="points", key=key)
        except TypeError:                   # Streamlit too old for click events
            show(fig)
            return
    pts = []
    try:
        pts = ev.selection.points
    except Exception:
        try:
            pts = ev["selection"]["points"]
        except Exception:
            pts = []
    if pts:
        nm = pts[0].get("y")
        if nm in set(scope["doctor"]):
            open_profile(nm)
            st.rerun()


def grouped_hbar(df, names_col, series, title, h=None):
    """Horizontal grouped bars (one bar per series) – same look as the 'ranked by active bookings' chart."""
    f = go.Figure()
    for col, label, colour in series:
        f.add_trace(go.Bar(x=df[col], y=df[names_col], orientation="h", name=label, marker_color=colour))
    f.update_layout(barmode="group", bargap=0.25, title=title, yaxis=dict(automargin=True, autorange="reversed"),
                    xaxis=dict(gridcolor="#E8EEF0", tickformat=",d"))
    return style(f, h or max(360, 34 * len(df) + 120))


def page_insights():
    """Speciality profile – the same layout as the Doctor profile page, for a whole speciality."""
    sp = spec_table()
    spec = None if st.session_state.get("f_spec", ALL_SPEC) == ALL_SPEC else st.session_state["f_spec"]
    label = spec or ALL_SPEC
    page_head("Speciality Insights", plabel + ("" if spec else "  ·  all specialities together – choose one in the Speciality box above"))
    toth = window_totals(scope_h, d0, d1)

    ss = scope
    daily = add_net(ss.groupby("date")[SUMCOLS].sum().reindex(all_days, fill_value=0))
    r = daily.loc[d0:d1].sum()
    rp = daily.loc[p0:p1].sum() if has_prev else None
    dr = ss[(ss["date"] >= d0) & (ss["date"] <= d1)]
    peers = by_doc.sort_values(["act", "book"], ascending=False)
    spa = sp["act"].sort_values(ascending=False)
    rank = (int((spa > r.act).sum()) + 1) if (spec and r.act > 0) else None
    web = int(dr[(dr["t"] == 0) & (dr["channel"] == "Web")].shape[0])

    def pr(k):
        return None if rp is None else float(rp[k])

    ini = "".join(w[0] for w in re.findall(r"[A-Za-z]+", label)[:2]).upper() or "?"
    rank_chip = (f'<span class="chip">Rank {"#" + str(rank) + " of " + str(int((spa > 0).sum())) if rank else "–"}</span>'
                 if spec else "")
    with card():
        st.markdown(
            f'<div class="phead"><div class="av lg">{esc(ini)}</div><div>'
            f'<div class="pn">{esc(label)}</div><div class="ps">{n_codes(inr)} doctors (unique doctor codes) with activity in this period</div>'
            f'<span class="chip">{esc(plabel)}</span>'
            f'{rank_chip}'
            f'</div></div>', unsafe_allow_html=True)

    kpi_row([kcard("Bookings", nf(r.book), r.book, pr("book")),
             kcard("Active bookings", nf(r.act), r.act, pr("act"), note=pc(r.act, r.book) + " of bookings"),
             kcard("Cancellations", nf(r.can), r.can, pr("can"), good_up=False),
             kcard("Refunds", nf(r.ref), r.ref, pr("ref"), good_up=False)])
    kpi_row([kcard("Net hospital fees", rs(r.nh), r.nh, pr("nh"), fmt=rs),
             kcard("Net consultant fees", rs(r.nd), r.nd, pr("nd"), fmt=rs),
             kcard("Contribution", pc(r.act, toth.net) if toth.net > 0 else "–",
                   note=f"active ÷ net transactions of all specialities ({nf(toth.net)})"),
             kcard("Online (Web) share", pc(web, r.book), note="of the bookings shown")])

    t1, t2, t3, t4, t5 = st.tabs(["📈 Trends", "💰 Fees", "🧩 Mix", "🏆 Ranking & doctors", "🗓 Day-by-day"])
    with t1:
        wd = daily[daily["book"] > 0]
        best = daily["act"].idxmax() if daily["act"].max() > 0 else None
        kpi_row([kcard("Whole period – bookings", nf(daily.book.sum()), note=f"{len(wd)} days with bookings"),
                 kcard("Whole period – active", nf(daily.act.sum()),
                       note=f"avg {daily.act.sum() / len(wd):.1f} per working day" if len(wd) else ""),
                 kcard("Whole period – net hospital fees", rs(daily.nh.sum())),
                 kcard("Busiest day", f"{best:%d %b}" if best is not None else "–",
                       note=f"{int(daily.act.max())} active bookings" if best is not None else "")])
        with card():
            show_trend(daily, d0, d1)
    with t2:
        with card():
            ctitle("Net fees per day (Rs.)", "Dark bars are the selected day(s)")
            show(fee_chart(daily, d0, d1, h=380))
        if len(peers):
            with card():
                ctitle("Net fees per doctor (Rs.)", "Hospital and consultant fees after cancellations and refunds")
                show(grouped_hbar(peers.head(25).reset_index(), "doctor",
                                  [("nh", "Net hospital fee", G1), ("nd", "Net consultant fee", G2)], ""))
    with t3:
        m1, m2 = st.columns(2)
        ch = dr[dr["t"] == 0]["channel"].value_counts()
        stt = dr[dr["t"] == 0]["status"].value_counts().iloc[::-1]
        with m1:
            with card():
                if len(ch):
                    show(donut(ch, "Booking method"))
                else:
                    st.info("No bookings for this speciality in the period.")
        with m2:
            with card():
                if len(stt):
                    show(hbar(list(stt.index), list(stt.values), "Transaction status", G1, 330))
    with t4:
        p1_, p2_ = st.columns([1.2, 1])
        with p1_:
            with card():
                top = sp[sp["act"] > 0].sort_values("act", ascending=False)
                if len(top):
                    lo_, hi_ = rank_range("Ranks shown", len(top), 15)
                    sel = top.iloc[lo_ - 1:hi_]
                    if spec in top.index and spec not in sel.index:
                        sel = pd.concat([sel, top.loc[[spec]]])
                    sel = sel.iloc[::-1]
                    order = list(top.index)
                    peak = max(float(sel["act"].max()), 1.0)
                    rows_html = "".join(
                        f'<div style="display:flex;align-items:center;gap:10px;height:26px">'
                        f'<div style="flex:0 0 270px;text-align:right;color:#4B5B64;font-size:.85rem;white-space:nowrap">'
                        f'#{order.index(n) + 1}&nbsp; {esc(n)}</div>'
                        f'<div style="flex:1 1 auto;display:flex;align-items:center;gap:8px;padding-right:24px">'
                        f'<div style="flex:0 0 {sel.loc[n, "act"] / peak * 80:.1f}%;height:18px;border-radius:2px;'
                        f'background:{INK if n == spec else G1}"></div>'
                        f'<span style="font-size:.85rem;color:#1B2B34;white-space:nowrap">{int(sel.loc[n, "act"])}</span></div>'
                        f'</div>' for n in sel.index[::-1])
                    st.markdown(
                        '<style>.rankscroll::-webkit-scrollbar{height:12px;width:12px}'
                        '.rankscroll::-webkit-scrollbar-track{background:#EEF3F2;border-radius:6px}'
                        '.rankscroll::-webkit-scrollbar-thumb{background:#9DBFB8;border-radius:6px}'
                        '.rankscroll::-webkit-scrollbar-thumb:hover{background:#2B7A6B}'
                        '.rankscroll{scrollbar-width:auto;scrollbar-color:#9DBFB8 #EEF3F2}</style>'
                        '<div style="font-weight:700;font-size:.95rem;color:#1B2B34;margin:2px 0 8px">'
                        'Active bookings by speciality – selected one in dark</div>'
                        # scrolls both ways: bar at the bottom when narrower than 640px, bar at the side when taller than 480px
                        '<div class="rankscroll" style="overflow:auto;max-height:480px;border:1px solid #E3ECEA;border-radius:8px;'
                        'background:#fff;padding:8px 6px"><div style="min-width:640px">' + rows_html + '</div></div>',
                        unsafe_allow_html=True)
                else:
                    st.info("No active bookings in this period.")
        with p2_:
            with card():
                ctitle(f"Doctors in {label}", "Click a name to open the doctor's profile")
                if len(peers):
                    hd = st.columns([2.6, 1, 1, 1, 1])
                    for col, lab in zip(hd, ["Doctor", "Bookings", "Active", "Cancel", "Refund"]):
                        col.markdown(f'<div class="fl"><b>{lab}</b></div>', unsafe_allow_html=True)
                    for i, (nm, row) in enumerate(peers.head(30).iterrows()):
                        cols = st.columns([2.6, 1, 1, 1, 1])
                        with cols[0]:
                            name_button(nm, nm, f"ins_open_{i}")
                        for col, v in zip(cols[1:], [nf(row.book), nf(row.act), nf(row.can), nf(row.ref)]):
                            col.markdown(f'<div style="padding-top:.45rem">{v}</div>', unsafe_allow_html=True)
                    if len(peers) > 30:
                        st.caption(f"Top 30 of {len(peers)} doctors shown.")
        if len(peers) > 1:
            with card():
                ctitle(f"Doctor-wise in {label}", "Click a bar to open that doctor's profile" + (" · top 25 shown" if len(peers) > 25 else ""))
                clickable_chart(grouped_hbar(peers.head(25).reset_index(), "doctor",
                                             [("act", "Active", C_ACT), ("can", "Cancellations", C_CAN),
                                              ("ref", "Refunds", C_REF)], ""), key="ins_doc_chart")
    with t5:
        with card():
            st.caption("Net can be negative when the cancellations or refunds dated that day belong to earlier appointments.")
            rows = daily[(daily.book + daily.can + daily.ref) > 0].reset_index().rename(columns={"index": "date"})
            tb = rows[["date", "book", "act", "can", "ref", "net", "gh", "nh", "nd"]].copy()
            tb["date"] = tb["date"].dt.strftime("%a, %d %b %Y")
            tb.columns = ["Date", "Bookings", "Active", "Cancel", "Refund", "Net", "Gross hospital fee",
                          "Net hospital fee", "Net consultant fee"]
            show_df(tb.style.format({c: "{:,.0f}" for c in tb.columns[1:]}))
            st.download_button("Download this daily record (CSV)", tb.to_csv(index=False).encode("utf-8-sig"),
                               re.sub(r"[^A-Za-z0-9]+", "_", label) + "_daily.csv", "text/csv", key="dl_ins_daily")


# =================================================================== DATA
def page_data():
    right = page_head("Notes & reports", "How the numbers are built and what was left out")
    right.download_button("⬇  Download Excel report", to_excel(report_sheets()), "doctor_explorer_report.xlsx",
                          XLSX, key="dl_report_data")
    with card():
        st.markdown("""
**How the numbers are built**
- Bookings and fees use the **Appointment Date**; cancellations use the **Cancel Date**; refunds use the **Refund Date**.
- **Net transactions** = bookings − cancellations − refunds (it can be negative for one doctor on one day).
- **Active** = bookings with status "A". **Net fees** = gross fees − cancellation adjustments − refund adjustments.
- **Contribution / Share of net** = active bookings ÷ net transactions of the selected hospital and period.
- The ▲ ▼ chips compare with the previous day, 7 days or period of the same length (not shown for Full period).
- The **doctor count** is the number of unique **Doctor Codes**. Profiles, rankings and tables group a doctor by cleaned **Doctor Name**, so a doctor who holds two codes is counted twice in the count but shown once in the tables; each doctor takes their most common speciality.
- Rows with a blank date for their own record type are never matched to a day and are left out.
""")
    kpi_row([kcard("Records in view", nf(len(scope)), note="after hospital and speciality filters"),
             kcard("Left out – transactions", nf(DROPPED["Transaction"]), note="blank appointment date"),
             kcard("Left out – cancellations", nf(DROPPED["Cancellation"]), note="blank cancel date"),
             kcard("Left out – refunds", nf(DROPPED["Refund"]), note="blank refund date")])
    with card():
        st.download_button("Download cleaned records for this selection (CSV)",
                           inr.to_csv(index=False).encode("utf-8-sig"), "cleaned_records.csv", "text/csv",
                           key="dl_clean_csv")


PAGES = {"Dashboard": page_dashboard, "Doctor-wise": page_doctors, "Doctor profile": page_profile,
         "Compare doctors": page_compare, "Speciality-wise": page_specs,
         "Speciality Insights": page_insights, "Notes & reports": page_data}
PAGES.get(view, page_dashboard)()
