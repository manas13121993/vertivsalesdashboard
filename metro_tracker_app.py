#!/usr/bin/env python3
"""
Metro Tracker - Streamlit app (dark, vibrant)
=============================================
Interactive version of metro_tracker_dashboard.py with filters, tabs and downloads.

Folder layout (keep these together):
    metro_tracker_app.py            <- this file
    metro_tracker_dashboard.py      <- cleaning + chart functions (reused)
    .streamlit/config.toml          <- dark theme

Run:
    pip install streamlit pandas openpyxl plotly
    streamlit run metro_tracker_app.py

Upload the day's tracker in the sidebar, or place it next to this file as
"Metro Tracker_*.xlsx" and it is picked up automatically (newest file wins).
"""
import datetime as dt
import glob
import hmac
import io
import os

import pandas as pd
import streamlit as st

import metro_tracker_dashboard as core

st.set_page_config(page_title="Metro Projects Order Tracker", page_icon="🚇", layout="wide")

# ------------------------------------------------------------------ styling
st.markdown(f"""
<style>
.stApp {{ background:{core.BG}; }}
[data-testid="stSidebar"] {{ background:#0F1424; border-right:1px solid {core.GRID}; }}
.block-container {{ padding-top:1.4rem; max-width:100%; }}
h1.title {{ margin:0; font-size:28px; font-weight:800;
  background:linear-gradient(90deg,#00E5FF,#FF2E93,#FFD23F);
  -webkit-background-clip:text; background-clip:text; color:transparent; }}
.meta {{ color:{core.MUTED}; font-size:13px; margin-bottom:12px; }}
.kpis {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:14px; margin:6px 0 18px; }}
.kpi {{ background:linear-gradient(145deg,{core.CARD},#10162A); border:1px solid {core.GRID};
  border-radius:14px; padding:14px 16px; box-shadow:0 0 22px -10px var(--c); transition:transform .2s; }}
.kpi:hover {{ transform:translateY(-2px); box-shadow:0 0 28px -6px var(--c); }}
.lbl {{ color:{core.MUTED}; font-size:12px; font-weight:600; text-transform:uppercase; letter-spacing:.06em;
  display:flex; align-items:center; gap:8px; }}
.lbl i {{ width:9px; height:9px; border-radius:50%; background:var(--c); box-shadow:0 0 8px var(--c); }}
.val {{ font-size:clamp(18px,2vw,30px); font-weight:800; margin:8px 0 6px; color:var(--c);
  font-variant-numeric:tabular-nums; white-space:nowrap; }}
.sub {{ color:{core.MUTED}; font-size:12px; }}
.bar {{ height:5px; background:#232B45; border-radius:4px; overflow:hidden; margin-bottom:8px; }}
.bar span {{ display:block; height:100%; border-radius:4px; }}
[data-testid="stPlotlyChart"] {{ background:{core.CARD}; border:1px solid {core.GRID}; border-radius:14px; padding:4px; }}
.stTabs [data-baseweb="tab"] {{ font-weight:600; }}
.stTabs [aria-selected="true"] {{ color:#00E5FF !important; }}
@media (max-width:1100px) {{ .kpis {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} }}
@media (max-width:560px)  {{ .kpis {{ grid-template-columns:1fr; }} }}
</style>""", unsafe_allow_html=True)


# ------------------------------------------------------------------ access control
def _secret(key, default=None):
    try:
        return st.secrets.get(key, os.environ.get(key.upper(), default))
    except Exception:
        return os.environ.get(key.upper(), default)


def check_password():
    """Password gate. Set app_password in .streamlit/secrets.toml or env APP_PASSWORD."""
    pw = _secret("app_password")
    if not pw or st.session_state.get("auth_ok"):
        return
    st.markdown("<h1 class='title'>Metro Projects Order Tracker</h1>", unsafe_allow_html=True)
    entered = st.text_input("Team password", type="password")
    if entered:
        if hmac.compare_digest(entered, str(pw)):
            st.session_state["auth_ok"] = True
            st.rerun()
        st.error("Incorrect password.")
    st.stop()


check_password()


# ------------------------------------------------------------------ data
@st.cache_data(show_spinner="Reading tracker...")
def load(file_bytes: bytes, ref_date: str) -> pd.DataFrame:
    return core.load_tracker(io.BytesIO(file_bytes), ref_date)


def find_local_file():
    """Newest 'Metro Tracker*.xlsx' in TRACKER_DIR (shared folder) or next to this file."""
    folder = _secret("tracker_dir") or os.path.dirname(os.path.abspath(__file__))
    files = sorted(glob.glob(os.path.join(folder, "Metro Tracker*.xlsx")), key=os.path.getmtime)
    return files[-1] if files else None


def show(fig):
    st.plotly_chart(fig, use_container_width=True, theme=None, config={"displaylogo": False, "responsive": True})


with st.sidebar:
    st.markdown("### 📂 Tracker file")
    up = st.file_uploader("Upload Metro Tracker (.xlsx)", type=["xlsx"])
    ref = st.date_input("As-of date (for overdue checks)", value=dt.date.today())

if up is not None:
    raw_bytes, src_name = up.getvalue(), up.name
else:
    local = find_local_file()
    if not local:
        st.markdown("<h1 class='title'>Metro Projects Order Tracker</h1>", unsafe_allow_html=True)
        st.info("Upload the Metro Tracker Excel file in the sidebar to start.")
        st.stop()
    raw_bytes, src_name = open(local, "rb").read(), os.path.basename(local)

df_all = load(raw_bytes, ref.isoformat())

# ------------------------------------------------------------------ filters
with st.sidebar:
    st.markdown("### 🎛️ Filters")

    def ms(label, col):
        opts = sorted(df_all[col].dropna().unique().tolist())
        return st.multiselect(label, opts, placeholder="All")

    f_cust = ms("Customer", "Customer Group")
    f_line = ms("Metro line / project", "Metro Line")
    f_item = ms("Item", "Item")
    f_ship = ms("Ship to", "Ship To")
    f_stat = st.multiselect("Order status", core.STATUS_ORDER, placeholder="All")
    f_so = ms("Sales order", "SO")
    st.markdown("### 📏 Values and quantities")
    metric_label = st.radio("Charts show", ["Value (Lacs)", "Quantity (sets)"], horizontal=True)
    vmax = float(df_all["Value Lacs"].max())
    qmax = float(df_all["Qty"].max())
    v_rng = st.slider("Line value (Lacs)", 0.0, vmax, (0.0, vmax), step=0.5)
    q_rng = st.slider("Quantity per line (sets)", 0, int(qmax), (0, int(qmax)))
    hide_zero = st.toggle("Hide zero-value lines", value=False)
    open_only = st.toggle("Open lines only", value=False)
    overdue_only = st.toggle("Past request date only", value=False)

    dmin, dmax = df_all["Request Date"].min(), df_all["Request Date"].max()
    rd = None
    if pd.notna(dmin) and pd.notna(dmax) and dmin < dmax:
        rd = st.slider("Request date range", min_value=dmin.date(), max_value=dmax.date(),
                       value=(dmin.date(), dmax.date()), format="DD MMM YY")

df = df_all.copy()
for vals, col in [(f_cust, "Customer Group"), (f_line, "Metro Line"), (f_item, "Item"),
                  (f_ship, "Ship To"), (f_stat, "Order Status"), (f_so, "SO")]:
    if vals:
        df = df[df[col].isin(vals)]
df = df[df["Value Lacs"].between(*v_rng) & df["Qty"].between(*q_rng)]
if hide_zero:
    df = df[df["Value Lacs"] > 0]
if open_only:
    df = df[df["Is Open"]]
if overdue_only:
    df = df[df["RD Overdue"]]
if rd and (rd[0] > dmin.date() or rd[1] < dmax.date()):
    df = df[df["Request Date"].dt.date.between(rd[0], rd[1])]

# ------------------------------------------------------------------ header + KPIs
st.markdown("<h1 class='title'>Metro Projects Order Tracker</h1>", unsafe_allow_html=True)
st.markdown(f"<div class='meta'>Source: {src_name} | showing {len(df)} of {len(df_all)} line items | "
            f"as of {ref:%d %b %Y} | values in Rs Lacs (1 Cr = 100 L)</div>", unsafe_allow_html=True)

if df.empty or (df["Order Status"] != "Cancelled").sum() == 0:
    st.warning("No active order lines match these filters. Clear a filter in the sidebar.")
    st.stop()

st.markdown("<div class='kpis'>" + "".join(core.kpi_html(k) for k in core.kpis(df, ref.isoformat()))
            + "</div>", unsafe_allow_html=True)

METRIC = "Qty" if metric_label.startswith("Quantity") else "Value Lacs"
charts = core.build_charts(df, ref.isoformat(), METRIC)

# ------------------------------------------------------------------ tabs
t1, t2, t3, t4, t5, t6 = st.tabs(["📊 Overview", "🚇 Projects & locations", "🗓️ Delivery schedule",
                                  "🔍 Engineering & quality", "⚠️ Action items", "📄 Data"])

with t1:
    c1, c2 = st.columns([1, 2])
    with c1: show(charts["status_val"])
    with c2: show(charts["cust"])
    c3, c4 = st.columns(2)
    with c3: show(charts["item"])
    with c4: show(charts["top"])

with t2:
    c1, c2 = st.columns([3, 2])
    with c1: show(charts["line"])
    with c2: show(charts["ship"])
    # line x status summary
    piv = (df.pivot_table(index="Metro Line", columns="Order Status", values="Value Lacs",
                          aggfunc="sum", fill_value=0)
             .reindex(columns=[s for s in core.STATUS_ORDER if s in df["Order Status"].unique()]))
    piv["Total"] = piv.sum(axis=1)
    st.markdown("##### Value by metro line and status (Lacs)")
    st.dataframe(piv.sort_values("Total", ascending=False).style.format("{:,.1f}")
                 .map(lambda v: "color:#00E5FF;font-weight:700", subset=["Total"]), use_container_width=True)

with t3:
    show(charts["pipeline"])
    c1, c2, c3 = st.columns(3)
    with c1: show(charts["ageing"])
    with c2: show(charts["booking"])
    with c3: show(charts["mfg"])

with t4:
    c1, c2 = st.columns([2, 1])
    with c1: show(charts["checks"])
    with c2: show(charts["drawing"])
    st.markdown("##### Checklist by sales order")
    chk_cols = [c + " (clean)" for c in core.CHECK_COLS]
    grid = df[["SO", "Metro Line", "Item"] + chk_cols].rename(columns=lambda c: c.replace(" (clean)", ""))
    colour = {k: f"background-color:{v};color:{'#0B0F1A' if k not in ('Not Applicable', 'Not Updated') else '#8C97B8'}"
              for k, v in core.CHECK_COLORS.items()}
    st.dataframe(grid.style.map(lambda v: colour.get(v, ""), subset=core.CHECK_COLS),
                 use_container_width=True, height=460, hide_index=True)

with t5:
    open_ = df[df["Is Open"]]
    act = open_[(open_["Remarks"] != "") | (open_["Requirement"] != "") | open_["RD Overdue"]]
    act = act.sort_values(["Days To Due", "Value Lacs"], ascending=[True, False])
    c1, c2, c3 = st.columns(3)
    c1.metric("Open action lines", len(act))
    c2.metric("Value at stake", f"{act['Value Lacs'].sum():,.1f} L")
    c3.metric("Past request date", int(act["RD Overdue"].sum()))
    view = act[["SO", "Customer Group", "Metro Line", "Item", "Value Lacs", "Order Status",
                "Request Date", "Due Date", "Days To Due", "Remarks", "Requirement"]]

    def row_style(r):
        return ["background-color:#3A1426" if act.loc[r.name, "RD Overdue"] else ""] * len(r)

    st.dataframe(view.style.apply(row_style, axis=1)
                 .map(lambda s: f"color:{core.STATUS_COLORS.get(s, '#E8ECF8')};font-weight:600",
                      subset=["Order Status"])
                 .format({"Value Lacs": "{:,.1f}", "Request Date": "{:%d-%b-%y}",
                          "Due Date": "{:%d-%b-%y}", "Days To Due": "{:,.0f}"}, na_rep="-"),
                 use_container_width=True, height=520, hide_index=True)
    st.caption("Red rows: customer request date has already passed and the line is still open.")

with t6:
    st.dataframe(df, use_container_width=True, height=520, hide_index=True)
    c1, c2 = st.columns(2)
    c1.download_button("⬇️ Download filtered data (CSV)", df.to_csv(index=False).encode("utf-8"),
                       file_name=f"metro_tracker_filtered_{ref:%Y%m%d}.csv", mime="text/csv")
    c2.download_button("⬇️ Download static HTML dashboard",
                       core.build_html(df, src_name, ref.isoformat()).encode("utf-8"),
                       file_name=f"metro_tracker_dashboard_{ref:%Y%m%d}.html", mime="text/html")

st.caption("Status rules: Cancelled if PO cancelled; Billed if billing date, UPS inspection or New RD says billed; "
           "Under inspection if New RD says under inspection or UPS inspection in progress; Production planned "
           "if a planned dispatch date exists; otherwise MFG cleared or MFG clearance pending.")
