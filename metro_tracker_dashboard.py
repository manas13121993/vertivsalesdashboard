#!/usr/bin/env python3
"""
Metro Tracker Dashboard
=======================
Builds a dark, vibrant, fully offline HTML dashboard from the Metro Tracker Excel file.

Covers every area of the tracker:
  * Order book      - SO, customer, metro line, ship-to, model, qty, value (Lacs)
  * Order status    - Billed / Under inspection / Planned / MFG cleared / MFG pending / Cancelled
  * Schedule        - Request date, New RD, overdue and ageing buckets
  * Manufacturing   - MFG clearance month, drawing approval, demand added
  * Quality         - Battery & UPS inspection, ITRs (UPS, Iso Xmer, SCVS, Cell booster),
                      Xmer cubicle, ATS, O/P PDU, ACDB
  * Actions         - Open remarks and requirements

Usage
-----
    pip install pandas openpyxl plotly
    python metro_tracker_dashboard.py --file "Metro Tracker_24122026.xlsx"
    python metro_tracker_dashboard.py --file tracker.xlsx --out dash.html --ref-date 2026-12-24 --no-open

It also writes a cleaned CSV (same name + _clean.csv) that can be used as a Power BI source.
"""
import argparse
import datetime as dt
import html
import re
import os
import webbrowser

import pandas as pd
import plotly.graph_objects as go

# --------------------------------------------------------------------------------------
# Theme
# --------------------------------------------------------------------------------------
BG = "#0B0F1A"
CARD = "#141A2E"
GRID = "#24304F"
TEXT = "#F2F5FF"
MUTED = "#B4BEDC"
VIBRANT = ["#00E5FF", "#FF2E93", "#FFD23F", "#00F5A0", "#B26BFF",
           "#FF8A3D", "#5AA2FF", "#FF5FB0", "#7CFF6B", "#4CC9F0", "#FFB703"]
STATUS_COLORS = {
    "Billed": "#00F5A0",
    "Under Inspection": "#FFD23F",
    "Production Planned": "#5AA2FF",
    "MFG Cleared - Awaiting Plan": "#B26BFF",
    "MFG Clearance Pending": "#FF8A3D",
    "Cancelled": "#FF5C7A",
}
STATUS_ORDER = list(STATUS_COLORS)
CHECK_COLORS = {
    "Completed": "#00F5A0", "Billed": "#4CC9F0", "In Progress": "#FFD23F",
    "Pending": "#FF8A3D", "Required": "#FF2E93", "Not Applicable": "#3A4566",
    "Not Updated": "#232B45",
}
ITEM_COLORS = {"UPS": "#00E5FF", "Battery": "#FF2E93", "BMS": "#FFD23F", "Spares": "#B26BFF"}

CHECK_COLS = ["Batt Insp Status", "UPS Insp Status", "UPS ITR Submitted", "Iso Xmer ITR",
              "SCVS ITR", "Cell Booster ITR", "Xmer Cub.", "ATS", "O/P PDU", "ACDB"]


# --------------------------------------------------------------------------------------
# Load and clean
# --------------------------------------------------------------------------------------
def _as_date(v):
    """Return a Timestamp for real dates; NaT for text, blanks and Excel zero-times."""
    if isinstance(v, (dt.datetime, pd.Timestamp)):
        return pd.Timestamp(v)
    if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
        return pd.Timestamp(v)
    return pd.NaT


def _txt(series):
    return series.astype(str).str.strip().str.lower().replace({"nan": "", "none": ""})


def customer_group(name):
    n = str(name).strip().lower()
    if "savex" in n:
        return "Savex Technologies"
    if "siemens" in n:
        return "Siemens"
    if "ingram" in n:
        return "Ingram Micro"
    if "alstom" in n:
        return "Alstom"
    return str(name).strip().title()


def norm_check(v):
    t = str(v).strip().lower()
    if t in ("", "nan", "none"):
        return "Not Updated"
    if t == "-":
        return "Not Applicable"
    if t.startswith("reqd") or t.startswith("req"):
        return "Required"
    if "billed" in t:
        return "Billed"
    if "progress" in t:
        return "In Progress"
    if "complete" in t:
        return "Completed"
    if "pending" in t:
        return "Pending"
    return str(v).strip().title()


def load_tracker(path, ref_date):
    raw = pd.read_excel(path, header=1)
    raw = raw.drop(columns=[c for c in raw.columns if str(c).startswith("Unnamed")])
    raw.columns = [str(c).strip() for c in raw.columns]
    df = raw[raw["SO"].notna()].copy()

    df["SO"] = df["SO"].astype(str).str.replace(r"\.0$", "", regex=True)
    df["SO Date"] = df["SO DATE"].apply(_as_date)
    df["Customer Group"] = df["Customer"].apply(customer_group)
    df["Customer"] = df["Customer"].astype(str).str.strip()
    df["Metro Line"] = df["Line"].fillna("Not specified").astype(str).str.strip()
    df["Ship To"] = (df["Ship"].astype(str).str.strip().str.title()
                     .replace({"Gujrat": "Gujarat"}))
    df["Item"] = (df["ITEM"].astype(str).str.strip()
                  .replace({"BATT": "Battery", "spares": "Spares", "Spares": "Spares"}))
    df["Model"] = df["Model"].astype(str).str.strip().str.rstrip(",")
    df["Qty"] = pd.to_numeric(df["Qty/set"], errors="coerce").fillna(0)
    df["Value Lacs"] = pd.to_numeric(df["In Lacs"], errors="coerce").fillna(0)

    df["Request Date"] = df["Request Date"].apply(_as_date)
    df["New RD"] = df["NEW RD"].apply(_as_date)
    df["PO Date"] = df["PO date"].apply(_as_date)
    df["MFG Clear Date"] = df["MFG Clr Date"].apply(_as_date)
    df["Demand Added Date"] = df["Demand Added"].apply(_as_date)
    df["Planned Dispatch"] = df["PD Max"].apply(_as_date)
    df["PR Date"] = df["PR"].apply(_as_date)
    df["Drawing Approval"] = (df["DRAWING APPROVAL"].fillna("Not Updated").astype(str)
                              .str.strip().str.title().replace({"Po Cancel": "PO Cancel"}))

    # ---- Order status (first rule that matches wins) ----
    mfg, bill, newrd = _txt(df["MFG Clr Date"]), _txt(df["Billing Date"]), _txt(df["NEW RD"])
    ups, req, rem = _txt(df["UPS Insp Status"]), _txt(df["Requirement"]), _txt(df["Remarks"])
    cancelled = mfg.eq("po cancel") | bill.eq("po cancel") | rem.str.contains("cancl|cancel")
    billed = bill.str.contains("billed") | ups.str.contains("billed") | newrd.eq("billed") | req.eq("billed")
    inspection = newrd.eq("under inspection") | ups.eq("in progress")
    planned = df["Planned Dispatch"].notna()
    mfg_pending = mfg.eq("pending") | df["MFG Clear Date"].isna()

    status = pd.Series("MFG Cleared - Awaiting Plan", index=df.index)
    status[mfg_pending] = "MFG Clearance Pending"
    status[planned] = "Production Planned"
    status[inspection] = "Under Inspection"
    status[billed] = "Billed"
    status[cancelled] = "Cancelled"
    df["Order Status"] = status
    df["Is Open"] = ~df["Order Status"].isin(["Billed", "Cancelled"])

    # ---- Schedule ----
    df["Due Date"] = df["New RD"].fillna(df["Request Date"])
    df["Days To Due"] = (df["Due Date"] - pd.Timestamp(ref_date)).dt.days
    df["RD Overdue"] = df["Is Open"] & (df["Request Date"] < pd.Timestamp(ref_date))

    def bucket(r):
        if not r["Is Open"]:
            return "Closed"
        d = r["Days To Due"]
        if pd.isna(d):
            return "No date"
        if d < 0:
            return "Overdue"
        if d <= 30:
            return "0-30 days"
        if d <= 90:
            return "31-90 days"
        if d <= 180:
            return "91-180 days"
        return "180+ days"
    df["Due Bucket"] = df.apply(bucket, axis=1)

    for c in CHECK_COLS:
        df[c + " (clean)"] = df[c].apply(norm_check)
    df["Remarks"] = df["Remarks"].fillna("").astype(str).str.strip()
    df["Requirement"] = df["Requirement"].fillna("").astype(str).str.strip()
    return df


# --------------------------------------------------------------------------------------
# Formatting helpers
# --------------------------------------------------------------------------------------
def fmt_l(v):
    return f"{v:,.2f} L"


def fmt_cr(v):
    return f"Rs {v / 100:,.2f} Cr"


def style(fig, title, height=380, legend=True):
    fig.update_layout(
        title=dict(text=title, x=0.01, font=dict(size=15, color=TEXT)),
        paper_bgcolor=CARD, plot_bgcolor=CARD, height=height,
        font=dict(family="Segoe UI, -apple-system, sans-serif", color=TEXT, size=12),
        margin=dict(l=12, r=16, t=52, b=12), showlegend=legend,
        legend=dict(orientation="h", y=-0.12, x=0, font=dict(color=MUTED, size=11),
                    bgcolor="rgba(0,0,0,0)"),
        hoverlabel=dict(bgcolor="#1E2742", bordercolor="#00E5FF", font=dict(color=TEXT)),
        colorway=VIBRANT,
    )
    fig.update_xaxes(gridcolor=GRID, zerolinecolor=GRID, color="#D5DCF2", automargin=True, tickfont=dict(size=12))
    fig.update_yaxes(gridcolor=GRID, zerolinecolor=GRID, color="#D5DCF2", automargin=True, tickfont=dict(size=12))
    return fig


def donut(labels, values, colors, title, center):
    fig = go.Figure(go.Pie(
        labels=labels, values=values, hole=0.58, sort=False,
        marker=dict(colors=colors, line=dict(color=CARD, width=3)),
        textinfo="percent", textfont=dict(color="#0B0F1A", size=12),
        hovertemplate="<b>%{label}</b><br>%{value:,.2f}<br>%{percent}<extra></extra>"))
    fig.add_annotation(text=center, showarrow=False, font=dict(size=16, color=TEXT))
    style(fig, title, 380)
    fig.update_layout(legend=dict(orientation="v", y=0.5, x=1.02))
    return fig


# --------------------------------------------------------------------------------------
# Charts
# --------------------------------------------------------------------------------------
def build_charts(df, ref_date, metric="Value Lacs"):
    df0 = df
    df = df.copy()
    qty_mode = metric == "Qty"
    unit = "sets" if qty_mode else "L"
    if qty_mode:
        df["Value Lacs"] = df["Qty"]
    live = df[df["Order Status"] != "Cancelled"]
    open_ = df[df["Is Open"]]
    charts = {}

    # 1 Column: value by customer, stacked by item
    g = live.pivot_table(index="Customer Group", columns="Item", values="Value Lacs",
                         aggfunc="sum", fill_value=0)
    g = g.loc[g.sum(axis=1).sort_values(ascending=False).index]
    fig = go.Figure()
    for it in g.columns:
        fig.add_bar(x=g.index, y=g[it], name=it, marker_color=ITEM_COLORS.get(it, "#4CC9F0"),
                    hovertemplate="%{x}<br>" + it + ": %{y:,.2f} L<extra></extra>")
    for x, t in g.sum(axis=1).items():
        fig.add_annotation(x=x, y=t, text=f"<b>{t:,.2f} L</b>", showarrow=False, yshift=12,
                           font=dict(color=TEXT, size=12))
    charts["cust"] = style(fig, "Order value by customer and item (Lacs)", 400).update_layout(barmode="stack")

    # 2 Bar: value by metro line, coloured by open share
    l = live.groupby("Metro Line").agg(v=("Value Lacs", "sum"), n=("SO", "size")).sort_values("v")
    fig = go.Figure(go.Bar(
        y=l.index, x=l["v"], orientation="h",
        marker=dict(color=l["v"], colorscale=[[0, "#3D8BFF"], [0.5, "#B26BFF"], [1, "#FF2E93"]]),
        text=[f"{v:,.2f} L  |  {n} lines" for v, n in zip(l["v"], l["n"])],
        textposition="outside", textfont=dict(color=TEXT),
        hovertemplate="<b>%{y}</b><br>%{x:,.2f} L<extra></extra>"))
    fig.update_xaxes(range=[0, l["v"].max() * 1.35])
    charts["line"] = style(fig, "Order value by metro line / project (Lacs)", 430, legend=False)

    # 3 Donut: status by value
    s = df.groupby("Order Status")["Value Lacs"].sum().reindex(STATUS_ORDER).fillna(0)
    charts["status_val"] = donut(s.index, s.values, [STATUS_COLORS[k] for k in s.index],
                                 "Order status mix by value",
                                 f"<b>{df['Value Lacs'].sum() / 100:,.2f} Cr</b><br><span style='font-size:11px'>total</span>")

    # 4 Donut: item mix
    it = live.groupby("Item")["Value Lacs"].sum().sort_values(ascending=False)
    charts["item"] = donut(it.index, it.values, [ITEM_COLORS.get(k, "#4CC9F0") for k in it.index],
                           "Product mix by value", f"<b>{len(live)}</b><br><span style='font-size:11px'>line items</span>")

    # 5 Column: delivery pipeline by request month, stacked by status
    p = live.dropna(subset=["Request Date"]).copy()
    p["RD Month"] = p["Request Date"].dt.to_period("M").dt.to_timestamp()
    pv = p.pivot_table(index="RD Month", columns="Order Status", values="Value Lacs",
                       aggfunc="sum", fill_value=0).sort_index()
    fig = go.Figure()
    for st in STATUS_ORDER:
        if st in pv.columns:
            fig.add_bar(x=pv.index, y=pv[st], name=st, marker_color=STATUS_COLORS[st],
                        hovertemplate="%{x|%b %Y}<br>" + st + ": %{y:,.2f} L<extra></extra>")
    fig.add_vline(x=pd.Timestamp(ref_date), line=dict(color="#FFFFFF", dash="dot", width=1.5))
    fig.add_annotation(x=pd.Timestamp(ref_date), y=1.02, yref="paper", text="Today", showarrow=False,
                       font=dict(color=TEXT, size=11))
    fig.update_xaxes(tickformat="%b %y", dtick="M1")
    charts["pipeline"] = style(fig, "Customer request date pipeline by month and status (Lacs)", 420).update_layout(barmode="stack")

    # 6 Column: ageing of open value against due date
    order = ["Overdue", "0-30 days", "31-90 days", "91-180 days", "180+ days", "No date"]
    a = open_.groupby("Due Bucket")["Value Lacs"].agg(["sum", "size"]).reindex(order).fillna(0)
    cols = ["#FF5C7A", "#FF8A3D", "#FFD23F", "#00E5FF", "#00F5A0", "#3A4566"]
    fig = go.Figure(go.Bar(x=a.index, y=a["sum"], marker_color=cols,
                           text=[f"{v:,.2f} L<br>{int(n)} lines" for v, n in zip(a["sum"], a["size"])],
                           textposition="outside", textfont=dict(color=TEXT),
                           hovertemplate="%{x}: %{y:,.2f} L<extra></extra>"))
    fig.update_yaxes(range=[0, max(a["sum"].max() * 1.3, 1)])
    charts["ageing"] = style(fig, "Open order value by time to due date (New RD, else RD)", 400, legend=False)

    # 7 Bar: ship-to
    sh = live.groupby("Ship To")["Value Lacs"].sum().sort_values()
    fig = go.Figure(go.Bar(y=sh.index, x=sh.values, orientation="h",
                           marker_color=VIBRANT[:len(sh)][::-1],
                           text=[fmt_l(v) for v in sh.values], textposition="outside",
                           textfont=dict(color=TEXT), hovertemplate="%{y}: %{x:,.2f} L<extra></extra>"))
    fig.update_xaxes(range=[0, sh.max() * 1.3])
    charts["ship"] = style(fig, "Order value by ship-to location (Lacs)", 400, legend=False)

    # 8 Stacked bar: inspection & ITR checklist
    order_c = list(CHECK_COLORS)
    m = pd.DataFrame({c: df[c + " (clean)"].value_counts() for c in CHECK_COLS}).T.reindex(columns=order_c).fillna(0)
    m = m.iloc[::-1]
    fig = go.Figure()
    for st in order_c:
        fig.add_bar(y=m.index, x=m[st], name=st, orientation="h", marker_color=CHECK_COLORS[st],
                    hovertemplate="%{y}<br>" + st + ": %{x} lines<extra></extra>")
    charts["checks"] = style(fig, "Inspection, ITR and accessory checklist status (line items)", 460).update_layout(barmode="stack")

    # 9 Column: MFG clearance month
    mc = live.dropna(subset=["MFG Clear Date"]).copy()
    mc["M"] = mc["MFG Clear Date"].dt.to_period("M").dt.to_timestamp()
    mg = mc.groupby("M").agg(v=("Value Lacs", "sum"), n=("SO", "size")).sort_index()
    pend = live[live["Order Status"] == "MFG Clearance Pending"]
    fig = go.Figure(go.Bar(x=mg.index.strftime("%b %y"), y=mg["v"], name="Cleared",
                           marker=dict(color=mg["v"], colorscale=[[0, "#4CC9F0"], [1, "#00F5A0"]]),
                           text=[f"{n}" for n in mg["n"]], textposition="outside",
                           textfont=dict(color=TEXT),
                           hovertemplate="%{x}: %{y:,.2f} L<extra></extra>"))
    fig.add_bar(x=["Pending"], y=[pend["Value Lacs"].sum()], name="Pending", marker_color="#FF8A3D",
                text=[f"{len(pend)}"], textposition="outside", textfont=dict(color=TEXT))
    fig.update_yaxes(range=[0, max(mg["v"].max(), pend["Value Lacs"].sum()) * 1.25])
    charts["mfg"] = style(fig, "Manufacturing clearance by month (value in Lacs, label = line items)", 400)

    # 10 Donut: drawing approval
    da = df["Drawing Approval"].value_counts()
    dcol = {"Submitted": "#00F5A0", "Pending": "#FF8A3D", "PO Cancel": "#FF5C7A", "Not Updated": "#3A4566"}
    charts["drawing"] = donut(da.index, da.values, [dcol.get(k, "#B26BFF") for k in da.index],
                              "Drawing approval status (line items)",
                              f"<b>{da.get('Submitted', 0) / da.sum() * 100:,.0f}%</b><br><span style='font-size:11px'>submitted</span>")

    # 11 Column: bookings by SO month
    b = df.dropna(subset=["SO Date"]).copy()
    b["Q"] = b["SO Date"].dt.to_period("Q").astype(str)
    bq = b.groupby("Q").agg(v=("Value Lacs", "sum"), so=("SO", "nunique")).sort_index()
    fig = go.Figure(go.Bar(x=bq.index, y=bq["v"],
                           marker=dict(color=bq["v"], colorscale=[[0, "#B26BFF"], [1, "#00E5FF"]]),
                           text=[f"{so} SO" for so in bq["so"]], textposition="outside",
                           textfont=dict(color=TEXT),
                           hovertemplate="%{x}: %{y:,.2f} L<extra></extra>"))
    fig.update_yaxes(range=[0, bq["v"].max() * 1.25])
    charts["booking"] = style(fig, "Order booking by SO quarter (value in Lacs)", 400, legend=False)

    # 12 Bar: top 10 SOs
    t = (live.groupby(["SO", "Customer Group", "Metro Line"])["Value Lacs"].sum()
         .reset_index().nlargest(10, "Value Lacs").iloc[::-1])
    fig = go.Figure(go.Bar(
        y=t["SO"] + "  " + t["Metro Line"], x=t["Value Lacs"], orientation="h",
        marker_color=[VIBRANT[i % len(VIBRANT)] for i in range(len(t))],
        text=[fmt_l(v) for v in t["Value Lacs"]], textposition="outside", textfont=dict(color=TEXT),
        customdata=t["Customer Group"],
        hovertemplate="SO %{y}<br>%{customdata}<br>%{x:,.2f} L<extra></extra>"))
    fig.update_xaxes(range=[0, t["Value Lacs"].max() * 1.3])
    charts["top"] = style(fig, "Top 10 sales orders by value (Lacs)", 440, legend=False)

    # 13 Table: open action items
    _o = df0[df0["Is Open"]]
    act = _o[(_o["Remarks"] != "") | (open_["Requirement"] != "") | _o["RD Overdue"]].copy()
    act = act.sort_values(["Days To Due", "Value Lacs"], ascending=[True, False]).head(40)
    fill = [["#2A1220" if o else CARD for o in act["RD Overdue"]]]
    fig = go.Figure(go.Table(
        columnwidth=[90, 90, 90, 60, 90, 80, 210, 150],
        header=dict(values=["SO", "Customer", "Metro line", "Value L", "Status", "Due date", "Remarks", "Requirement"],
                    fill_color="#1E2742", font=dict(color="#00E5FF", size=12), align="left", height=30),
        cells=dict(values=[act["SO"], act["Customer Group"], act["Metro Line"],
                           act["Value Lacs"].map(lambda v: f"{v:,.2f}"), act["Order Status"],
                           act["Due Date"].dt.strftime("%d-%b-%y").fillna("-"),
                           act["Remarks"].replace("", "-"), act["Requirement"].replace("", "-")],
                   fill_color=fill * 8, font=dict(color=TEXT, size=11), align="left", height=26,
                   line_color=GRID)))
    charts["actions"] = style(fig, "Open action items (red rows: request date already passed)", 520, legend=False)
    # ---- unit / exact-value post-processing ----
    pat = re.compile(r"(\d) L\b")
    def fix(t):
        if not isinstance(t, str):
            return t
        if qty_mode:
            t = pat.sub(lambda m: m.group(1) + " sets", t)
            t = re.sub(r"(\d),?(\d*)\.00\b", lambda m: m.group(0)[:-3], t)
            t = t.replace("(Lacs)", "(sets)").replace("value in Lacs", "qty in sets").replace("Order value", "Order quantity").replace("Open order value", "Open order quantity")
        return t
    for key, f in charts.items():
        if key == "actions":
            continue
        if f.layout.title.text:
            f.layout.title.text = fix(f.layout.title.text)
        for a in f.layout.annotations:
            a.text = fix(a.text)
        for tr in f.data:
            if getattr(tr, "hovertemplate", None):
                tr.hovertemplate = fix(tr.hovertemplate).replace(" L<", f" {unit}<")
            if getattr(tr, "text", None) is not None and not isinstance(tr.text, str):
                tr.text = [fix(x) for x in tr.text]
            if tr.type == "bar":
                tr.cliponaxis = False
    return charts


# --------------------------------------------------------------------------------------
# KPIs
# --------------------------------------------------------------------------------------
def kpis(df, ref_date):
    tot = df["Value Lacs"].sum()
    can = df.loc[df["Order Status"] == "Cancelled", "Value Lacs"].sum()
    net = tot - can
    billed = df.loc[df["Order Status"] == "Billed", "Value Lacs"].sum()
    open_v = df.loc[df["Is Open"], "Value Lacs"].sum()
    overdue = df.loc[df["RD Overdue"], "Value Lacs"].sum()
    insp = df.loc[df["Order Status"] == "Under Inspection", "Value Lacs"].sum()
    mfgp = df.loc[df["Order Status"] == "MFG Clearance Pending", "Value Lacs"].sum()
    live = df[df["Order Status"] != "Cancelled"]
    dwg = (live["Drawing Approval"] == "Submitted").mean() * 100
    itr = df[[c + " (clean)" for c in CHECK_COLS]].stack()
    itr = itr[~itr.isin(["Not Applicable", "Not Updated"])]
    itr_done = itr.isin(["Completed", "Billed"]).mean() * 100 if len(itr) else 0
    return [
        dict(label="Total order book", value=fmt_cr(tot), sub=f"{fmt_l(tot)} | {df['SO'].nunique()} SOs | {len(df)} lines",
             color="#00E5FF", pct=None),
        dict(label="Cancelled PO lines", value=f"{int((df['Order Status'] == 'Cancelled').sum())} lines",
             sub=f"{fmt_l(can)} value | {df.loc[df['Order Status'] == 'Cancelled', 'SO'].nunique()} SOs", color="#B26BFF", pct=None),
        dict(label="Billed", value=fmt_cr(billed), sub=f"{(billed / net * 100) if net else 0:,.2f}% of net book",
             color="#00F5A0", pct=billed / net * 100 if net else 0),
        dict(label="Open to execute", value=fmt_cr(open_v), sub=f"{int(df['Is Open'].sum())} open lines",
             color="#3D8BFF", pct=open_v / net * 100 if net else 0),
        dict(label="Under inspection", value=fmt_cr(insp), sub=f"{int((df['Order Status'] == 'Under Inspection').sum())} lines awaiting / in inspection",
             color="#FFD23F", pct=insp / net * 100 if net else 0),
        dict(label="MFG clearance pending", value=fmt_cr(mfgp), sub=f"{int((df['Order Status'] == 'MFG Clearance Pending').sum())} lines not cleared",
             color="#FF8A3D", pct=mfgp / net * 100 if net else 0),
        dict(label="Past request date, open", value=fmt_cr(overdue),
             sub=f"{int(df['RD Overdue'].sum())} lines past RD | {int((df['Due Bucket'] == 'Overdue').sum())} past New RD",
             color="#FF5C7A", pct=overdue / net * 100 if net else 0),
        dict(label="Drawing approval / ITR done", value=f"{dwg:,.0f}% / {itr_done:,.0f}%",
             sub=f"Total qty {int(df['Qty'].sum()):,} sets", color="#FF2E93", pct=itr_done),
    ]


def kpi_html(k):
    bar = ""
    if k["pct"] is not None:
        bar = (f"<div class='bar'><span style='width:{min(max(k['pct'], 0), 100):.1f}%;"
               f"background:{k['color']}'></span></div>")
    return (f"<div class='kpi' style='--c:{k['color']}'><div class='lbl'><i></i>{html.escape(k['label'])}</div>"
            f"<div class='val'>{html.escape(k['value'])}</div>{bar}"
            f"<div class='sub'>{html.escape(k['sub'])}</div></div>")


# --------------------------------------------------------------------------------------
# Page
# --------------------------------------------------------------------------------------
CSS = f"""
*{{box-sizing:border-box}} body{{margin:0;background:{BG};color:{TEXT};
font-family:'Segoe UI',-apple-system,BlinkMacSystemFont,sans-serif}}
header{{padding:22px 28px 8px;display:flex;justify-content:space-between;align-items:flex-end;flex-wrap:wrap;gap:8px}}
h1{{margin:0;font-size:26px;font-weight:800;background:linear-gradient(90deg,#00E5FF,#FF2E93,#FFD23F);
-webkit-background-clip:text;background-clip:text;color:transparent}}
.meta{{color:{MUTED};font-size:13px}}
.wrap{{padding:10px 28px 30px}}
.kpis{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px;margin-bottom:18px}}
.kpi{{background:linear-gradient(145deg,{CARD},#10162A);border:1px solid {GRID};border-radius:14px;
padding:16px 18px;box-shadow:0 0 22px -10px var(--c);transition:transform .2s}}
.kpi:hover{{transform:translateY(-2px);box-shadow:0 0 28px -6px var(--c)}}
.lbl{{color:{MUTED};font-size:12px;font-weight:600;text-transform:uppercase;letter-spacing:.06em;display:flex;align-items:center;gap:8px}}
.lbl i{{width:9px;height:9px;border-radius:50%;background:var(--c);box-shadow:0 0 8px var(--c)}}
.val{{font-size:clamp(20px,2.2vw,32px);font-weight:800;margin:8px 0 6px;color:var(--c);
font-variant-numeric:tabular-nums;white-space:nowrap}}
.sub{{color:{MUTED};font-size:12px}}
.bar{{height:5px;background:#232B45;border-radius:4px;overflow:hidden;margin-bottom:8px}}
.bar span{{display:block;height:100%;border-radius:4px}}
.grid{{display:grid;grid-template-columns:repeat(12,minmax(0,1fr));gap:16px}}
.card{{background:{CARD};border:1px solid {GRID};border-radius:14px;padding:6px;overflow:hidden}}
.s12{{grid-column:span 12}} .s8{{grid-column:span 8}} .s7{{grid-column:span 7}} .s6{{grid-column:span 6}}
.s5{{grid-column:span 5}} .s4{{grid-column:span 4}}
h2{{font-size:14px;color:{MUTED};text-transform:uppercase;letter-spacing:.08em;margin:26px 0 10px}}
footer{{color:{MUTED};font-size:12px;padding:0 28px 24px}}
@media(max-width:1100px){{.kpis{{grid-template-columns:repeat(2,minmax(0,1fr))}}
.s8,.s7,.s6,.s5,.s4{{grid-column:span 12}}}}
@media(max-width:560px){{.kpis{{grid-template-columns:1fr}} .wrap,header{{padding-left:14px;padding-right:14px}}}}
"""


def build_html(df, path, ref_date):
    charts = build_charts(df, ref_date)
    first = [True]

    def ch(key, span):
        inc = "inline" if first[0] else False
        first[0] = False
        div = charts[key].to_html(full_html=False, include_plotlyjs=inc,
                                  config={"displaylogo": False, "responsive": True})
        return f"<div class='card {span}'>{div}</div>"

    body = f"""
<header><div><h1>Metro Projects Order Tracker</h1>
<div class='meta'>UPS, battery and BMS orders for metro and rail projects</div></div>
<div class='meta'>Source: {html.escape(os.path.basename(path))} | {len(df)} line items | as of {pd.Timestamp(ref_date):%d %b %Y}</div></header>
<div class='wrap'>
<div class='kpis'>{''.join(kpi_html(k) for k in kpis(df, ref_date))}</div>
<div class='grid'>{ch('status_val', 's4')}{ch('cust', 's8')}</div>
<h2>Projects and locations</h2>
<div class='grid'>{ch('line', 's7')}{ch('item', 's5')}{ch('ship', 's6')}{ch('top', 's6')}</div>
<h2>Delivery schedule</h2>
<div class='grid'>{ch('pipeline', 's8')}{ch('ageing', 's4')}{ch('booking', 's6')}{ch('mfg', 's6')}</div>
<h2>Engineering and quality</h2>
<div class='grid'>{ch('checks', 's8')}{ch('drawing', 's4')}</div>
<h2>Actions</h2>
<div class='grid'>{ch('actions', 's12')}</div>
</div>
<footer>Values in Rs Lacs (1 Cr = 100 Lacs). Status rules: Cancelled if PO cancelled; Billed if billing date, UPS
inspection or New RD says billed; Under inspection if New RD says under inspection or UPS inspection in progress;
Production planned if a planned dispatch date exists; otherwise MFG cleared or MFG clearance pending.</footer>"""
    return f"<!doctype html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Metro Tracker Dashboard</title><style>{CSS}</style></head><body>{body}</body></html>"


def main():
    ap = argparse.ArgumentParser(description="Metro Tracker dark dashboard")
    ap.add_argument("--file", default="Metro Tracker_24122026.xlsx")
    ap.add_argument("--out", default="metro_tracker_dashboard.html")
    ap.add_argument("--ref-date", default=dt.date.today().isoformat(), help="Date used for overdue checks (YYYY-MM-DD)")
    ap.add_argument("--no-open", action="store_true")
    a = ap.parse_args()

    df = load_tracker(a.file, a.ref_date)
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(build_html(df, a.file, a.ref_date))
    csv = os.path.splitext(a.out)[0] + "_clean.csv"
    df.drop(columns=[c for c in df.columns if c in ("trim",)]).to_csv(csv, index=False)
    print(f"Dashboard written: {os.path.abspath(a.out)}\nClean data written: {os.path.abspath(csv)}")
    if not a.no_open:
        webbrowser.open("file://" + os.path.abspath(a.out))


if __name__ == "__main__":
    main()
