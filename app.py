"""
PESCO MART Sales Analytics - single-file Streamlit app.

Where the data comes from (first one found wins):
  1. data/pesco_sales.csv (+ pesco_orders.csv, pesco_stock.csv)   <- small prebuilt files
  2. the raw folders inside the repo:
       data/PESCO MART/PESCO MART Daily by Location/<Location>/<d-Mon-YYYY>.csv
       data/PESCO MART/PESCO MART Daily by Location/<Mon>_<YYYY>_All_locations_by_Tax.xlsx|csv
       data/Current stock/<Location>/<stock report>
"""
import calendar
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

ROOT = Path(__file__).parent
DATA_DIR = ROOT / "data"
LOCATION_FIX = {"alakia": "Alakia", "elebu": "Elebu", "olodo": "Olodo", "oldo": "Olodo"}
LOCATION_COLORS = {"Alakia": "#1f77b4", "Elebu": "#e8590c", "Olodo": "#2ca02c"}
SKIP_WORDS = ("Combined", "Performance", "Report", "Summary", "week")

st.set_page_config(page_title="PESCO MART Analytics", page_icon="🛒", layout="wide")


# ═════════════════════════ password (optional) ═════════════════════════
def check_password() -> bool:
    try:
        expected = st.secrets["app_password"]
    except Exception:
        return True  # no password configured
    if st.session_state.get("auth"):
        return True
    st.title("🛒 PESCO MART Analytics")
    pw = st.text_input("Password", type="password")
    if pw:
        if pw == expected:
            st.session_state["auth"] = True
            st.rerun()
        else:
            st.error("Wrong password")
    return False


if not check_password():
    st.stop()


# ═════════════════════════ data loading ═════════════════════════
def clean_location(name) -> str:
    name = str(name).strip(" ,")  # tax CSVs write "Alakia,"
    return LOCATION_FIX.get(name.lower(), name.title())


def clean_names(s: pd.Series) -> pd.Series:
    return s.astype(str).str.replace(r"\s+", " ", regex=True).str.strip().str.title()


def find_dir(*candidates):
    for c in candidates:
        if c.exists():
            return c
    return None


DAILY_DIR = find_dir(DATA_DIR / "PESCO MART" / "PESCO MART Daily by Location",
                     DATA_DIR / "PESCO MART Daily by Location", ROOT / "PESCO MART Daily by Location")
STOCK_DIR = find_dir(DATA_DIR / "Current stock", ROOT / "Current stock")


@st.cache_data(show_spinner="Reading daily sales files...")
def load_sales():
    prebuilt = DATA_DIR / "pesco_sales.csv"
    if prebuilt.exists():
        df = pd.read_csv(prebuilt, parse_dates=["Date"])
        return df, [], "data/pesco_sales.csv"
    if DAILY_DIR is None:
        return None, [], ""
    frames, skipped = [], []
    for folder in sorted(DAILY_DIR.iterdir()):
        if not folder.is_dir():
            continue
        loc = clean_location(folder.name)
        for f in folder.glob("*.csv"):
            if any(w in f.name for w in SKIP_WORDS):
                continue
            date = pd.to_datetime(f.stem, format="%d-%b-%Y", errors="coerce")
            if pd.isna(date):
                date = pd.to_datetime(f.stem, errors="coerce")
            if pd.isna(date):
                continue
            try:
                d = pd.read_csv(f, encoding="utf-8-sig")
            except Exception:
                skipped.append(f"{loc}/{f.name}")
                continue
            d = d.rename(columns={"Name": "Product Name", "TotCost": "TotalCost", "Value": "TotalSales"})
            d["Location"], d["Date"] = loc, date
            frames.append(d)
    if not frames:
        return None, skipped, str(DAILY_DIR)
    data = pd.concat(frames, ignore_index=True)
    mask = data.apply(lambda c: c.astype(str).str.contains("Total", case=False, na=False)).any(axis=1)
    data = data[~mask].copy()
    data["Product Name"] = clean_names(data["Product Name"])
    for c in ["Qty", "TotalSales", "TotalCost", "Margin"]:
        data[c] = pd.to_numeric(data[c], errors="coerce").fillna(0)
    data = data[["Date", "Location", "Product Name", "Qty", "TotalSales", "TotalCost", "Margin"]]
    return data.sort_values(["Date", "Location", "Product Name"]).reset_index(drop=True), skipped, "raw daily folders"


@st.cache_data(show_spinner="Reading order and tax files...")
def load_orders():
    prebuilt = DATA_DIR / "pesco_orders.csv"
    if prebuilt.exists():
        return pd.read_csv(prebuilt, parse_dates=["Date"])
    if DAILY_DIR is None:
        return None
    files = {}
    for f in sorted(DAILY_DIR.glob("*_All_locations_by_Tax.*")):
        if f.suffix.lower() in (".xlsx", ".csv") and (f.stem not in files or f.suffix.lower() == ".xlsx"):
            files[f.stem] = f
    out = []
    for f in files.values():
        try:
            if f.suffix.lower() == ".csv":
                t = pd.read_csv(f, encoding="utf-8-sig")
            else:
                try:
                    t = pd.read_excel(f, sheet_name="Transaction Report")
                except ValueError:
                    t = pd.read_excel(f)
            t["date"] = pd.to_datetime(t["date"], errors="coerce")
            t = t.dropna(subset=["date"]).drop_duplicates(subset="transactionId")
            t["Location"] = t["location"].map(clean_location)
            t["tax"] = pd.to_numeric(t["tax"], errors="coerce").fillna(0)
            g = t.groupby([t["date"].dt.normalize(), "Location"]).agg(
                Orders=("transactionId", "count"), Tax=("tax", "sum")).reset_index()
            out.append(g.rename(columns={"date": "Date"}))
        except Exception:
            continue
    if not out:
        return None
    return pd.concat(out, ignore_index=True).groupby(["Date", "Location"], as_index=False).sum()


@st.cache_data(show_spinner="Reading stock reports...")
def load_stock():
    prebuilt = DATA_DIR / "pesco_stock.csv"
    if prebuilt.exists():
        return pd.read_csv(prebuilt)
    if STOCK_DIR is None:
        return None
    out = []
    for folder in sorted(STOCK_DIR.iterdir()):
        if not folder.is_dir():
            continue
        files = sorted([f for f in folder.iterdir() if f.is_file() and f.suffix.lower() in ("", ".csv")],
                       key=lambda p: p.name)
        s = None
        for f in reversed(files):
            try:
                s = pd.read_csv(f, encoding="utf-8-sig").rename(columns={"Name": "Product Name"})
                break
            except Exception:
                continue
        if s is None:
            continue
        s = s[~s["Product Name"].astype(str).str.contains("TOTAL:", case=False, na=False)].copy()
        s["Location"] = clean_location(folder.name)
        s["Product Name"] = clean_names(s["Product Name"])
        keep = ["Location", "Product Name", "CurrentStock", "CostPrice", "SalePrice", "TotalCost", "TotalValue", "Margin"]
        s = s[[c for c in keep if c in s.columns]]
        for c in s.columns[2:]:
            s[c] = pd.to_numeric(s[c], errors="coerce").fillna(0)
        out.append(s)
    return pd.concat(out, ignore_index=True) if out else None


sales, skipped_files, source = load_sales()
if sales is None or sales.empty:
    st.error("No sales data found. Put your daily folders under data/PESCO MART/PESCO MART Daily by Location/ "
             "or upload data/pesco_sales.csv.")
    st.stop()
sales["Month"] = sales["Date"].dt.to_period("M").astype(str)
orders = load_orders()
if orders is not None:
    orders["Month"] = orders["Date"].dt.to_period("M").astype(str)
stock = load_stock()


# ═════════════════════════ helpers ═════════════════════════
def pct(a, b):
    return a / b * 100 if b else 0.0


def short(x):
    if abs(x) >= 1_000_000:
        return f"{x / 1_000_000:.1f}M"
    if abs(x) >= 1_000:
        return f"{x / 1_000:.1f}K"
    return f"{x:.0f}"


def fmt_table(df: pd.DataFrame):
    """Commas, no decimals; *Pct columns as %; last row (GRAND TOTAL) bold."""
    df = df.reset_index(drop=True)
    fmt = {c: ("{:.1f}%" if str(c).endswith("Pct") else "{:,.0f}")
           for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}

    def bold_last(row):
        return ["font-weight: bold; background-color: #f2f2f2" if row.name == df.index[-1] else ""] * len(row)

    return df.style.format(fmt, na_rep="-").apply(bold_last, axis=1)


def to_excel(sheets: dict) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    return buf.getvalue()


def apply_filters(df, month, locs, prod=""):
    if df is None:
        return None
    out = df[df["Location"].isin(locs)]
    if month != "All months":
        out = out[out["Month"] == month]
    if prod and "Product Name" in out.columns:
        out = out[out["Product Name"].str.contains(prod, case=False, na=False)]
    return out


def totals(s, o):
    return {"Sales": s["TotalSales"].sum(), "Margin": s["Margin"].sum(), "Cost": s["TotalCost"].sum(),
            "Qty": s["Qty"].sum(), "Orders": o["Orders"].sum() if o is not None else None,
            "Tax": o["Tax"].sum() if o is not None else None}


def daily_wide(df, by, days):
    """Days down, one column per location/product; missing days = 0."""
    w = df.pivot_table(index="Date", columns=by, values="TotalSales", aggfunc="sum", fill_value=0)
    return w.reindex(days, fill_value=0).rename_axis("Date")


def trend_chart(wide, title, colors=None, labels=True, height=560):
    long = wide.reset_index().melt(id_vars="Date", var_name="Series", value_name="TotalSales")
    long["Label"] = long["TotalSales"].apply(lambda v: short(v) if v else "")
    fig = px.line(long, x="Date", y="TotalSales", color="Series", markers=True,
                  text="Label" if labels else None, title=title,
                  category_orders={"Series": list(wide.columns)},
                  color_discrete_map=colors,
                  color_discrete_sequence=px.colors.qualitative.T10 if len(wide.columns) <= 10 else px.colors.qualitative.Dark24,
                  labels={"TotalSales": "Total Sales", "Series": ""})
    if len(wide) <= 45:
        fig.update_xaxes(dtick="D1", tickformat="%d-%b", tickangle=-45)
    fig.update_xaxes(rangeslider_visible=True)
    fig.update_yaxes(tickformat=",", rangemode="tozero")
    fig.update_layout(hovermode="x unified", height=height)
    fig.update_traces(line=dict(width=3), marker=dict(size=7), hovertemplate="%{y:,.0f}")
    if labels:
        for tr in fig.data:
            tr.update(mode="lines+markers+text", textposition="top center",
                      textfont=dict(color=tr.line.color, size=10))
    return fig


# ═════════════════════════ sidebar filters ═════════════════════════
st.sidebar.title("🛒 PESCO MART")
months = sorted(sales["Month"].unique(), reverse=True)
month_sel = st.sidebar.selectbox("Month", ["All months"] + months)
all_locs = sorted(sales["Location"].unique())
loc_sel = st.sidebar.multiselect("Location", all_locs, default=all_locs)
prod_q = st.sidebar.text_input("Product name contains")
if not loc_sel:
    st.warning("Select at least one location.")
    st.stop()

# data completeness check (catches partly uploaded files)
cov = sales.groupby(["Month", "Location"])["Date"].nunique().unstack(fill_value=0).sort_index(ascending=False)
latest = months[0]
latest_days = sales.loc[sales["Month"] == latest, "Date"].dt.day.max()
short_locs = [l for l in all_locs if cov.loc[latest].get(l, 0) < latest_days - 3]
with st.sidebar.expander("📋 Data check", expanded=bool(short_locs)):
    st.caption(f"Source: {source}")
    if short_locs:
        st.warning(f"{', '.join(short_locs)}: far fewer daily files than other locations in {latest}. "
                   "Some files may be missing from the upload.")
    if skipped_files:
        st.caption("Empty/unreadable files skipped: " + ", ".join(skipped_files))
    st.write("Days with sales data per month:")
    st.dataframe(cov, width="stretch")

s = apply_filters(sales, month_sel, loc_sel, prod_q)
o = apply_filters(orders, month_sel, loc_sel)
if s.empty:
    st.warning("No sales match these filters.")
    st.stop()

prev_month = None
if month_sel != "All months":
    i = months.index(month_sel)
    prev_month = months[i + 1] if i + 1 < len(months) else None

cur = totals(s, o)
prev = totals(apply_filters(sales, prev_month, loc_sel, prod_q),
              apply_filters(orders, prev_month, loc_sel)) if prev_month else None

st.title("PESCO MART Sales Analytics")
st.caption(f"{month_sel} · {', '.join(loc_sel)} · data {sales['Date'].min():%d %b %Y} to {sales['Date'].max():%d %b %Y}")
if prod_q and orders is not None:
    st.caption("Orders and tax are not product-specific, so the product filter does not change them.")


def metric(col, label, key):
    v = cur[key]
    if v is None:
        return
    delta = None
    if prev and prev.get(key):
        delta = f"{(v - prev[key]) / prev[key] * 100:+.1f}% vs {prev_month}"
    col.metric(label, f"{v:,.0f}", delta)


r1 = st.columns(4)
metric(r1[0], "Total Sales", "Sales")
metric(r1[1], "Total Margin", "Margin")
r1[2].metric("Margin %", f"{pct(cur['Margin'], cur['Sales']):.1f}%")
metric(r1[3], "Total Cost", "Cost")
r2 = st.columns(4)
metric(r2[0], "Quantity Sold", "Qty")
metric(r2[1], "Orders", "Orders")
metric(r2[2], "Tax", "Tax")
if cur["Orders"]:
    r2[3].metric("Sales per Order", f"{cur['Sales'] / cur['Orders']:,.0f}")

tab_names = ["📈 Daily trend", "🧺 Product trend", "📍 Locations", "📦 Products", "🗓️ Month comparison"]
if stock is not None:
    tab_names.append("🏬 Stock")
tab_names.append("⬇️ Export")
tabs = dict(zip(tab_names, st.tabs(tab_names)))

# ═════════════════════════ Daily trend by location ═════════════════════════
with tabs["📈 Daily trend"]:
    st.subheader("Daily sales by location")
    d_min, d_max = s["Date"].min().date(), s["Date"].max().date()
    d_from, d_to = (st.slider("Which dates are you interested in?", min_value=d_min, max_value=d_max,
                              value=(d_min, d_max), format="DD-MMM-YYYY") if d_min < d_max else (d_min, d_max))
    show_labels = st.checkbox("Show data labels", value=True, key="lbl_loc")
    sv = s[(s["Date"] >= pd.Timestamp(d_from)) & (s["Date"] <= pd.Timestamp(d_to))]
    days = pd.date_range(d_from, d_to)
    wide = daily_wide(sv, "Location", days).reindex(columns=[l for l in all_locs if l in loc_sel], fill_value=0)
    st.plotly_chart(trend_chart(wide, f"Daily Total Sales by Location ({d_from:%d %b} to {d_to:%d %b %Y})",
                                LOCATION_COLORS, show_labels), width="stretch")

    cols = st.columns(min(len(wide.columns), 4))
    for i, loc in enumerate(wide.columns):
        with cols[i % len(cols)]:
            st.metric(f"{loc} total sales", f"{wide[loc].sum():,.0f}", f"Avg {wide[loc].mean():,.0f}/day", delta_color="off")
            st.caption(f"Best day: {wide[loc].idxmax():%d %b} ({wide[loc].max():,.0f})")

    tbl = wide.copy()
    tbl["All Locations"] = tbl.sum(axis=1)
    tbl.index = tbl.index.strftime("%d-%b-%Y")
    tbl.index.name = "Date"
    tbl.loc["GRAND TOTAL"] = tbl.sum()
    tbl = tbl.reset_index()
    tbl.columns.name = None
    st.dataframe(fmt_table(tbl), width="stretch", hide_index=True)
    st.download_button("Download this table (CSV)", tbl.to_csv(index=False).encode(),
                       file_name="daily_sales_by_location.csv", mime="text/csv")

# ═════════════════════════ Product trend ═════════════════════════
with tabs["🧺 Product trend"]:
    st.subheader("Daily sales by product name")
    n = st.slider("How many top products", 3, 15, 10)
    show_labels_p = st.checkbox("Show data labels", value=False, key="lbl_prod")
    days_p = pd.date_range(s["Date"].min(), s["Date"].max())
    wide_p = daily_wide(s, "Product Name", days_p)
    top_cols = wide_p.sum().sort_values(ascending=False).head(n).index.tolist()
    st.plotly_chart(trend_chart(wide_p[top_cols], f"Daily Total Sales - Top {n} products", None, show_labels_p, 640),
                    width="stretch")
    tp = wide_p[top_cols].copy()
    tp["Other Products"] = wide_p.drop(columns=top_cols).sum(axis=1)
    tp["All Products"] = wide_p.sum(axis=1)
    tp.index = tp.index.strftime("%d-%b-%Y")
    tp.index.name = "Date"
    tp.loc["GRAND TOTAL"] = tp.sum()
    tp = tp.reset_index()
    tp.columns.name = None
    st.dataframe(fmt_table(tp), width="stretch", hide_index=True)

# ═════════════════════════ Locations ═════════════════════════
loc_tbl = (s.groupby("Location").agg(TotalQty=("Qty", "sum"), TotalSales=("TotalSales", "sum"),
                                     TotalCost=("TotalCost", "sum"), TotalMargin=("Margin", "sum")).reset_index())
if o is not None:
    loc_tbl = loc_tbl.merge(o.groupby("Location", as_index=False).agg(TotalOrders=("Orders", "sum"), Total_tax=("Tax", "sum")),
                            on="Location", how="left").fillna(0)
loc_tbl["MarginPct"] = [pct(m, a) for m, a in zip(loc_tbl["TotalMargin"], loc_tbl["TotalSales"])]
loc_tbl["SharePct"] = [pct(a, loc_tbl["TotalSales"].sum()) for a in loc_tbl["TotalSales"]]
loc_tbl = loc_tbl.sort_values("TotalSales", ascending=False)
tot = loc_tbl.drop(columns=["Location", "MarginPct", "SharePct"]).sum()
tot["Location"], tot["MarginPct"], tot["SharePct"] = "GRAND TOTAL", pct(tot["TotalMargin"], tot["TotalSales"]), 100.0
loc_tbl = pd.concat([loc_tbl, pd.DataFrame([tot])[loc_tbl.columns]], ignore_index=True)

with tabs["📍 Locations"]:
    body = loc_tbl[loc_tbl["Location"] != "GRAND TOTAL"]
    c1, c2 = st.columns(2)
    c1.plotly_chart(px.pie(body, names="Location", values="TotalSales", hole=0.45, title="Sales share",
                           color="Location", color_discrete_map=LOCATION_COLORS), width="stretch")
    c2.plotly_chart(px.bar(body, x="Location", y="MarginPct", text_auto=".1f", title="Margin % by location",
                           color="Location", color_discrete_map=LOCATION_COLORS), width="stretch")
    st.dataframe(fmt_table(loc_tbl), width="stretch", hide_index=True)

# ═════════════════════════ Products ═════════════════════════
prod_tbl = (s.groupby("Product Name").agg(TotalQty=("Qty", "sum"), TotalSales=("TotalSales", "sum"),
                                          TotalCost=("TotalCost", "sum"), TotalMargin=("Margin", "sum")).reset_index())
prod_tbl["total_Best_Performances"] = prod_tbl["TotalSales"] + prod_tbl["TotalMargin"]
prod_tbl["MarginPct"] = [pct(m, a) for m, a in zip(prod_tbl["TotalMargin"], prod_tbl["TotalSales"])]
prod_tbl["SharePct"] = [pct(a, prod_tbl["TotalSales"].sum()) for a in prod_tbl["TotalSales"]]
qty_loc = s.pivot_table(index="Product Name", columns="Location", values="Qty", aggfunc="sum", fill_value=0)
qty_loc.columns = [f"{c} Qty" for c in qty_loc.columns]
prod_tbl = prod_tbl.merge(qty_loc.reset_index(), on="Product Name", how="left")

with tabs["📦 Products"]:
    c1, c2 = st.columns(2)
    rank_by = c1.radio("Rank by", ["total_Best_Performances", "TotalSales", "TotalMargin", "TotalQty"], horizontal=True,
                       format_func=lambda x: {"total_Best_Performances": "Sales + Margin", "TotalSales": "Sales",
                                              "TotalMargin": "Margin", "TotalQty": "Quantity"}[x])
    nn = c2.slider("How many products", 5, 50, 20)
    ranked = prod_tbl.sort_values(rank_by, ascending=False)
    top = ranked.head(nn)
    st.plotly_chart(px.bar(top.iloc[::-1], x=rank_by, y="Product Name", orientation="h", height=max(400, 22 * nn)),
                    width="stretch")
    gt = prod_tbl.drop(columns=["Product Name", "MarginPct", "SharePct"]).sum()
    gt["Product Name"], gt["MarginPct"], gt["SharePct"] = "GRAND TOTAL", pct(gt["TotalMargin"], gt["TotalSales"]), 100.0
    st.markdown(f"**Top {nn} products** (GRAND TOTAL = all products in the selection)")
    st.dataframe(fmt_table(pd.concat([top, pd.DataFrame([gt])[top.columns]], ignore_index=True)),
                 width="stretch", hide_index=True)
    with st.expander(f"Bottom {nn} products"):
        st.dataframe(fmt_table(ranked.tail(nn).iloc[::-1]), width="stretch", hide_index=True)

# ═════════════════════════ Month comparison ═════════════════════════
with tabs["🗓️ Month comparison"]:
    base = apply_filters(sales, "All months", loc_sel, prod_q)
    mon = base.groupby(["Month", "Location"], as_index=False).agg(TotalSales=("TotalSales", "sum"),
                                                                  TotalMargin=("Margin", "sum"))
    if mon["Month"].nunique() < 2:
        st.info("Only one month of data so far.")
    pick = st.radio("Measure", ["TotalSales", "TotalMargin"], horizontal=True)
    st.plotly_chart(px.bar(mon, x="Month", y=pick, color="Location", barmode="group",
                           color_discrete_map=LOCATION_COLORS), width="stretch")
    pv = mon.pivot_table(index="Month", columns="Location", values=pick, aggfunc="sum", fill_value=0)
    pv["All locations"] = pv.sum(axis=1)
    pv = pv.reset_index()
    pv.columns.name = None
    g = pv.drop(columns="Month").sum()
    g["Month"] = "GRAND TOTAL"
    st.dataframe(fmt_table(pd.concat([pv, pd.DataFrame([g])[pv.columns]], ignore_index=True)),
                 width="stretch", hide_index=True)

# ═════════════════════════ Stock ═════════════════════════
if stock is not None:
    with tabs["🏬 Stock"]:
        st_f = stock[stock["Location"].isin(loc_sel)]
        if prod_q:
            st_f = st_f[st_f["Product Name"].str.contains(prod_q, case=False, na=False)]
        st.caption("Stock figures come from the latest stock report file for each location.")
        c = st.columns(3)
        c[0].metric("Stock at cost", f"{st_f['TotalCost'].sum():,.0f}")
        c[1].metric("Stock at sale value", f"{st_f['TotalValue'].sum():,.0f}")
        c[2].metric("Products with zero/negative stock", f"{(st_f['CurrentStock'] <= 0).sum():,}")
        by_loc = st_f.groupby("Location", as_index=False).agg(StockCost=("TotalCost", "sum"), StockValue=("TotalValue", "sum"))
        st.plotly_chart(px.bar(by_loc, x="Location", y=["StockCost", "StockValue"], barmode="group"), width="stretch")
        top_stock = st_f.sort_values("TotalValue", ascending=False).head(30)
        st.markdown("**Top 30 products by stock value**")
        st.dataframe(fmt_table(top_stock[["Location", "Product Name", "CurrentStock", "CostPrice",
                                          "SalePrice", "TotalCost", "TotalValue"]]), width="stretch", hide_index=True)

# ═════════════════════════ Export ═════════════════════════
with tabs["⬇️ Export"]:
    st.write("Downloads reflect the filters selected in the sidebar.")
    st.download_button("Sales rows (CSV)", s.drop(columns="Month").to_csv(index=False).encode(),
                       file_name="pesco_sales_filtered.csv", mime="text/csv")
    st.download_button("Location + product tables (Excel)",
                       to_excel({"Locations": loc_tbl, "Products": prod_tbl.sort_values("total_Best_Performances", ascending=False)}),
                       file_name="pesco_report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
