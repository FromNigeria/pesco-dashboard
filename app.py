from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

DATA_DIR = Path(__file__).parent / "data"
st.set_page_config(page_title="PESCO MART Analytics", page_icon="🛒", layout="wide")


# ---------------- optional password (set app_password in Streamlit secrets) ----------------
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


# ---------------- load data ----------------
@st.cache_data
def load(name: str):
    f = DATA_DIR / name
    if not f.exists():
        return None
    df = pd.read_csv(f)
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"])
        df["Month"] = df["Date"].dt.to_period("M").astype(str)
    return df


sales = load("pesco_sales.csv")
orders = load("pesco_orders.csv")
stock = load("pesco_stock.csv")

if sales is None or sales.empty:
    st.error("data/pesco_sales.csv not found. Run build_pesco_sales.py and upload the data folder.")
    st.stop()


# ---------------- helpers ----------------
def fmt_table(df: pd.DataFrame):
    """Commas, no decimals; Pct columns as %; last row (GRAND TOTAL) bold."""
    df = df.reset_index(drop=True)
    fmt = {}
    for c in df.columns:
        if pd.api.types.is_numeric_dtype(df[c]):
            fmt[c] = "{:.1f}%" if str(c).endswith("Pct") else "{:,.0f}"

    def bold_last(row):
        style = "font-weight: bold; background-color: #f2f2f2" if row.name == df.index[-1] else ""
        return [style] * len(row)

    return df.style.format(fmt, na_rep="-").apply(bold_last, axis=1)


def pct(a, b):
    return a / b * 100 if b else 0.0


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
    return {
        "Sales": s["TotalSales"].sum(),
        "Margin": s["Margin"].sum(),
        "Cost": s["TotalCost"].sum(),
        "Qty": s["Qty"].sum(),
        "Orders": o["Orders"].sum() if o is not None else None,
        "Tax": o["Tax"].sum() if o is not None else None,
    }


# ---------------- sidebar filters ----------------
st.sidebar.title("🛒 PESCO MART")
months = sorted(sales["Month"].unique(), reverse=True)
month_sel = st.sidebar.selectbox("Month", ["All months"] + months)
all_locs = sorted(sales["Location"].unique())
loc_sel = st.sidebar.multiselect("Location", all_locs, default=all_locs)
prod_q = st.sidebar.text_input("Product name contains")
if not loc_sel:
    st.warning("Select at least one location.")
    st.stop()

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
prev = None
if prev_month:
    prev = totals(apply_filters(sales, prev_month, loc_sel, prod_q), apply_filters(orders, prev_month, loc_sel))

st.title("PESCO MART Sales Analytics")
st.caption(f"{month_sel} · {', '.join(loc_sel)} · data {sales['Date'].min():%d %b %Y} to {sales['Date'].max():%d %b %Y}")
if prod_q and orders is not None:
    st.caption("Orders and tax are not product-specific, so the product filter does not change them.")


def metric(col, label, key, money=True):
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

tab_names = ["📈 Overview", "📍 Locations", "📦 Products", "🗓️ Month comparison"]
if stock is not None:
    tab_names.append("🏬 Stock")
tab_names.append("⬇️ Export")
tabs = dict(zip(tab_names, st.tabs(tab_names)))

# ---------------- Overview ----------------
with tabs["📈 Overview"]:
    daily = s.groupby(["Date", "Location"], as_index=False)["TotalSales"].sum()
    st.subheader("Daily sales by location")
    st.plotly_chart(px.line(daily, x="Date", y="TotalSales", color="Location", markers=True,
                            labels={"TotalSales": "Sales"}), width="stretch")

    if month_sel != "All months":
        w = s.copy()
        w["Week"] = pd.cut(w["Date"].dt.day, [0, 8, 14, 21, 31],
                           labels=["Week 1 (1-8)", "Week 2 (9-14)", "Week 3 (15-21)", "Last week (22-end)"])
        wk = w.groupby(["Week", "Location"], as_index=False, observed=True)["TotalSales"].sum()
        st.subheader("Weekly sales by location")
        st.plotly_chart(px.bar(wk, x="Week", y="TotalSales", color="Location", barmode="group",
                               labels={"TotalSales": "Sales"}), width="stretch")

    dow = s.assign(Weekday=s["Date"].dt.day_name()).groupby("Weekday", as_index=False)["TotalSales"].sum()
    order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    dow["Weekday"] = pd.Categorical(dow["Weekday"], order, ordered=True)
    st.subheader("Sales by day of the week")
    st.plotly_chart(px.bar(dow.sort_values("Weekday"), x="Weekday", y="TotalSales",
                           labels={"TotalSales": "Sales"}), width="stretch")

# ---------------- Locations ----------------
loc_tbl = (s.groupby("Location").agg(TotalQty=("Qty", "sum"), TotalSales=("TotalSales", "sum"),
                                     TotalCost=("TotalCost", "sum"), TotalMargin=("Margin", "sum"))
           .reset_index())
if o is not None:
    loc_tbl = loc_tbl.merge(o.groupby("Location", as_index=False).agg(TotalOrders=("Orders", "sum"), Total_tax=("Tax", "sum")),
                            on="Location", how="left").fillna(0)
loc_tbl["MarginPct"] = [pct(m, a) for m, a in zip(loc_tbl["TotalMargin"], loc_tbl["TotalSales"])]
loc_tbl["SharePct"] = [pct(a, loc_tbl["TotalSales"].sum()) for a in loc_tbl["TotalSales"]]
loc_tbl = loc_tbl.sort_values("TotalSales", ascending=False)
tot = loc_tbl.drop(columns=["Location", "MarginPct", "SharePct"]).sum()
tot["Location"] = "GRAND TOTAL"
tot["MarginPct"] = pct(tot["TotalMargin"], tot["TotalSales"])
tot["SharePct"] = 100.0
loc_tbl = pd.concat([loc_tbl, pd.DataFrame([tot])[loc_tbl.columns]], ignore_index=True)

with tabs["📍 Locations"]:
    c1, c2 = st.columns([1, 1])
    body = loc_tbl[loc_tbl["Location"] != "GRAND TOTAL"]
    c1.plotly_chart(px.pie(body, names="Location", values="TotalSales", hole=0.45, title="Sales share"),
                    width="stretch")
    c2.plotly_chart(px.bar(body, x="Location", y="MarginPct", text_auto=".1f", title="Margin % by location"),
                    width="stretch")
    st.dataframe(fmt_table(loc_tbl), width="stretch", hide_index=True)

# ---------------- Products ----------------
prod_tbl = (s.groupby("Product Name").agg(TotalQty=("Qty", "sum"), TotalSales=("TotalSales", "sum"),
                                          TotalCost=("TotalCost", "sum"), TotalMargin=("Margin", "sum"))
            .reset_index())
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
    n = c2.slider("How many products", 5, 50, 20)
    ranked = prod_tbl.sort_values(rank_by, ascending=False)
    top = ranked.head(n)
    st.plotly_chart(px.bar(top.iloc[::-1], x=rank_by, y="Product Name", orientation="h", height=max(400, 22 * n)),
                    width="stretch")

    gt = prod_tbl.drop(columns=["Product Name", "MarginPct", "SharePct"]).sum()
    gt["Product Name"] = "GRAND TOTAL"
    gt["MarginPct"] = pct(gt["TotalMargin"], gt["TotalSales"])
    gt["SharePct"] = 100.0
    show = pd.concat([top, pd.DataFrame([gt])[top.columns]], ignore_index=True)
    st.markdown(f"**Top {n} products** (GRAND TOTAL = all products in the selection)")
    st.dataframe(fmt_table(show), width="stretch", hide_index=True)

    with st.expander(f"Bottom {n} products"):
        st.dataframe(fmt_table(ranked.tail(n).iloc[::-1]), width="stretch", hide_index=True)

# ---------------- Month comparison ----------------
with tabs["🗓️ Month comparison"]:
    base = apply_filters(sales, "All months", loc_sel, prod_q)
    mon = base.groupby(["Month", "Location"], as_index=False).agg(TotalSales=("TotalSales", "sum"),
                                                                  TotalMargin=("Margin", "sum"))
    if mon["Month"].nunique() < 2:
        st.info("Only one month of data so far. Comparisons appear once a second month is added.")
    metric_pick = st.radio("Measure", ["TotalSales", "TotalMargin"], horizontal=True)
    st.plotly_chart(px.bar(mon, x="Month", y=metric_pick, color="Location", barmode="group"),
                    width="stretch")
    pv = mon.pivot_table(index="Month", columns="Location", values=metric_pick, aggfunc="sum", fill_value=0)
    pv["All locations"] = pv.sum(axis=1)
    pv = pv.reset_index()
    gt_row = pv.drop(columns="Month").sum()
    gt_row["Month"] = "GRAND TOTAL"
    st.dataframe(fmt_table(pd.concat([pv, pd.DataFrame([gt_row])[pv.columns]], ignore_index=True)),
                 width="stretch", hide_index=True)

# ---------------- Stock ----------------
if stock is not None:
    with tabs["🏬 Stock"]:
        st_f = stock[stock["Location"].isin(loc_sel)]
        if prod_q:
            st_f = st_f[st_f["Product Name"].str.contains(prod_q, case=False, na=False)]
        c = st.columns(3)
        c[0].metric("Stock at cost", f"{st_f['TotalCost'].sum():,.0f}")
        c[1].metric("Stock at sale value", f"{st_f['TotalValue'].sum():,.0f}")
        c[2].metric("Products with zero/negative stock", f"{(st_f['CurrentStock'] <= 0).sum():,}")
        by_loc = st_f.groupby("Location", as_index=False).agg(StockCost=("TotalCost", "sum"), StockValue=("TotalValue", "sum"))
        st.plotly_chart(px.bar(by_loc, x="Location", y=["StockCost", "StockValue"], barmode="group"),
                        width="stretch")
        top_stock = st_f.sort_values("TotalValue", ascending=False).head(30)
        st.markdown("**Top 30 products by stock value**")
        st.dataframe(fmt_table(top_stock[["Location", "Product Name", "CurrentStock", "CostPrice",
                                          "SalePrice", "TotalCost", "TotalValue"]]),
                     width="stretch", hide_index=True)

# ---------------- Export ----------------
with tabs["⬇️ Export"]:
    st.write("Downloads reflect the filters selected in the sidebar.")
    st.download_button("Sales rows (CSV)", s.drop(columns="Month").to_csv(index=False).encode(),
                       file_name="pesco_sales_filtered.csv", mime="text/csv")
    st.download_button("Location + product tables (Excel)",
                       to_excel({"Locations": loc_tbl, "Products": prod_tbl.sort_values("total_Best_Performances", ascending=False)}),
                       file_name="pesco_report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
