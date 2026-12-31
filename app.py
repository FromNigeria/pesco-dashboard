"""
PESCO MART Sales Analytics - single-file Streamlit app.

TWO data sources, each used for what it is complete for:
  * MONTHLY transaction files  (data/PESCO MART/PESCO MART Daily by Location/Monthly/<Mon>_<YYYY>_All_locations_by_Tax.xlsx)
        -> Sales, Qty, Orders, Tax, payment methods (all locations in one file)
  * DAILY product files        (.../PESCO MART Daily by Location/<Location>/<d-Mon-YYYY>.csv)
        -> product names, Cost and Margin
If a day's product file is missing, the app says so (Cost / Margin / product tables are then partial).
"""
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
SHOW_DATA_WARNINGS = False   # True = show the "product files are missing" banner and the sidebar Data check

st.set_page_config(page_title="PESCO MART Analytics", page_icon="🛒", layout="wide")


# ═════════════════════════ password (optional) ═════════════════════════
def check_password() -> bool:
    try:
        expected = st.secrets["app_password"]
    except Exception:
        return True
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
    name = str(name).strip(" ,")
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


@st.cache_data(show_spinner="Reading daily product files...")
def load_sales():
    """Product-level daily files (Cost, Margin, product names)."""
    if DAILY_DIR is None:
        return None, []
    frames, skipped = [], []
    for folder in sorted(DAILY_DIR.iterdir()):
        if not folder.is_dir() or folder.name.strip().lower() == "monthly":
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
        return None, skipped
    data = pd.concat(frames, ignore_index=True)
    mask = data.apply(lambda c: c.astype(str).str.contains("Total", case=False, na=False)).any(axis=1)
    data = data[~mask].copy()
    data["Product Name"] = clean_names(data["Product Name"])
    for c in ["Qty", "TotalSales", "TotalCost", "Margin"]:
        data[c] = pd.to_numeric(data[c], errors="coerce").fillna(0)
    data = data[["Date", "Location", "Product Name", "Qty", "TotalSales", "TotalCost", "Margin"]]
    return data.sort_values(["Date", "Location", "Product Name"]).reset_index(drop=True), skipped


def _read_tax_file(f: Path) -> pd.DataFrame:
    if f.suffix.lower() == ".csv":
        t = pd.read_csv(f, encoding="utf-8-sig")
    else:
        try:
            t = pd.read_excel(f, sheet_name="Transaction Report")
        except ValueError:
            t = pd.read_excel(f)
    t = t.rename(columns={"amount": "Sales", "itemsSold": "Qty"})  # older CSV layout
    need = ["date", "location", "Qty", "Sales", "paymentMethod", "tax"]
    miss = [c for c in need if c not in t.columns]
    if miss:
        raise ValueError(f"{f.name}: missing columns {miss}")
    t = t[need].copy()
    t["date"] = pd.to_datetime(t["date"], errors="coerce")
    return t.dropna(subset=["date"])


def _read_folder(folder: Path):
    """One file per month; Excel preferred over CSV."""
    picked = {}
    for f in sorted(folder.glob("*_All_locations_by_Tax.*")):
        if f.suffix.lower() in (".xlsx", ".csv") and (f.stem not in picked or f.suffix.lower() == ".xlsx"):
            picked[f.stem] = f
    out = []
    for f in picked.values():
        try:
            out.append(_read_tax_file(f))
        except Exception:
            continue
    return pd.concat(out, ignore_index=True) if out else None


@st.cache_data(show_spinner="Reading monthly transaction files...")
def load_tx():
    """Monthly transaction files -> one row per Date x Location x paymentMethod."""
    if DAILY_DIR is None:
        return None
    monthly = _read_folder(DAILY_DIR / "Monthly") if (DAILY_DIR / "Monthly").exists() else None
    parent = _read_folder(DAILY_DIR)
    parts = []
    if monthly is not None:
        parts.append(monthly)
        if parent is not None:  # older files outside Monthly: only for months Monthly does not have
            have = set(monthly["date"].dt.to_period("M"))
            parts.append(parent[~parent["date"].dt.to_period("M").isin(have)])
    elif parent is not None:
        parts.append(parent)
    if not parts:
        return None
    t = pd.concat(parts, ignore_index=True)
    t["Date"] = t["date"].dt.normalize()
    t["Location"] = t["location"].map(clean_location)
    t["paymentMethod"] = t["paymentMethod"].fillna("Unknown").astype(str).str.strip().replace("", "Unknown")
    for c in ["Qty", "Sales", "tax"]:
        t[c] = pd.to_numeric(t[c], errors="coerce").fillna(0)
    g = (t.groupby(["Date", "Location", "paymentMethod"], as_index=False)
         .agg(Orders=("Sales", "size"), Qty=("Qty", "sum"), Sales=("Sales", "sum"), Tax=("tax", "sum")))
    return g


@st.cache_data(show_spinner="Reading stock reports...")
def load_stock():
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


sales, skipped_files = load_sales()
tx = load_tx()
stock = load_stock()
if sales is None and tx is None:
    st.error("No data found. Put your daily folders under data/PESCO MART/PESCO MART Daily by Location/ "
             "(and the monthly files in its Monthly/ folder).")
    st.stop()
if sales is None:
    sales = pd.DataFrame(columns=["Date", "Location", "Product Name", "Qty", "TotalSales", "TotalCost", "Margin"])
    sales["Date"] = pd.to_datetime(sales["Date"])
sales["Month"] = sales["Date"].dt.to_period("M").astype(str)
if tx is not None:
    tx["Month"] = tx["Date"].dt.to_period("M").astype(str)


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
    df = df.reset_index(drop=True)
    fmt = {c: ("{:.1f}%" if str(c).endswith("Pct") else "{:,.0f}")
           for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}

    def bold_last(row):
        return ["font-weight: bold; background-color: #f2f2f2" if row.name == df.index[-1] else ""] * len(row)

    return df.style.format(fmt, na_rep="-").apply(bold_last, axis=1)


def with_total(df, label_col, pct_fix=None):
    """Append a GRAND TOTAL row (last). pct_fix(row_dict) recomputes % columns."""
    num = df.select_dtypes("number")
    row = {c: (num[c].sum() if c in num.columns else "") for c in df.columns}
    row[label_col] = "GRAND TOTAL"
    if pct_fix:
        pct_fix(row)
    return pd.concat([df, pd.DataFrame([row])[df.columns]], ignore_index=True)


def to_excel(sheets: dict) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    return buf.getvalue()


def flt(df, month, locs, prod=""):
    if df is None:
        return None
    out = df[df["Location"].isin(locs)]
    if month != "All months":
        out = out[out["Month"] == month]
    if prod and "Product Name" in out.columns:
        out = out[out["Product Name"].str.contains(prod, case=False, na=False)]
    return out


def daily_wide(df, by, days, value):
    w = df.pivot_table(index="Date", columns=by, values=value, aggfunc="sum", fill_value=0)
    return w.reindex(days, fill_value=0).rename_axis("Date")


def trend_chart(wide, title, colors=None, labels=True, height=560):
    long = wide.reset_index().melt(id_vars="Date", var_name="Series", value_name="Sales")
    long["Label"] = long["Sales"].apply(lambda v: short(v) if v else "")
    fig = px.line(long, x="Date", y="Sales", color="Series", markers=True,
                  text="Label" if labels else None, title=title,
                  category_orders={"Series": list(wide.columns)}, color_discrete_map=colors,
                  color_discrete_sequence=px.colors.qualitative.T10 if len(wide.columns) <= 10 else px.colors.qualitative.Dark24,
                  labels={"Sales": "Total Sales", "Series": ""})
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


# ═════════════════════════ completeness check (product files vs transaction files) ═════════════════════════
gaps = pd.DataFrame(columns=["Month", "Location", "Date"])
coverage = None
if tx is not None and not sales.empty:
    tx_day = tx.groupby(["Date", "Location"], as_index=False)["Sales"].sum()
    pr_day = sales.groupby(["Date", "Location"], as_index=False)["TotalSales"].sum()
    cmp_ = tx_day.merge(pr_day, on=["Date", "Location"], how="outer").fillna(0)
    cmp_["Month"] = cmp_["Date"].dt.to_period("M").astype(str)
    gaps = cmp_[(cmp_["Sales"] > 0) & (cmp_["TotalSales"] == 0)].sort_values(["Month", "Location", "Date"])
    cm = cmp_.groupby(["Month", "Location"])[["Sales", "TotalSales"]].sum()
    cm["Coverage %"] = [pct(p, t_) for p, t_ in zip(cm["TotalSales"], cm["Sales"])]
    coverage = cm["Coverage %"].unstack("Location").sort_index(ascending=False).round(1)


def missing_text(g):
    parts = []
    for loc, gg in g.groupby("Location"):
        days = [d.strftime("%d-%b") for d in gg["Date"]]
        more = f" +{len(days) - 12} more" if len(days) > 12 else ""
        parts.append(f"**{loc}**: {', '.join(days[:12])}{more}")
    return " · ".join(parts)


# ═════════════════════════ sidebar filters ═════════════════════════
st.sidebar.title("🛒 PESCO MART")
months = sorted(set(sales["Month"]) | (set(tx["Month"]) if tx is not None else set()), reverse=True)
month_sel = st.sidebar.selectbox("Month", ["All months"] + months)
all_locs = sorted(set(sales["Location"]) | (set(tx["Location"]) if tx is not None else set()))
loc_sel = st.sidebar.multiselect("Location", all_locs, default=all_locs)
prod_q = st.sidebar.text_input("Product name contains")
if not loc_sel:
    st.warning("Select at least one location.")
    st.stop()

if SHOW_DATA_WARNINGS:
    with st.sidebar.expander("📋 Data check", expanded=not gaps.empty):
        if tx is None:
            st.warning("No monthly transaction files found (Monthly folder). Sales come from the product files only.")
        if not gaps.empty:
            st.warning(f"{len(gaps)} location-days have sales in the monthly files but NO product file. "
                       "Cost, Margin and product tables are understated for those days.")
            for mth, g in gaps.groupby("Month"):
                st.markdown(f"*{mth}* - {missing_text(g)}")
        elif tx is not None:
            st.success("Every day with sales has a product file.")
        if skipped_files:
            st.caption("Empty/unreadable files skipped: " + ", ".join(skipped_files))
        if coverage is not None:
            st.caption("Product-file coverage of sales (%):")
            st.dataframe(coverage, width="stretch")

s = flt(sales, month_sel, loc_sel, prod_q)       # product rows (filtered)
t = flt(tx, month_sel, loc_sel)                   # transactions (month + location only)
use_tx = t is not None and not prod_q             # product filter => Sales/Qty must come from product files
if s.empty and (t is None or t.empty):
    st.warning("No data match these filters.")
    st.stop()


def kpis(month):
    sp = flt(sales, month, loc_sel, prod_q)
    tt = flt(tx, month, loc_sel)
    use = tt is not None and not prod_q
    d = {
        "Sales": tt["Sales"].sum() if use else sp["TotalSales"].sum(),
        "Qty": tt["Qty"].sum() if use else sp["Qty"].sum(),
        "Cost": sp["TotalCost"].sum(), "Margin": sp["Margin"].sum(),
        "MarginPct": pct(sp["Margin"].sum(), sp["TotalSales"].sum()),
        "Orders": tt["Orders"].sum() if tt is not None else None,
        "Tax": tt["Tax"].sum() if tt is not None else None,
    }
    return d, tt


cur, _ = kpis(month_sel)
prev_month, prev = None, None
if month_sel != "All months" and month_sel in months:
    i = months.index(month_sel)
    prev_month = months[i + 1] if i + 1 < len(months) else None
    if prev_month:
        prev, _ = kpis(prev_month)

st.title("PESCO MART Sales Analytics")
rng_src = t["Date"] if t is not None and not t.empty else s["Date"]
st.caption(f"{month_sel} · {', '.join(loc_sel)} · {rng_src.min():%d %b %Y} to {rng_src.max():%d %b %Y}")
if prod_q:
    st.caption("Product filter is on: Sales and Qty come from the product files. "
               "Orders, tax and payment methods are not product-specific and ignore this filter.")

gap_months = set(gaps.loc[gaps["Location"].isin(loc_sel), "Month"])
gsel = gaps[gaps["Location"].isin(loc_sel)]
if month_sel != "All months":
    gsel = gsel[gsel["Month"] == month_sel]
if SHOW_DATA_WARNINGS and not gsel.empty and not prod_q:
    st.warning("Product files are missing for some days, so **Cost, Margin and product tables are understated**. "
               "Sales, Qty, Orders, Tax and payment methods are complete (monthly files). Missing: " + missing_text(gsel))


def metric(col, label, key, help_=None):
    v = cur[key]
    if v is None:
        return
    delta = None
    # Cost/Margin come from product files: no month-on-month change if either month has missing product files
    unreliable = key in ("Margin", "Cost") and ({month_sel, prev_month} & gap_months)
    if prev and prev.get(key) and not unreliable:
        delta = f"{(v - prev[key]) / prev[key] * 100:+.1f}% vs {prev_month}"
    col.metric(label, f"{v:,.0f}", delta, help=help_)


r1 = st.columns(4)
metric(r1[0], "Total Sales", "Sales")
metric(r1[1], "Total Margin", "Margin", "From the daily product files (Value excl. VAT minus cost).")
r1[2].metric("Margin %", f"{cur['MarginPct']:.1f}%")
metric(r1[3], "Total Cost", "Cost", "From the daily product files.")
r2 = st.columns(4)
metric(r2[0], "Quantity Sold", "Qty")
metric(r2[1], "Orders", "Orders")
metric(r2[2], "Tax", "Tax")
if cur["Orders"]:
    r2[3].metric("Sales per Order", f"{cur['Sales'] / cur['Orders']:,.0f}")

if t is not None and not t.empty:
    pay = t.groupby("paymentMethod")["Sales"].sum().sort_values(ascending=False)
    st.markdown("**Sales by payment method**")
    pc = st.columns(max(len(pay), 1))
    for col, (m_, v) in zip(pc, pay.items()):
        col.metric(m_, f"{v:,.0f}", f"{pct(v, pay.sum()):.1f}% of sales", delta_color="off")

tab_names = ["📈 Daily trend", "🧺 Product trend", "📍 Locations", "💳 Payment methods", "📦 Products", "🗓️ Month comparison"]
if stock is not None:
    tab_names.append("🏬 Stock")
tab_names.append("⬇️ Export")
tabs = dict(zip(tab_names, st.tabs(tab_names)))

# ═════════════════════════ Daily trend by location ═════════════════════════
with tabs["📈 Daily trend"]:
    st.subheader("Daily sales by location")
    base_df, val = (t, "Sales") if use_tx else (s, "TotalSales")
    if base_df.empty:
        st.info("No data for these filters.")
    else:
        d_min, d_max = base_df["Date"].min().date(), base_df["Date"].max().date()
        d_from, d_to = (st.slider("Which dates are you interested in?", min_value=d_min, max_value=d_max,
                                  value=(d_min, d_max), format="DD-MMM-YYYY") if d_min < d_max else (d_min, d_max))
        show_labels = st.checkbox("Show data labels", value=True, key="lbl_loc")
        sv = base_df[(base_df["Date"] >= pd.Timestamp(d_from)) & (base_df["Date"] <= pd.Timestamp(d_to))]
        wide = daily_wide(sv, "Location", pd.date_range(d_from, d_to), val)
        wide = wide.reindex(columns=[l for l in all_locs if l in loc_sel], fill_value=0)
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
    if s.empty:
        st.info("No product data for these filters.")
    else:
        n = st.slider("How many top products", 3, 15, 10)
        show_labels_p = st.checkbox("Show data labels", value=False, key="lbl_prod")
        wide_p = daily_wide(s, "Product Name", pd.date_range(s["Date"].min(), s["Date"].max()), "TotalSales")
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
prod_loc = s.groupby("Location").agg(PSales=("TotalSales", "sum"), TotalCost=("TotalCost", "sum"),
                                     TotalMargin=("Margin", "sum"), PQty=("Qty", "sum"))
if use_tx:
    tl = t.groupby("Location").agg(TotalOrders=("Orders", "sum"), TotalQty=("Qty", "sum"),
                                   TotalSales=("Sales", "sum"), Total_tax=("Tax", "sum"))
    loc_tbl = tl.join(prod_loc, how="outer").fillna(0)
else:
    loc_tbl = prod_loc.rename(columns={"PSales": "TotalSales", "PQty": "TotalQty"}).copy()
    if t is not None:
        loc_tbl = loc_tbl.join(t.groupby("Location").agg(TotalOrders=("Orders", "sum"), Total_tax=("Tax", "sum")), how="left").fillna(0)
    loc_tbl["PSales"] = loc_tbl["TotalSales"]
loc_tbl = loc_tbl.reset_index().rename(columns={"index": "Location"})
loc_tbl["MarginPct"] = [pct(m, a) for m, a in zip(loc_tbl["TotalMargin"], loc_tbl["PSales"])]
loc_tbl["ProductFileCoveragePct"] = [pct(p, a) for p, a in zip(loc_tbl["PSales"], loc_tbl["TotalSales"])]
loc_tbl["SharePct"] = [pct(a, loc_tbl["TotalSales"].sum()) for a in loc_tbl["TotalSales"]]
order_cols = [c for c in ["Location", "TotalOrders", "TotalQty", "TotalCost", "Total_tax", "TotalSales",
                          "TotalMargin", "MarginPct", "SharePct", "ProductFileCoveragePct"] if c in loc_tbl.columns]
loc_tbl = loc_tbl.sort_values("TotalSales", ascending=False)[order_cols + ["PSales"]]


def _fix_loc(row):
    row["MarginPct"] = pct(row["TotalMargin"], row["PSales"])
    row["ProductFileCoveragePct"] = pct(row["PSales"], row["TotalSales"])
    row["SharePct"] = 100.0


loc_tbl = with_total(loc_tbl, "Location", _fix_loc).drop(columns="PSales")

with tabs["📍 Locations"]:
    body = loc_tbl[loc_tbl["Location"] != "GRAND TOTAL"]
    c1, c2 = st.columns(2)
    c1.plotly_chart(px.pie(body, names="Location", values="TotalSales", hole=0.45, title="Sales share",
                           color="Location", color_discrete_map=LOCATION_COLORS), width="stretch")
    c2.plotly_chart(px.bar(body, x="Location", y="MarginPct", text_auto=".1f", title="Margin % by location",
                           color="Location", color_discrete_map=LOCATION_COLORS), width="stretch")
    st.dataframe(fmt_table(loc_tbl), width="stretch", hide_index=True)
    st.caption("TotalSales / Qty / Orders / Tax come from the monthly files. Cost and Margin come from the daily product "
               "files; ProductFileCoveragePct shows how much of the sales those product files cover (100% = complete).")

# ═════════════════════════ Payment methods ═════════════════════════
with tabs["💳 Payment methods"]:
    if t is None or t.empty:
        st.info("No monthly transaction files found.")
    else:
        pm = t.groupby("paymentMethod", as_index=False).agg(Orders=("Orders", "sum"), TotalSales=("Sales", "sum"))
        pm = pm.sort_values("TotalSales", ascending=False)
        pm["SharePct"] = [pct(a, pm["TotalSales"].sum()) for a in pm["TotalSales"]]
        c1, c2 = st.columns(2)
        c1.plotly_chart(px.pie(pm, names="paymentMethod", values="TotalSales", hole=0.45, title="Sales by payment method"),
                        width="stretch")
        by_loc = t.groupby(["Location", "paymentMethod"], as_index=False)["Sales"].sum()
        c2.plotly_chart(px.bar(by_loc, x="Location", y="Sales", color="paymentMethod", title="Payment methods by location"),
                        width="stretch")
        dpm = t.groupby(["Date", "paymentMethod"], as_index=False)["Sales"].sum()
        st.plotly_chart(px.bar(dpm, x="Date", y="Sales", color="paymentMethod", title="Daily sales by payment method"),
                        width="stretch")
        pl = t.pivot_table(index="Location", columns="paymentMethod", values="Sales", aggfunc="sum", fill_value=0)
        pl["All methods"] = pl.sum(axis=1)
        pl = pl.reset_index()
        pl.columns.name = None
        pay_tbl = with_total(pl, "Location")
        st.dataframe(fmt_table(pay_tbl), width="stretch", hide_index=True)
        st.dataframe(fmt_table(with_total(pm, "paymentMethod", lambda r: r.update(SharePct=100.0))),
                     width="stretch", hide_index=True)

# ═════════════════════════ Products ═════════════════════════
prod_tbl = (s.groupby("Product Name").agg(TotalQty=("Qty", "sum"), TotalSales=("TotalSales", "sum"),
                                          TotalCost=("TotalCost", "sum"), TotalMargin=("Margin", "sum")).reset_index())
prod_tbl["total_Best_Performances"] = prod_tbl["TotalSales"] + prod_tbl["TotalMargin"]
prod_tbl["MarginPct"] = [pct(m, a) for m, a in zip(prod_tbl["TotalMargin"], prod_tbl["TotalSales"])]
prod_tbl["SharePct"] = [pct(a, prod_tbl["TotalSales"].sum()) for a in prod_tbl["TotalSales"]]
if not s.empty:
    qty_loc = s.pivot_table(index="Product Name", columns="Location", values="Qty", aggfunc="sum", fill_value=0)
    qty_loc.columns = [f"{c} Qty" for c in qty_loc.columns]
    prod_tbl = prod_tbl.merge(qty_loc.reset_index(), on="Product Name", how="left")

with tabs["📦 Products"]:
    if prod_tbl.empty:
        st.info("No product data for these filters.")
    else:
        c1, c2 = st.columns(2)
        rank_by = c1.radio("Rank by", ["total_Best_Performances", "TotalSales", "TotalMargin", "TotalQty"], horizontal=True,
                           format_func=lambda x: {"total_Best_Performances": "Sales + Margin", "TotalSales": "Sales",
                                                  "TotalMargin": "Margin", "TotalQty": "Quantity"}[x])
        nn = c2.slider("How many products", 5, 50, 20)
        ranked = prod_tbl.sort_values(rank_by, ascending=False)
        top = ranked.head(nn)
        st.plotly_chart(px.bar(top.iloc[::-1], x=rank_by, y="Product Name", orientation="h", height=max(400, 22 * nn)),
                        width="stretch")

        def _fix_p(r):
            r["MarginPct"] = pct(r["TotalMargin"], r["TotalSales"])
            r["SharePct"] = 100.0

        gt_df = with_total(prod_tbl.sort_values(rank_by, ascending=False), "Product Name", _fix_p).tail(1)
        st.markdown(f"**Top {nn} products** (GRAND TOTAL = all products in the selection, from the daily product files)")
        st.dataframe(fmt_table(pd.concat([top, gt_df[top.columns]], ignore_index=True)), width="stretch", hide_index=True)
        with st.expander(f"Bottom {nn} products"):
            st.dataframe(fmt_table(ranked.tail(nn).iloc[::-1]), width="stretch", hide_index=True)

# ═════════════════════════ Month comparison ═════════════════════════
with tabs["🗓️ Month comparison"]:
    if tx is not None and not prod_q:
        mon = flt(tx, "All months", loc_sel).groupby(["Month", "Location"], as_index=False).agg(
            TotalSales=("Sales", "sum"), TotalQty=("Qty", "sum"), TotalOrders=("Orders", "sum"))
        opts = ["TotalSales", "TotalQty", "TotalOrders"]
    else:
        base = flt(sales, "All months", loc_sel, prod_q)
        mon = base.groupby(["Month", "Location"], as_index=False).agg(TotalSales=("TotalSales", "sum"),
                                                                      TotalQty=("Qty", "sum"))
        opts = ["TotalSales", "TotalQty"]
    mg = flt(sales, "All months", loc_sel, prod_q).groupby(["Month", "Location"], as_index=False).agg(TotalMargin=("Margin", "sum"))
    mon = mon.merge(mg, on=["Month", "Location"], how="left").fillna(0)
    opts.append("TotalMargin")
    if mon["Month"].nunique() < 2:
        st.info("Only one month of data so far.")
    pick = st.radio("Measure", opts, horizontal=True)
    st.plotly_chart(px.bar(mon, x="Month", y=pick, color="Location", barmode="group",
                           color_discrete_map=LOCATION_COLORS), width="stretch")
    pv = mon.pivot_table(index="Month", columns="Location", values=pick, aggfunc="sum", fill_value=0)
    pv["All locations"] = pv.sum(axis=1)
    pv = pv.reset_index()
    pv.columns.name = None
    st.dataframe(fmt_table(with_total(pv, "Month")), width="stretch", hide_index=True)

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
        by_l = st_f.groupby("Location", as_index=False).agg(StockCost=("TotalCost", "sum"), StockValue=("TotalValue", "sum"))
        st.plotly_chart(px.bar(by_l, x="Location", y=["StockCost", "StockValue"], barmode="group"), width="stretch")
        st.markdown("**Top 30 products by stock value**")
        st.dataframe(fmt_table(st_f.sort_values("TotalValue", ascending=False).head(30)[
            ["Location", "Product Name", "CurrentStock", "CostPrice", "SalePrice", "TotalCost", "TotalValue"]]),
            width="stretch", hide_index=True)

# ═════════════════════════ Export ═════════════════════════
with tabs["⬇️ Export"]:
    st.write("Downloads reflect the filters selected in the sidebar.")
    sheets = {"Locations": loc_tbl, "Products": prod_tbl.sort_values("total_Best_Performances", ascending=False)}
    if t is not None and not t.empty:
        sheets["Payment methods"] = t.groupby(["Location", "paymentMethod"], as_index=False).agg(
            Orders=("Orders", "sum"), Qty=("Qty", "sum"), Sales=("Sales", "sum"), Tax=("Tax", "sum"))
    st.download_button("Report tables (Excel)", to_excel(sheets), file_name="pesco_report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("Product sales rows (CSV)", s.drop(columns="Month").to_csv(index=False).encode(),
                       file_name="pesco_product_sales_filtered.csv", mime="text/csv")
