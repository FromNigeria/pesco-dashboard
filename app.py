"""
PESCO MART Sales Analytics - single-file Streamlit app.

TWO data sources, each used for what it is complete for:
  * DAILY location CSVs -> authoritative Sales (Value), Qty, Cost, Margin and products.
  * MONTHLY transaction files -> Tax, Orders and payment-method analysis only.
Sales and Qty are deliberately never taken from the monthly transaction files.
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
    """Combine the daily product CSVs from Alakia, Elebu and Olodo.

    Value is the source of truth for TotalSales (including VAT); TotCost and
    Margin are taken directly from the product-level export.
    """
    if DAILY_DIR is None:
        return None, []

    frames, skipped = [], []
    for loc_name in ("Alakia", "Elebu", "Olodo"):
        folder = DAILY_DIR / loc_name
        if not folder.is_dir():
            continue
        for f in sorted(folder.glob("*.csv")):
            if any(w.lower() in f.name.lower() for w in SKIP_WORDS):
                continue
            date = pd.to_datetime(f.stem, format="%d-%b-%Y", errors="coerce")
            if pd.isna(date):
                date = pd.to_datetime(f.stem, errors="coerce")
            if pd.isna(date):
                continue
            try:
                d = pd.read_csv(f, encoding="utf-8-sig")
                d.columns = d.columns.astype(str).str.strip()
            except Exception as exc:
                skipped.append(f"{loc_name}/{f.name}: {exc}")
                continue

            d = d.rename(columns={
                "Name": "Product Name", "Value": "TotalSales",
                "TotCost": "TotalCost"
            })
            required = ["Product Name", "Qty", "TotalSales", "TotalCost", "Margin"]
            missing = [c for c in required if c not in d.columns]
            if missing:
                skipped.append(f"{loc_name}/{f.name}: missing columns {missing}")
                continue

            # Remove only a product-name footer row; do not drop a valid product
            # just because its description or another field contains the word Total.
            d = d[~d["Product Name"].astype(str).str.contains(r"^\s*total\s*:?\s*$", case=False, na=False, regex=True)].copy()
            d["Location"], d["Date"] = loc_name, date.normalize()
            frames.append(d)

    if not frames:
        return None, skipped

    data = pd.concat(frames, ignore_index=True)
    data["Product Name"] = clean_names(data["Product Name"])
    for c in ["Qty", "TotalSales", "TotalCost", "Margin"]:
        data[c] = pd.to_numeric(data[c].astype(str).str.replace(",", "", regex=False), errors="coerce").fillna(0)
    data = data[["Date", "Location", "Product Name", "Qty", "TotalSales", "TotalCost", "Margin"]]
    return data.sort_values(["Date", "Location", "Product Name"]).reset_index(drop=True), skipped


def _read_tax_file(f: Path) -> pd.DataFrame:
    """Read a monthly transaction export. It is used for tax/payment analysis."""
    if f.suffix.lower() == ".csv":
        t = pd.read_csv(f, encoding="utf-8-sig")
    else:
        try:
            t = pd.read_excel(f, sheet_name="Transaction Report")
        except ValueError:
            t = pd.read_excel(f)
    t.columns = t.columns.astype(str).str.strip()
    t = t.rename(columns={"amount": "Sales", "itemsSold": "Qty"})
    required = ["date", "location", "paymentMethod", "tax"]
    missing = [c for c in required if c not in t.columns]
    if missing:
        raise ValueError(f"{f.name}: missing columns {missing}")
    if "transactionId" not in t.columns:
        t["transactionId"] = pd.NA
    t = t.copy()
    t["date"] = pd.to_datetime(t["date"], errors="coerce")
    t["Location"] = t["location"].map(clean_location)
    t["paymentMethod"] = t["paymentMethod"].fillna("Unknown").astype(str).str.strip().replace("", "Unknown")
    t["tax"] = pd.to_numeric(t["tax"].astype(str).str.replace(",", "", regex=False), errors="coerce").fillna(0)
    # Sales is retained solely for payment-method reporting. It is not used in KPIs.
    if "Sales" in t.columns:
        t["Sales"] = pd.to_numeric(t["Sales"].astype(str).str.replace(",", "", regex=False), errors="coerce").fillna(0)
    else:
        t["Sales"] = 0
    return t.dropna(subset=["date"])


def _read_folder(folder: Path):
    """Read one preferred file per month (Excel preferred over CSV)."""
    if not folder.exists():
        return None
    picked = {}
    for f in sorted(folder.glob("*_All_locations_by_Tax.*")):
        if f.suffix.lower() not in (".xlsx", ".csv"):
            continue
        key = f.stem
        if key not in picked or f.suffix.lower() == ".xlsx":
            picked[key] = f
    out = []
    for f in picked.values():
        try:
            out.append(_read_tax_file(f))
        except Exception as exc:
            st.warning(f"Could not read transaction file {f.name}: {exc}")
    return pd.concat(out, ignore_index=True) if out else None


@st.cache_data(show_spinner="Reading monthly transaction files...")
def load_tx():
    """Monthly transaction files -> tax, orders and payment-method totals."""
    if DAILY_DIR is None:
        return None
    monthly = _read_folder(DAILY_DIR / "Monthly")
    parent = _read_folder(DAILY_DIR)
    parts = []
    if monthly is not None:
        parts.append(monthly)
        if parent is not None:
            # Root-level exports are fallback months only; never double-count a month.
            have = set(monthly["date"].dt.to_period("M"))
            parts.append(parent[~parent["date"].dt.to_period("M").isin(have)])
    elif parent is not None:
        parts.append(parent)
    if not parts:
        return None

    t = pd.concat(parts, ignore_index=True)
    t["Date"] = t["date"].dt.normalize()
    # One transaction row represents one order. Use transactionId when present.
    t["OrderKey"] = t["transactionId"].where(t["transactionId"].notna(), t.index.astype(str))
    g = (t.groupby(["Date", "Location", "paymentMethod"], as_index=False)
         .agg(Orders=("OrderKey", "nunique"), Sales=("Sales", "sum"), Tax=("tax", "sum")))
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
use_tx = False  # Daily location CSVs are authoritative for Sales and Qty.
if s.empty and (t is None or t.empty):
    st.warning("No data match these filters.")
    st.stop()


def kpis(month):
    sp = flt(sales, month, loc_sel, prod_q)
    tt = flt(tx, month, loc_sel)
    use = False  # Never substitute transaction-export Sales/Qty for daily product totals.
    d = {
        "Sales": sp["TotalSales"].sum(),
        "Qty": sp["Qty"].sum(),
        "Cost": sp["TotalCost"].sum(), "Margin": sp["Margin"].sum(),
        "MarginPct": pct(sp["Margin"].sum(), sp["TotalSales"].sum()),
        "Orders": tt["Orders"].sum() if tt is not None else None,
        "Tax": tt["Tax"].sum() if tt is not None else None,
    }
    return d, tt


# ═════════════════════════ redesigned dashboard headline ═════════════════════════
st.markdown("""
<style>
.pesco-hero {
  padding: 1.35rem 1.6rem; border-radius: 20px; margin: .25rem 0 1rem 0;
  background: linear-gradient(118deg, #102a43 0%, #155e75 58%, #0f766e 100%);
  color: #fff; box-shadow: 0 9px 26px rgba(15,45,65,.17);
}
.pesco-hero h1 { color:#fff; margin:0; font-size:1.9rem; font-weight:800; letter-spacing:-.035em; }
.pesco-hero p { color:#d9f2f0; margin:.42rem 0 0 0; font-size:.9rem; }
.pesco-kpi {
  border:1px solid rgba(120,140,160,.24); border-radius:16px; padding:1rem 1.05rem;
  min-height:132px; background:var(--secondary-background-color);
  box-shadow:0 4px 14px rgba(0,0,0,.055); position:relative; overflow:hidden;
}
.pesco-kpi:before { content:""; position:absolute; left:0; top:0; bottom:0; width:4px; background:#0f766e; }
.pesco-kpi .k-label { color:var(--text-color); opacity:.7; font-size:.76rem; font-weight:750; letter-spacing:.055em; }
.pesco-kpi .k-value { color:var(--text-color); font-size:clamp(1.12rem,1.65vw,1.62rem); font-weight:820; margin-top:.5rem; line-height:1.18; overflow-wrap:anywhere; }
.pesco-kpi .k-note { color:var(--text-color); opacity:.62; font-size:.7rem; margin-top:.38rem; }
.pesco-kpi .k-delta { display:inline-flex; align-items:center; gap:.25rem; margin-top:.55rem; padding:.2rem .48rem; border-radius:999px; font-size:.72rem; font-weight:750; }
.pesco-kpi .up { color:#087443; background:rgba(16,185,129,.13); }
.pesco-kpi .down { color:#b42318; background:rgba(239,68,68,.12); }
.pesco-kpi .flat { color:var(--text-color); background:rgba(120,130,140,.13); }
@media (prefers-color-scheme: dark) {
 .pesco-kpi .up {color:#6ee7b7}.pesco-kpi .down {color:#fca5a5}
}
</style>
""", unsafe_allow_html=True)

def render_kpi(label, value, note="", delta_pct=None, delta_label="vs previous month"):
    """Consistent KPI card; delta is a percentage change, not an absolute change."""
    delta_html = ""
    if delta_pct is not None and pd.notna(delta_pct):
        cls = "up" if delta_pct > 0.00001 else ("down" if delta_pct < -0.00001 else "flat")
        arrow = "▲" if delta_pct > 0.00001 else ("▼" if delta_pct < -0.00001 else "●")
        delta_html = f'<div class="k-delta {cls}">{arrow}&nbsp;{delta_pct:+.1f}%&nbsp;<span style="font-weight:500;opacity:.8">{delta_label}</span></div>'
    elif delta_label:
        delta_html = f'<div class="k-delta flat">—&nbsp; No comparison available</div>'
    st.markdown(
        f'<div class="pesco-kpi"><div class="k-label">{label}</div>'
        f'<div class="k-value">{value}</div><div class="k-note">{note}</div>{delta_html}</div>',
        unsafe_allow_html=True
    )

rng_src = s["Date"] if not s.empty else (t["Date"] if t is not None and not t.empty else pd.Series(dtype="datetime64[ns]"))
range_text = f"{rng_src.min():%d %b %Y} – {rng_src.max():%d %b %Y}" if not rng_src.empty else "No date range available"
st.markdown(f"""
<div class="pesco-hero">
  <h1>🛒 PESCO MART | Sales &amp; Performance</h1>
  <p>{month_sel} &nbsp;·&nbsp; {', '.join(loc_sel)} &nbsp;·&nbsp; {range_text}</p>
</div>
""", unsafe_allow_html=True)
if prod_q:
    st.caption("Product filter is active. Sales, quantity, cost and margin reflect matching products; tax, orders and payment methods remain transaction-level totals.")

# Daily product files are authoritative for Sales, Quantity, Cost and Margin.
gsel = gaps[gaps["Location"].isin(loc_sel)]
if month_sel != "All months":
    gsel = gsel[gsel["Month"] == month_sel]
if SHOW_DATA_WARNINGS and not gsel.empty and not prod_q:
    st.warning("Daily product files are missing for some transaction dates. Sales/Qty/Cost/Margin from the daily files may be incomplete. Missing: " + missing_text(gsel))

cur, _ = kpis(month_sel)

# Compare a selected month with the immediately preceding calendar month.
# In All months view, show the latest available month-on-month movement while
# keeping the headline values as the selected all-period totals.
if month_sel == "All months":
    latest_period = max(months) if months else None
    comparison_period = (str(pd.Period(latest_period, freq="M") - 1)
                         if latest_period else None)
    comparison_caption = "latest month vs prior month"
    comparison_current, comparison_previous = latest_period, comparison_period
else:
    comparison_current = month_sel
    comparison_previous = str(pd.Period(month_sel, freq="M") - 1)
    comparison_caption = "vs previous month"

prev = kpis(comparison_previous)[0] if comparison_previous in months else None
mom_cur = kpis(comparison_current)[0] if comparison_current in months else cur

def pct_change(now, before):
    if before is None or pd.isna(before):
        return None
    if before == 0:
        return 0.0 if now == 0 else None
    return (now - before) / abs(before) * 100

def change_for(key):
    if prev is None:
        return None
    return pct_change(mom_cur[key], prev[key])

# Main KPI cards — all use the same card design and month-on-month percentage.
main_kpis = [
    ("TOTAL SALES", f"₦{cur['Sales']:,.2f}", "Daily CSV · Value (including VAT)", "Sales"),
    ("TOTAL COST", f"₦{cur['Cost']:,.2f}", "Daily CSV · TotCost", "Cost"),
    ("TOTAL MARGIN", f"₦{cur['Margin']:,.2f}", "Daily CSV · Margin", "Margin"),
    ("TOTAL QUANTITY", f"{cur['Qty']:,.0f}", "Daily CSV · Qty sold", "Qty"),
]
cols = st.columns(4, gap="medium")
for col, (label, value, note, key) in zip(cols, main_kpis):
    with col:
        render_kpi(label, value, note, change_for(key), comparison_caption)

# Secondary metrics are also KPI cards, not Streamlit's default metric widgets.
secondary_items = [
    ("MARGIN RATE", f"{cur['MarginPct']:.2f}%", "Margin ÷ Sales", "MarginPct"),
    ("TOTAL ORDERS", f"{cur['Orders']:,.0f}" if cur["Orders"] is not None else "N/A",
     "Unique transaction IDs", "Orders"),
    ("TOTAL TAX", f"₦{cur['Tax']:,.2f}" if cur["Tax"] is not None else "N/A",
     "Monthly transaction export", "Tax"),
    ("SALES PER ORDER", f"₦{cur['Sales'] / cur['Orders']:,.2f}" if cur["Orders"] else "N/A",
     "Sales ÷ Orders", "SalesPerOrder"),
]
def value_for_metric(k, d):
    if k == "SalesPerOrder":
        return d["Sales"] / d["Orders"] if d.get("Orders") else 0
    return d.get(k)

secondary_cols = st.columns(4, gap="medium")
for col, (label, value, note, key) in zip(secondary_cols, secondary_items):
    delta = None
    if prev is not None:
        delta = pct_change(value_for_metric(key, mom_cur), value_for_metric(key, prev))
    with col:
        render_kpi(label, value, note, delta, comparison_caption)

st.caption("Percentage change compares the current month with the immediately preceding calendar month. In All months view, the percentage reflects the latest available month versus the prior month; headline values remain all-period totals.")

if t is not None and not t.empty:
    pay = t.groupby("paymentMethod")["Sales"].sum().sort_values(ascending=False)
    st.markdown("**Sales by payment method**")
    pc = st.columns(max(len(pay), 1))
    for col, (m_, v) in zip(pc, pay.items()):
        with col:
            render_kpi(str(m_).upper(), f"₦{v:,.2f}",
                       f"{pct(v, pay.sum()):.1f}% share of transaction-file sales",
                       None, "")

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
                render_kpi(f"{loc.upper()} SALES", f"₦{wide[loc].sum():,.2f}",
                           f"Daily average: ₦{wide[loc].mean():,.2f} · Best day: {wide[loc].idxmax():%d %b} (₦{wide[loc].max():,.2f})",
                           None, "")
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
        tx_loc = t.groupby("Location").agg(
            TotalOrders=("Orders", "sum"), Total_tax=("Tax", "sum"),
            TransactionSales=("Sales", "sum"))
        loc_tbl = loc_tbl.join(tx_loc, how="left").fillna(0)
    else:
        loc_tbl["TransactionSales"] = loc_tbl["TotalSales"]
    loc_tbl["PSales"] = loc_tbl["TotalSales"]
loc_tbl = loc_tbl.reset_index().rename(columns={"index": "Location"})
loc_tbl["MarginPct"] = [pct(m, a) for m, a in zip(loc_tbl["TotalMargin"], loc_tbl["PSales"])]
loc_tbl["ProductFileCoveragePct"] = [pct(p, a) for p, a in zip(loc_tbl["PSales"], loc_tbl["TransactionSales"])]
loc_tbl["SharePct"] = [pct(a, loc_tbl["TotalSales"].sum()) for a in loc_tbl["TotalSales"]]
order_cols = [c for c in ["Location", "TotalOrders", "TotalQty", "TotalCost", "Total_tax", "TotalSales",
                          "TotalMargin", "MarginPct", "SharePct", "ProductFileCoveragePct"] if c in loc_tbl.columns]
loc_tbl = loc_tbl.sort_values("TotalSales", ascending=False)[order_cols + ["PSales"]]


def _fix_loc(row):
    row["MarginPct"] = pct(row["TotalMargin"], row["PSales"])
    row["ProductFileCoveragePct"] = pct(row["PSales"], row["TransactionSales"])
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
    st.caption("Sales (Value), Qty, Cost and Margin come from the daily location CSVs. Orders and Tax come from the monthly transaction files. Product-file coverage compares daily CSV sales with transaction-export sales.")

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
                           format_func=lambda x: {"total_Best_Performances": "Sales", "TotalSales": "Sales",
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
    base = flt(sales, "All months", loc_sel, prod_q)
    mon = base.groupby(["Month", "Location"], as_index=False).agg(
        TotalSales=("TotalSales", "sum"), TotalQty=("Qty", "sum"), TotalMargin=("Margin", "sum"))
    opts = ["TotalSales", "TotalQty", "TotalMargin"]
    if tx is not None:
        orders_mon = flt(tx, "All months", loc_sel).groupby(["Month", "Location"], as_index=False).agg(
            TotalOrders=("Orders", "sum"))
        mon = mon.merge(orders_mon, on=["Month", "Location"], how="left").fillna({"TotalOrders": 0})
        opts.append("TotalOrders")
    if mon["Month"].nunique() < 2:
        st.info("Only one month of daily product data is available for this selection.")
    pick = st.radio("Measure", opts, horizontal=True,
                    format_func=lambda x: {"TotalSales":"Sales (Value)", "TotalQty":"Quantity", "TotalMargin":"Margin", "TotalOrders":"Orders"}[x])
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
        stock_cards = [
            ("STOCK AT COST", f"₦{st_f['TotalCost'].sum():,.2f}", "Current inventory cost"),
            ("STOCK AT SALE VALUE", f"₦{st_f['TotalValue'].sum():,.2f}", "Potential inventory sales value"),
            ("ZERO / NEGATIVE STOCK", f"{(st_f['CurrentStock'] <= 0).sum():,}", "Products requiring replenishment"),
        ]
        for col, (label, value, note) in zip(c, stock_cards):
            with col:
                render_kpi(label, value, note, None, "")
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
