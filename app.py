"""
PESCO MART Sales Analytics - single-file Streamlit app.

  * Daily product files  (<Location>/<d-Mon-YYYY>.csv)  -> Total Sales (Value), Cost (TotCost), Margin, Qty, products
  * Monthly Excel files  (<Mon>_<YYYY>_All_locations_by_Tax.xlsx) -> Tax, payment methods, orders
Folder: data/PESCO MART/PESCO MART Daily by Location/   (Excel files may sit in it or in its Monthly/ sub-folder)
"""
import hashlib
import re
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

ROOT = Path(__file__).parent
DATA_DIR = ROOT / "data"
LOCATION_FIX = {"alakia": "Alakia", "elebu": "Elebu", "olodo": "Olodo", "oldo": "Olodo"}
LOCATION_COLORS = {"Alakia": "#1f77b4", "Elebu": "#e8590c", "Olodo": "#2ca02c"}
# one fixed colour per payment method (used for the cards, charts and table columns)
PAY_MAP = {"Cash": "#2a9d8f", "Card": "#3b82f6", "Transfer": "#d4a017", "Cash & Transfer": "#f4722b",
           "Moniepoint": "#8b5cf6", "Unknown": "#6c757d"}


def pay_color(method: str) -> str:
    return PAY_MAP.get(method, "#db2777")


def light(hex_color: str, a: float = 0.16) -> str:
    """Very light version of a colour (mixed with white) - safe background behind dark text."""
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "#%02x%02x%02x" % tuple(round(c * a + 255 * (1 - a)) for c in (r, g, b))
SKIP_WORDS = ("Combined", "Performance", "Report", "Summary", "week")

st.set_page_config(page_title="PESCO MART Analytics", page_icon="🛒", layout="wide")

st.markdown("""
<style>
/* ── HEADLINE CARDS: edit sizes / colours here ─────────────────────────────── */
.kpi{background:#ffffff;color:#111827;border:1px solid #d1d5db;border-left:8px solid var(--accent,#1f77b4);
     border-radius:14px;padding:16px 20px 14px 20px;margin-bottom:14px;box-shadow:0 2px 6px rgba(0,0,0,.20)}
.kpi-label{font-size:.9rem;letter-spacing:.06em;text-transform:uppercase;font-weight:800;color:#374151}   /* title */
.kpi-value{font-size:clamp(1.5rem,2vw,2.3rem);font-weight:800;line-height:1.25;margin-top:4px;
           color:#0f172a;white-space:nowrap}                                                              /* big number */
.kpi-sub{font-size:.88rem;margin-top:4px;color:#4b5563;min-height:1.2em}                                  /* small text */
.kpi-up{color:#15803d;font-weight:800}.kpi-down{color:#b91c1c;font-weight:800}
.kpi-bar{height:7px;border-radius:4px;background:#e5e7eb;margin-top:10px}
.kpi-bar>span{display:block;height:100%;border-radius:4px;background:var(--accent,#1f77b4)}
.kpi-head{font-size:.95rem;font-weight:800;letter-spacing:.06em;text-transform:uppercase;opacity:.9;margin:8px 0 10px}
</style>
""", unsafe_allow_html=True)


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


def to_num(s: pd.Series) -> pd.Series:
    if s.dtype == object:
        s = s.astype(str).str.replace(",", "", regex=False).str.strip()
    return pd.to_numeric(s, errors="coerce").fillna(0)


DAILY_DIR = find_dir(DATA_DIR / "PESCO MART" / "PESCO MART Daily by Location",
                     DATA_DIR / "PESCO MART Daily by Location", ROOT / "PESCO MART Daily by Location")
STOCK_DIR = find_dir(DATA_DIR / "Current stock", ROOT / "Current stock")


def files_signature(folder) -> str:
    """Changes whenever a data file is added, removed or edited -> the cached loaders re-read the files."""
    if folder is None or not folder.exists():
        return "none"
    items = []
    for f in folder.rglob("*"):
        if f.is_file() and f.suffix.lower() in ("", ".csv", ".xlsx"):
            stt = f.stat()
            items.append((str(f.relative_to(folder)), stt.st_size, int(stt.st_mtime)))
    return hashlib.md5(repr(sorted(items)).encode()).hexdigest()


@st.cache_data(ttl=600, show_spinner="Reading daily product files...")
def load_sales(signature: str):
    """Daily product files of every location folder, combined."""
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
            d = d.rename(columns=lambda c: str(c).strip())
            d = d.rename(columns={"Name": "Product Name", "TotCost": "TotalCost", "Value": "TotalSales"})
            d["Location"], d["Date"] = loc, date
            frames.append(d)
    if not frames:
        return None, skipped
    data = pd.concat(frames, ignore_index=True)
    mask = data.apply(lambda c: c.astype(str).str.contains("Total", case=False, na=False)).any(axis=1)
    data = data[~mask].copy()  # drop footer rows such as "Total:"
    data["Product Name"] = clean_names(data["Product Name"])
    for c in ["Qty", "TotalSales", "TotalCost", "Margin"]:
        data[c] = to_num(data[c])
    data = data[["Date", "Location", "Product Name", "Qty", "TotalSales", "TotalCost", "Margin"]]
    return data.sort_values(["Date", "Location", "Product Name"]).reset_index(drop=True), skipped


TAX_COLS = {"date": "date", "location": "location", "qty": "Qty", "itemssold": "Qty", "sales": "Sales",
            "amount": "Sales", "paymentmethod": "paymentMethod", "tax": "tax", "transactionid": "transactionId"}
KNOWN_PAY = ["Cash", "Card", "Transfer", "Cash & Transfer", "Moniepoint"]
PAY_CANON = {"cash": "Cash", "card": "Card", "transfer": "Transfer", "cashtransfer": "Cash & Transfer",
             "moniepoint": "Moniepoint", "monipoint": "Moniepoint"}


def canon_payment(v) -> str:
    """Same category however it was typed: 'cash', 'CASH ', 'Cash and Transfer', 'MoniePoint' ..."""
    if pd.isna(v) or str(v).strip().lower() in ("", "nan", "none"):
        return "Unknown"
    raw = str(v).strip()
    key = re.sub(r"[^a-z]", "", re.sub(r"\band\b", " ", raw.lower()))
    return PAY_CANON.get(key, re.sub(r"\s+", " ", raw).title())


def _read_tax_file(f: Path):
    """Find the sheet + header row that holds the transaction columns (case/space tolerant)."""
    if f.suffix.lower() == ".csv":
        sheets = {"csv": pd.read_csv(f, header=None, encoding="utf-8-sig")}
    else:
        sheets = pd.read_excel(f, sheet_name=None, header=None)
    for raw in sheets.values():
        for i in range(min(10, len(raw))):
            names = [str(v).strip().lower().replace(" ", "") for v in raw.iloc[i].tolist()]
            if "date" in names and "location" in names and ("sales" in names or "amount" in names):
                t = raw.iloc[i + 1:].copy()
                t.columns = names
                t = t.rename(columns=TAX_COLS)
                t = t.loc[:, ~t.columns.duplicated()]
                need = ["date", "location", "Qty", "Sales", "paymentMethod", "tax"]
                for c in need:
                    if c not in t.columns:
                        t[c] = 0 if c in ("Qty", "Sales", "tax") else None
                t = t[need + (["transactionId"] if "transactionId" in t.columns else [])].copy()
                t["date"] = pd.to_datetime(t["date"], errors="coerce")
                n_bad = int(t["date"].isna().sum())
                return t.dropna(subset=["date"]).reset_index(drop=True), n_bad
    raise ValueError("no sheet with date/location/Sales columns")


@st.cache_data(ttl=600, show_spinner="Reading monthly Excel files (tax, payments)...")
def load_tx(signature: str):
    """
    Monthly Excel files -> one row per Date x Location x paymentMethod, plus a read log and quality counts.
    Files are looked for in the main folder AND in Monthly/. If the same month exists twice,
    the more complete copy (latest date, then most rows) is used, so an old copy can never hide a newer one.
    """
    diag, quality = [], {"rows_without_date": 0, "blank_payment_rows": 0, "blank_payment_sales": 0.0, "other_methods": []}
    if DAILY_DIR is None:
        return None, pd.DataFrame(diag), quality
    cands = []
    for folder in (DAILY_DIR / "Monthly", DAILY_DIR):
        if not folder.exists():
            continue
        for f in sorted(folder.glob("*_All_locations_by_Tax.*")):
            if f.suffix.lower() not in (".xlsx", ".csv"):
                continue
            where = "Monthly/" if folder.name == "Monthly" else "main folder"
            try:
                t, bad = _read_tax_file(f)
                if t.empty:
                    raise ValueError("no rows with a valid date")
                month = t["date"].dt.to_period("M").mode().iloc[0]
                cands.append({"f": f, "t": t, "bad": bad, "month": month, "where": where,
                              "score": (t["date"].max(), len(t), f.suffix.lower() == ".xlsx")})
            except Exception as e:
                diag.append({"File": f.name, "Folder": where, "Month": "", "Rows": 0, "From": None, "To": None,
                             "Sales": 0.0, "Used": f"FAILED: {e}"})
    chosen = {}
    for c in cands:
        if c["month"] not in chosen or c["score"] > chosen[c["month"]]["score"]:
            chosen[c["month"]] = c
    for c in cands:
        used = chosen[c["month"]] is c
        diag.append({"File": c["f"].name, "Folder": c["where"], "Month": str(c["month"]), "Rows": len(c["t"]),
                     "From": c["t"]["date"].min().date(), "To": c["t"]["date"].max().date(),
                     "Sales": float(to_num(c["t"]["Sales"]).sum()),
                     "Used": "yes" if used else "no (a more complete copy of this month is used)"})
    log = pd.DataFrame(diag)
    if not chosen:
        return None, log, quality
    t = pd.concat([c["t"] for c in chosen.values()], ignore_index=True)
    quality["rows_without_date"] = int(sum(c["bad"] for c in chosen.values()))
    if "transactionId" in t.columns:  # a transaction that sits in two files (e.g. 31 Dec / 1 Jan) is counted once
        has = t["transactionId"].notna()
        t = pd.concat([t[~has], t[has].drop_duplicates(subset=["transactionId", "location"])], ignore_index=True)
    t["Date"] = t["date"].dt.normalize()
    t["Location"] = t["location"].map(clean_location)
    for c in ["Qty", "Sales", "tax"]:
        t[c] = to_num(t[c])
    blank = t["paymentMethod"].map(canon_payment).eq("Unknown")
    quality["blank_payment_rows"] = int(blank.sum())
    quality["blank_payment_sales"] = float(t.loc[blank, "Sales"].sum())
    t["paymentMethod"] = t["paymentMethod"].map(canon_payment)
    quality["other_methods"] = sorted(set(t["paymentMethod"]) - set(KNOWN_PAY) - {"Unknown"})
    g = (t.groupby(["Date", "Location", "paymentMethod"], as_index=False)
         .agg(Orders=("Sales", "size"), Qty=("Qty", "sum"), Sales=("Sales", "sum"), Tax=("tax", "sum")))
    return g, log, quality


def stock_location(name) -> str:
    low = str(name).strip(" ,").lower()
    for key, val in LOCATION_FIX.items():
        if key in low:
            return val
    return str(name).strip(" ,").title()


STOCK_NUM = ["CurrentStock", "CurrentVolume", "TotalStock", "CostPrice", "SalePrice", "TotalCost", "TotalValue", "Margin"]


@st.cache_data(ttl=600, show_spinner="Reading stock reports...")
def load_stock(signature: str):
    """Newest readable stock report of each location folder (StockReport_YYYY_MM_DD_HHMM[.csv])."""
    if STOCK_DIR is None:
        return None, pd.DataFrame(columns=["Location", "ReportCost", "ReportValue"])
    out, footers = [], []
    for folder in sorted(STOCK_DIR.iterdir()):
        if not folder.is_dir():
            continue
        files = sorted([f for f in folder.iterdir() if f.is_file() and f.suffix.lower() in ("", ".csv")],
                       key=lambda p: p.name)
        st_df, used = None, None
        for f in reversed(files):
            try:
                st_df, used = pd.read_csv(f, encoding="utf-8-sig"), f
                break
            except Exception:
                continue
        if st_df is None:
            continue
        st_df = st_df.rename(columns=lambda c: str(c).strip()).rename(columns={"Name": "Product Name"})
        st_df = st_df[st_df["Product Name"].notna()]
        is_total = st_df["Product Name"].astype(str).str.contains("TOTAL:", case=False, na=False)
        if is_total.any():  # the report's own "Total:" row, kept only to cross-check our sums
            ft = st_df[is_total].iloc[-1]
            footers.append({"Location": stock_location(folder.name), "ReportCost": float(to_num(pd.Series([ft.get("TotalCost")])).iloc[0]),
                            "ReportValue": float(to_num(pd.Series([ft.get("TotalValue")])).iloc[0])})
        st_df = st_df[~is_total].copy()
        st_df["Location"] = stock_location(folder.name)
        st_df["Product Name"] = clean_names(st_df["Product Name"])
        st_df["CategoryName"] = (st_df["CategoryName"].fillna("Uncategorised").astype(str).str.strip().str.title()
                                 if "CategoryName" in st_df.columns else "Uncategorised")
        for c in STOCK_NUM:
            st_df[c] = to_num(st_df[c]) if c in st_df.columns else 0.0
        m = re.search(r"(\d{4})_(\d{2})_(\d{2})", used.name)
        st_df["ReportDate"] = pd.Timestamp(int(m[1]), int(m[2]), int(m[3])) if m else pd.NaT
        out.append(st_df[["Location", "Product Name", "CategoryName"] + STOCK_NUM + ["ReportDate"]])
    return (pd.concat(out, ignore_index=True) if out else None), pd.DataFrame(footers, columns=["Location", "ReportCost", "ReportValue"])


daily_sig, stock_sig = files_signature(DAILY_DIR), files_signature(STOCK_DIR)
sales, skipped_files = load_sales(daily_sig)
tx, tx_log, tx_quality = load_tx(daily_sig)
stock, stock_footer = load_stock(stock_sig)
if sales is None:
    st.error("No daily product files found. Put them under data/PESCO MART/PESCO MART Daily by Location/<Location>/.")
    st.stop()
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


def fmt_table(df: pd.DataFrame, col_tints=None, row_tints=None, row_key=None):
    """Commas, no decimals, GRAND TOTAL (last row) bold.
    col_tints {column: colour}: light background for a whole column; row_tints {value: colour}: per row by column row_key."""
    df = df.reset_index(drop=True)
    fmt = {c: ("{:.1f}%" if str(c).endswith("Pct") else "{:,.0f}")
           for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}
    sty = df.style.format(fmt, na_rep="-")
    for col, colour in (col_tints or {}).items():
        if col in df.columns:
            sty = sty.apply(lambda c, colour=colour: [f"background-color: {colour}; color: #111827"] * len(c), subset=[col])
    if row_tints and row_key in df.columns:
        sty = sty.apply(lambda r: [f"background-color: {row_tints[r[row_key]]}; color: #111827"
                                   if r[row_key] in row_tints else ""] * len(r), axis=1)

    def bold_last(row):
        return ["font-weight: bold; background-color: #f2f2f2; color: #111827" if row.name == df.index[-1] else ""] * len(row)

    return sty.apply(bold_last, axis=1)


def with_total(df, label_col, fix=None):
    num = df.select_dtypes("number")
    row = {c: (num[c].sum() if c in num.columns else "") for c in df.columns}
    row[label_col] = "GRAND TOTAL"
    if fix:
        fix(row)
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


def card(col, label, value, sub="", accent="#1f77b4", bar=None, bg=None):
    bar_html = f'<div class="kpi-bar"><span style="width:{min(max(bar, 0), 100):.1f}%"></span></div>' if bar is not None else ""
    col.markdown(f'<div class="kpi" style="--accent:{accent};{f'background:{bg};' if bg else ''}"><div class="kpi-label">{label}</div>'
                 f'<div class="kpi-value">{value}</div><div class="kpi-sub">{sub}</div>{bar_html}</div>',
                 unsafe_allow_html=True)


def delta_html(cur_v, prev_v, prev_label):
    if prev_v in (None, 0) or cur_v is None:
        return ""
    ch = (cur_v - prev_v) / prev_v * 100
    cls, arrow = ("kpi-up", "▲") if ch >= 0 else ("kpi-down", "▼")
    return f'<span class="{cls}">{arrow} {abs(ch):.1f}%</span> vs {prev_label}'


# ═════════════════════════ sidebar filters ═════════════════════════
st.sidebar.title("🛒 PESCO MART")
if st.sidebar.button("🔄 Refresh data"):
    st.cache_data.clear()
    st.rerun()
months = sorted(sales["Month"].unique(), reverse=True)
month_sel = st.sidebar.selectbox("Month", ["All months"] + months)
all_locs = sorted(sales["Location"].unique())          # only the location folders (Alakia, Elebu, Olodo)
loc_sel = st.sidebar.multiselect("Location", all_locs, default=all_locs)
prod_q = st.sidebar.text_input("Product name contains")
if not loc_sel:
    st.warning("Select at least one location.")
    st.stop()

s = flt(sales, month_sel, loc_sel, prod_q)
if s.empty:
    st.warning("No data match these filters.")
    st.stop()
dmin, dmax = s["Date"].min().date(), s["Date"].max().date()
d_from, d_to = (st.sidebar.slider("Date range", min_value=dmin, max_value=dmax, value=(dmin, dmax),
                                  format="DD-MMM-YYYY") if dmin < dmax else (dmin, dmax))
s = s[(s["Date"] >= pd.Timestamp(d_from)) & (s["Date"] <= pd.Timestamp(d_to))]
full_range = (d_from, d_to) == (dmin, dmax)

# reconciliation: product-file Value vs monthly-file Sales (shown only inside the collapsed "Data sources" box)
recon = None
if tx is not None:
    a = sales.groupby(["Month", "Location"]).agg(Days=("Date", "nunique"), ProductFileSales=("TotalSales", "sum"))
    b = tx.groupby(["Month", "Location"]).agg(MonthlyFileSales=("Sales", "sum"))
    recon = a.join(b, how="outer").fillna(0)
    recon["Difference"] = recon["MonthlyFileSales"] - recon["ProductFileSales"]
    recon = recon.reset_index().sort_values(["Month", "Location"], ascending=[False, True])
with st.sidebar.expander("Data sources"):
    st.caption(f"Product files: {sales['Date'].nunique()} days, {len(sales):,} rows "
               f"({sales['Date'].min():%d %b %Y} to {sales['Date'].max():%d %b %Y})")
    if skipped_files:
        st.caption("Unreadable files skipped: " + ", ".join(skipped_files))
    if tx_log is not None and len(tx_log):
        st.caption("Monthly Excel files read:")
        st.dataframe(tx_log, width="stretch", hide_index=True)
        if tx_quality["rows_without_date"] or tx_quality["blank_payment_rows"] or tx_quality["other_methods"]:
            st.caption(f"Excel rows without a valid date (not counted): {tx_quality['rows_without_date']:,} · "
                       f"rows with no payment method (shown as Unknown): {tx_quality['blank_payment_rows']:,} · "
                       f"other payment names: {', '.join(tx_quality['other_methods']) or 'none'}")
    if tx is not None:
        st.caption("Locations written in the Excel files: " + ", ".join(sorted(tx["Location"].unique())))
    if recon is not None:
        st.caption("Product-file Value vs monthly-file Sales (Difference should be 0):")
        st.dataframe(recon.style.format({"ProductFileSales": "{:,.0f}", "MonthlyFileSales": "{:,.0f}",
                                         "Difference": "{:,.0f}"}), width="stretch", hide_index=True)


# ═════════════════════════ headline KPI cards ═════════════════════════
def kpis(month):
    sp = flt(sales, month, loc_sel, prod_q)
    return {"Sales": sp["TotalSales"].sum(), "Cost": sp["TotalCost"].sum(), "Margin": sp["Margin"].sum(),
            "Qty": sp["Qty"].sum()}


tot_sales, tot_cost, tot_margin, tot_qty = (s["TotalSales"].sum(), s["TotalCost"].sum(), s["Margin"].sum(), s["Qty"].sum())

prev_month, prev = None, None
if month_sel != "All months" and full_range and month_sel in months:
    i = months.index(month_sel)
    prev_month = months[i + 1] if i + 1 < len(months) else None
    if prev_month:
        prev = kpis(prev_month)
pl = prev_month or ""

st.title("PESCO MART Sales Analytics")
st.caption(f"{month_sel} · {', '.join(loc_sel)} · {d_from:%d %b %Y} to {d_to:%d %b %Y}")

st.markdown('<div class="kpi-head">Sales performance</div>', unsafe_allow_html=True)
r1 = st.columns(4)
card(r1[0], "Total Sales", f"{tot_sales:,.0f}", delta_html(tot_sales, prev and prev["Sales"], pl) or "Value incl. VAT", "#1f77b4")
card(r1[1], "Total Cost", f"{tot_cost:,.0f}", delta_html(tot_cost, prev and prev["Cost"], pl) or "Cost of goods sold", "#e8590c")
card(r1[2], "Total Margin", f"{tot_margin:,.0f}", delta_html(tot_margin, prev and prev["Margin"], pl) or "Profit margin", "#2ca02c")
card(r1[3], "Margin %", f"{pct(tot_margin, tot_sales):.1f}%", "Margin / Total Sales", "#17a2b8", bar=pct(tot_margin, tot_sales))
r2 = st.columns(4)
day_sales = s.groupby("Date")["TotalSales"].sum()
card(r2[0], "Quantity Sold", f"{tot_qty:,.0f}", delta_html(tot_qty, prev and prev["Qty"], pl) or "Units sold", "#7b4fbf")
card(r2[1], "Avg Sales per Day", f"{day_sales.mean():,.0f}", f"{len(day_sales)} trading days", "#34495e")
card(r2[2], "Products Sold", f"{s['Product Name'].nunique():,}", "unique product names", "#c0392b")
card(r2[3], "Best Day", f"{day_sales.max():,.0f}", f"{day_sales.idxmax():%d %b %Y}", "#6c757d")

tab_names = ["📈 Daily trend", "🧺 Product trend", "📍 Locations", "💳 Payment methods", "📦 Products", "🗓️ Month comparison"]
if stock is not None:
    tab_names.append("🏬 Stock")
tab_names.append("⬇️ Export")
tabs = dict(zip(tab_names, st.tabs(tab_names)))

# ═════════════════════════ Daily trend by location ═════════════════════════
with tabs["📈 Daily trend"]:
    st.subheader("Daily sales by location")
    if s.empty:
        st.info("No data for these filters.")
    else:
        show_labels = st.checkbox("Show data labels", value=True, key="lbl_loc")
        wide = daily_wide(s, "Location", pd.date_range(d_from, d_to), "TotalSales")
        wide = wide.reindex(columns=[l for l in all_locs if l in loc_sel], fill_value=0)
        st.plotly_chart(trend_chart(wide, f"Daily Total Sales by Location ({d_from:%d %b} to {d_to:%d %b %Y})",
                                    LOCATION_COLORS, show_labels), width="stretch")
        cols = st.columns(min(len(wide.columns), 4))
        for i, loc in enumerate(wide.columns):
            card(cols[i % len(cols)], f"{loc} total sales", f"{wide[loc].sum():,.0f}",
                 f"Avg {wide[loc].mean():,.0f}/day · best {wide[loc].idxmax():%d %b}",
                 LOCATION_COLORS.get(loc, "#6c757d"))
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
        wide_p = daily_wide(s, "Product Name", pd.date_range(d_from, d_to), "TotalSales")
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
loc_tbl = s.groupby("Location").agg(TotalQty=("Qty", "sum"), TotalCost=("TotalCost", "sum"),
                                    TotalSales=("TotalSales", "sum"), TotalMargin=("Margin", "sum"))
loc_tbl = loc_tbl.reset_index().sort_values("TotalSales", ascending=False)
loc_tbl["MarginPct"] = [pct(m, a) for m, a in zip(loc_tbl["TotalMargin"], loc_tbl["TotalSales"])]
loc_tbl["SharePct"] = [pct(a, loc_tbl["TotalSales"].sum()) for a in loc_tbl["TotalSales"]]


def _fix_loc(r):
    r["MarginPct"] = pct(r["TotalMargin"], r["TotalSales"])
    r["SharePct"] = 100.0


loc_tbl = with_total(loc_tbl, "Location", _fix_loc)

with tabs["📍 Locations"]:
    body = loc_tbl[loc_tbl["Location"] != "GRAND TOTAL"]
    c1, c2 = st.columns(2)
    c1.plotly_chart(px.pie(body, names="Location", values="TotalSales", hole=0.45, title="Sales share",
                           color="Location", color_discrete_map=LOCATION_COLORS), width="stretch")
    c2.plotly_chart(px.bar(body, x="Location", y="MarginPct", text_auto=".1f", title="Margin % by location",
                           color="Location", color_discrete_map=LOCATION_COLORS), width="stretch")
    st.dataframe(fmt_table(loc_tbl), width="stretch", hide_index=True)

# ═════════════════════════ Payment methods (separate, own filters) ═════════════════════════
with tabs["💳 Payment methods"]:
    st.caption("This tab reads the monthly Excel files only. It follows the sidebar Month and Date range; "
               "the location filter below is separate (Excel location names).")
    if tx is None:
        st.info("No monthly Excel files were read (see 'Data sources' in the sidebar).")
    else:
        pmonths = sorted(tx["Month"].unique(), reverse=True)
        p_all_locs = sorted(tx["Location"].unique())
        p_locs = st.multiselect("Payment locations (as written in the Excel files)", p_all_locs, default=p_all_locs)
        p_from, p_to = d_from, d_to                      # follows the sidebar Month and Date range
        ptx = tx[tx["Location"].isin(p_locs)]
        ptx = ptx[(ptx["Date"] >= pd.Timestamp(p_from)) & (ptx["Date"] <= pd.Timestamp(p_to))]
        if month_sel != "All months":
            ptx = ptx[ptx["Month"] == month_sel]
        st.markdown(f"**Showing {month_sel}: {p_from:%d %b %Y} to {p_to:%d %b %Y}** (same Month and Date range as the sidebar)")
        if ptx.empty:
            want = pd.Timestamp(month_sel + "-01").strftime("%b_%Y") if month_sel != "All months" else ""
            st.info(f"No payment records in the monthly Excel files for {month_sel} "
                    f"({p_from:%d %b} to {p_to:%d %b %Y}). "
                    f"Months found in the Excel files: {', '.join(pmonths)}."
                    + (f" Check that {want}_All_locations_by_Tax.xlsx exists and has rows for these dates." if want else ""))
        else:
            pay = ptx.groupby("paymentMethod").agg(Sales=("Sales", "sum"), Orders=("Orders", "sum"), Tax=("Tax", "sum"))
            pay = pay.sort_values("Sales", ascending=False)
            p_sales, p_orders, p_tax = pay["Sales"].sum(), pay["Orders"].sum(), pay["Tax"].sum()

            st.markdown('<div class="kpi-head">Payment summary</div>', unsafe_allow_html=True)
            k = st.columns(4)
            card(k[0], "Total Sales (all methods)", f"{p_sales:,.0f}", "Sum of the payment methods", "#1f77b4")
            card(k[1], "Orders", f"{p_orders:,.0f}", "Transactions", "#34495e")
            card(k[2], "Total Tax", f"{p_tax:,.0f}", "From the Excel files", "#c0392b")
            card(k[3], "Sales per Order", f"{(p_sales / p_orders if p_orders else 0):,.0f}", "Sales / Orders", "#6c757d")

            st.markdown('<div class="kpi-head">Sales by payment method</div>', unsafe_allow_html=True)
            cols = st.columns(min(len(pay), 6))
            for i, (m_, row) in enumerate(pay.iterrows()):
                share = pct(row["Sales"], p_sales)
                card(cols[i % len(cols)], m_, f"{row['Sales']:,.0f}",
                     f"{share:.1f}% · {row['Orders']:,.0f} orders · tax {row['Tax']:,.0f}",
                     pay_color(m_), bar=share, bg=light(pay_color(m_), 0.18))

            # check against the daily product files for the same period and locations
            pf = sales[(sales["Date"] >= pd.Timestamp(p_from)) & (sales["Date"] <= pd.Timestamp(p_to))
                       & sales["Location"].isin(p_locs)]
            dv = pf["TotalSales"].sum() - p_sales
            dv = 0.0 if abs(dv) < 0.5 else dv
            st.markdown('<div class="kpi-head">Check against the daily product files</div>', unsafe_allow_html=True)
            v = st.columns(3)
            card(v[0], "Product files (Value)", f"{pf['TotalSales'].sum():,.0f}", "Same period, same locations", "#1f77b4")
            card(v[1], "Payment methods (Excel)", f"{p_sales:,.0f}", "Sales column", "#2a9d8f")
            card(v[2], "Difference", f"{dv:,.0f}", "✅ matches" if dv == 0 else "⚠️ does not match",
                 "#2ca02c" if dv == 0 else "#d73027")
            if dv != 0:
                vl = (pf.groupby("Location")["TotalSales"].sum().rename("Product files (Value)").to_frame()
                      .join(ptx.groupby("Location")["Sales"].sum().rename("Payment methods (Excel)"), how="outer").fillna(0))
                vl["Difference"] = vl["Product files (Value)"] - vl["Payment methods (Excel)"]
                st.dataframe(fmt_table(with_total(vl.reset_index(), "Location")), width="stretch", hide_index=True)
                vd = (pf.groupby("Date")["TotalSales"].sum().rename("Product files (Value)").to_frame()
                      .join(ptx.groupby("Date")["Sales"].sum().rename("Payment methods (Excel)"), how="outer").fillna(0))
                vd["Difference"] = vd["Product files (Value)"] - vd["Payment methods (Excel)"]
                vd = vd[vd["Difference"].abs() >= 1].reset_index()
                if not vd.empty:
                    vd["Date"] = vd["Date"].dt.strftime("%d-%b-%Y")
                    st.caption(f"{len(vd)} day(s) where the two sources differ:")
                    st.dataframe(fmt_table(vd), width="stretch", hide_index=True)
            notes = []
            if tx_quality["blank_payment_rows"]:
                notes.append(f"{tx_quality['blank_payment_rows']:,} Excel rows have no payment method (shown as 'Unknown').")
            if tx_quality["rows_without_date"]:
                notes.append(f"{tx_quality['rows_without_date']:,} Excel rows have no valid date and are not counted.")
            if tx_quality["other_methods"]:
                notes.append("Other payment names kept as separate categories: " + ", ".join(tx_quality["other_methods"]) + ".")
            for n_ in notes:
                st.caption("• " + n_)

            st.markdown("---")
            c1, c2 = st.columns(2)
            c1.plotly_chart(px.pie(pay.reset_index(), names="paymentMethod", values="Sales", hole=0.45,
                                   color="paymentMethod", color_discrete_map=PAY_MAP,
                                   title="Sales by payment method"), width="stretch")
            c2.plotly_chart(px.bar(ptx.groupby(["Location", "paymentMethod"], as_index=False)["Sales"].sum(),
                                   x="Location", y="Sales", color="paymentMethod", color_discrete_map=PAY_MAP,
                                   title="Payment methods by location"),
                            width="stretch")
            st.plotly_chart(px.bar(ptx.groupby(["Date", "paymentMethod"], as_index=False)["Sales"].sum(),
                                   x="Date", y="Sales", color="paymentMethod", color_discrete_map=PAY_MAP,
                                   title="Daily sales by payment method"),
                            width="stretch")

            st.markdown("**Sales by location and payment method**")
            ps = ptx.pivot_table(index="Location", columns="paymentMethod", values="Sales", aggfunc="sum", fill_value=0)
            ps["All methods"] = ps.sum(axis=1)
            ps = ps.reset_index()
            ps.columns.name = None
            st.dataframe(fmt_table(with_total(ps, "Location"), col_tints={m: light(pay_color(m)) for m in ps.columns}),
                         width="stretch", hide_index=True)

            st.markdown("**Tax by location and payment method**")
            pt = ptx.pivot_table(index="Location", columns="paymentMethod", values="Tax", aggfunc="sum", fill_value=0)
            pt["All methods"] = pt.sum(axis=1)
            pt = pt.reset_index()
            pt.columns.name = None
            st.dataframe(fmt_table(with_total(pt, "Location"), col_tints={m: light(pay_color(m)) for m in pt.columns}),
                         width="stretch", hide_index=True)

            st.markdown("**Total tax per month and location**")
            tm = tx[tx["Location"].isin(p_locs)].pivot_table(index="Month", columns="Location", values="Tax",
                                                             aggfunc="sum", fill_value=0)
            tm["All locations"] = tm.sum(axis=1)
            tm = tm.sort_index(ascending=False).reset_index()
            tm.columns.name = None
            st.dataframe(fmt_table(with_total(tm, "Month")), width="stretch", hide_index=True)

            pm = pay.reset_index().rename(columns={"Sales": "TotalSales", "Tax": "Total_tax"})
            pm["SharePct"] = [pct(a, p_sales) for a in pm["TotalSales"]]
            st.markdown("**Summary by payment method**")
            st.dataframe(fmt_table(with_total(pm, "paymentMethod", lambda r: r.update(SharePct=100.0)),
                                   row_tints={m: light(pay_color(m)) for m in pm["paymentMethod"]}, row_key="paymentMethod"),
                         width="stretch", hide_index=True)
            st.download_button("Download payment tables (Excel)",
                               to_excel({"By method": pm, "Sales by location": ps, "Tax by location": pt, "Tax by month": tm}),
                               file_name="pesco_payment_methods.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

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

        gt_df = with_total(ranked, "Product Name", _fix_p).tail(1)
        st.markdown(f"**Top {nn} products** (GRAND TOTAL = all products in the selection)")
        st.dataframe(fmt_table(pd.concat([top, gt_df[top.columns]], ignore_index=True)), width="stretch", hide_index=True)
        with st.expander(f"Bottom {nn} products"):
            st.dataframe(fmt_table(ranked.tail(nn).iloc[::-1]), width="stretch", hide_index=True)

# ═════════════════════════ Month comparison ═════════════════════════
with tabs["🗓️ Month comparison"]:
    base = flt(sales, "All months", loc_sel, prod_q)
    mon = base.groupby(["Month", "Location"], as_index=False).agg(
        TotalSales=("TotalSales", "sum"), TotalCost=("TotalCost", "sum"), TotalMargin=("Margin", "sum"), TotalQty=("Qty", "sum"))
    opts = ["TotalSales", "TotalCost", "TotalMargin", "TotalQty"]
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
        sf = stock[stock["Location"].isin(loc_sel)]
        if prod_q:
            sf = sf[sf["Product Name"].str.contains(prod_q, case=False, na=False)]
        if sf.empty:
            st.info("No stock rows for these filters.")
        else:
            rd = sf.groupby("Location")["ReportDate"].max()
            st.caption("Stock report date: " + " · ".join(f"{l} {d:%d %b %Y}" if pd.notna(d) else f"{l} (date unknown)"
                                                        for l, d in rd.items())
                       + ". Every figure is the sum of the product rows; the report's own 'Total:' row is not added again.")

            def loc_summary(df):
                g = df.groupby("Location")
                out = pd.DataFrame({
                    "Unique Products": g["Product Name"].nunique(),
                    "In Stock (>0)": g["CurrentStock"].apply(lambda x: int((x > 0).sum())),
                    "Zero Stock": g["CurrentStock"].apply(lambda x: int((x == 0).sum())),
                    "Negative Stock": g["CurrentStock"].apply(lambda x: int((x < 0).sum())),
                    "CurrentStock": g["CurrentStock"].sum(), "CurrentVolume": g["CurrentVolume"].sum(),
                    "TotalStock": g["TotalStock"].sum(), "TotalCost": g["TotalCost"].sum(),
                    "TotalValue": g["TotalValue"].sum(), "Margin": g["Margin"].sum()}).reset_index()
                ng = df[df["CurrentStock"] < 0].groupby("Location")
                out["Negative Stock Margin"] = out["Location"].map(ng["Margin"].sum()).fillna(0)
                out["Negative Stock Value"] = out["Location"].map(ng["TotalValue"].sum()).fillna(0)
                out["MarginPct"] = [pct(m_, v_) for m_, v_ in zip(out["Margin"], out["TotalValue"])]
                order = ["Location", "Unique Products", "In Stock (>0)", "Zero Stock", "Negative Stock", "CurrentStock",
                         "CurrentVolume", "TotalStock", "TotalCost", "TotalValue", "Margin", "MarginPct",
                         "Negative Stock Margin", "Negative Stock Value"]
                return out[order]

            summ = loc_summary(sf)
            s_cost, s_val, s_margin = sf["TotalCost"].sum(), sf["TotalValue"].sum(), sf["Margin"].sum()

            st.markdown('<div class="kpi-head">Stock value by location (TotalValue)</div>', unsafe_allow_html=True)
            lc = st.columns(max(len(summ), 1))
            for i, r in summ.reset_index(drop=True).iterrows():
                card(lc[i % len(lc)], r["Location"], f"{r['TotalValue']:,.0f}",
                     f"{r['Unique Products']:,.0f} unique · {r['Zero Stock']:,.0f} zero · {r['Negative Stock']:,.0f} negative",
                     LOCATION_COLORS.get(r["Location"], "#6c757d"))

            st.markdown('<div class="kpi-head">All selected locations</div>', unsafe_allow_html=True)
            k = st.columns(4)
            card(k[0], "Stock Value (TotalValue)", f"{s_val:,.0f}", "At sale price", "#1f77b4")
            card(k[1], "Stock Cost (TotalCost)", f"{s_cost:,.0f}", "At cost price", "#e8590c")
            card(k[2], "Stock Margin", f"{s_margin:,.0f}", f"{pct(s_margin, s_val):.1f}% of stock value", "#2ca02c")
            card(k[3], "Unique Products", f"{sf['Product Name'].nunique():,}", "Different product names", "#7b4fbf")
            k2 = st.columns(4)
            card(k2[0], "In Stock (CurrentStock > 0)", f"{(sf['CurrentStock'] > 0).sum():,}", "products", "#17a2b8")
            card(k2[1], "Zero Stock (CurrentStock = 0)", f"{(sf['CurrentStock'] == 0).sum():,}", "products", "#6c757d")
            negm = sf[sf["CurrentStock"] < 0]
            card(k2[2], "Negative Stock (CurrentStock < 0)", f"{len(negm):,}", f"margin {negm['Margin'].sum():,.0f} · value {negm['TotalValue'].sum():,.0f}", "#c0392b")
            card(k2[3], "Current Stock Units", f"{sf['CurrentStock'].sum():,.0f}", f"Volume {sf['CurrentVolume'].sum():,.0f} · TotalStock {sf['TotalStock'].sum():,.0f}", "#34495e")
            k3 = st.columns(4)
            card(k3[0], "In stock, no sale price", f"{((sf['CurrentStock'] > 0) & (sf['SalePrice'] <= 0)).sum():,}", "SalePrice is 0 or blank", "#d4a017")
            card(k3[1], "In stock, no cost price", f"{((sf['CurrentStock'] > 0) & (sf['CostPrice'] <= 0)).sum():,}", "CostPrice is 0 or blank", "#d4a017")
            card(k3[2], "Below-cost items", f"{(sf['Margin'] < 0).sum():,}", "Margin < 0", "#c0392b")
            card(k3[3], "Top 10 share of value", f"{pct(sf.nlargest(10, 'TotalValue')['TotalValue'].sum(), s_val):.1f}%", "Ten highest TotalValue products", "#8b5cf6")

            st.markdown("**Summary by location**")
            st.plotly_chart(px.bar(summ, x="Location", y=["TotalCost", "TotalValue"], barmode="group"), width="stretch")
            summ_tot = with_total(summ, "Location", lambda r: r.update(MarginPct=pct(r["Margin"], r["TotalValue"])))
            st.dataframe(fmt_table(summ_tot), width="stretch", hide_index=True)

            # validation against each report's own "Total:" row
            chk = summ[["Location", "TotalCost", "TotalValue"]].rename(columns={"TotalCost": "Cost (sum of products)", "TotalValue": "Value (sum of products)"})
            fo = stock_footer.rename(columns={"ReportCost": "Cost (report Total row)", "ReportValue": "Value (report Total row)"})
            chk = chk.merge(fo, on="Location", how="left")
            chk["Cost difference"] = chk["Cost (sum of products)"] - chk["Cost (report Total row)"]
            chk["Value difference"] = chk["Value (sum of products)"] - chk["Value (report Total row)"]
            chk = chk[["Location", "Value (sum of products)", "Value (report Total row)", "Value difference",
                       "Cost (sum of products)", "Cost (report Total row)", "Cost difference"]]
            st.markdown("**Check: product sums vs the report's own Total row** (differences should be 0)")
            st.dataframe(fmt_table(with_total(chk, "Location")), width="stretch", hide_index=True)
            st.caption("Note: adding up the whole TotalValue column of a stock file in Excel counts the 'Total:' row a second time "
                       "and doubles the figure. Use the product rows only.")

            def cat_summary(df):
                c_ = df.groupby("CategoryName").agg(Products=("Product Name", "count"), TotalCost=("TotalCost", "sum"),
                                                   TotalValue=("TotalValue", "sum"), Margin=("Margin", "sum")).reset_index()
                c_["MarginPct"] = [pct(m_, v_) for m_, v_ in zip(c_["Margin"], c_["TotalValue"])]
                c_ = c_.sort_values("TotalValue", ascending=False)
                return with_total(c_, "CategoryName", lambda r: r.update(MarginPct=pct(r["Margin"], r["TotalValue"])))

            st.markdown("**By category** (ranked by TotalValue)")
            cats = cat_summary(sf)
            st.dataframe(fmt_table(cats), width="stretch", hide_index=True)

            cols_ = (["Location"] if len(loc_sel) > 1 else []) + ["Product Name", "CategoryName", "CurrentStock", "CurrentVolume",
                                                                  "TotalStock", "CostPrice", "SalePrice", "TotalCost", "TotalValue", "Margin"]
            st.markdown("**Top 30 products by TotalValue**")
            st.dataframe(fmt_table(sf.sort_values("TotalValue", ascending=False).head(30)[cols_]),
                         width="stretch", hide_index=True)
            neg = sf[sf["CurrentStock"] < 0].sort_values("CurrentStock")
            zero = sf[sf["CurrentStock"] == 0]
            with st.expander(f"Negative stock: {len(neg):,} products (usually unrecorded deliveries or transfers)"):
                st.dataframe(fmt_table(neg[cols_]) if not neg.empty else pd.DataFrame({"": ["None"]}),
                             width="stretch", hide_index=True)
            with st.expander(f"Zero stock: {len(zero):,} products"):
                st.dataframe(fmt_table(zero[cols_]) if not zero.empty else pd.DataFrame({"": ["None"]}),
                             width="stretch", hide_index=True)
            st.download_button("Download stock tables (Excel)",
                               to_excel({"By location": summ_tot, "Check vs report total": chk, "By category": cats,
                                         "All products": sf[cols_], "Negative stock": neg[cols_], "Zero stock": zero[cols_]}),
                               file_name="pesco_stock.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ═════════════════════════ Export ═════════════════════════
with tabs["⬇️ Export"]:
    st.write("Downloads reflect the filters selected in the sidebar.")
    sheets = {"Locations": loc_tbl, "Products": prod_tbl.sort_values("total_Best_Performances", ascending=False)}
    st.download_button("Report tables (Excel)", to_excel(sheets), file_name="pesco_report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("Product sales rows (CSV)", s.drop(columns="Month").to_csv(index=False).encode(),
                       file_name="pesco_product_sales_filtered.csv", mime="text/csv")
