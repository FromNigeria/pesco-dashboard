"""
Builds the small data files used by the dashboard (app.py).

Run on the PESCO PC whenever new daily files are added:
    python build_pesco_sales.py

Creates (inside the 'data' folder next to this script):
    pesco_sales.csv   - one row per product per day per location
    pesco_orders.csv  - orders + tax per day per location (from the Tax Excel files)
    pesco_stock.csv   - latest stock snapshot per location (optional)
Then upload the 'data' folder to your PRIVATE GitHub repo.
"""
from pathlib import Path
import pandas as pd

# ---------------- SETTINGS ----------------
BASE_DIR = Path("C:/Users/Administrator/Desktop/PESCO MART Daily by Location")
STOCK_DIR = Path("C:/Users/Administrator/Desktop/Current stock")
OUT_DIR = Path(__file__).parent / "data"

LOCATION_FIX = {"alakia": "Alakia", "elebu": "Elebu", "olodo": "Olodo", "oldo": "Olodo"}
SKIP_WORDS = ("Combined", "Summary", "Performance", "week", "Report")


def clean_location(name: str) -> str:
    name = str(name).strip()
    return LOCATION_FIX.get(name.lower(), name.title())


def clean_names(s: pd.Series) -> pd.Series:
    return s.astype(str).str.replace(r"\s+", " ", regex=True).str.strip().str.title()


# ---------------- 1. DAILY PRODUCT SALES ----------------
frames = []
for folder in sorted(BASE_DIR.iterdir()):
    if not folder.is_dir():
        continue
    loc = clean_location(folder.name)
    for f in folder.glob("*.csv"):
        if any(w in f.name for w in SKIP_WORDS):
            continue
        date = pd.to_datetime(f.stem, errors="coerce")
        if pd.isna(date):
            continue  # not a daily file
        df = pd.read_csv(f)
        df = df.rename(columns={"Name": "Product Name", "TotCost": "TotalCost", "Value": "TotalSales"})
        df["Location"], df["Date"] = loc, date
        frames.append(df)

if not frames:
    raise SystemExit(f"No daily CSV files found under {BASE_DIR}")

data = pd.concat(frames, ignore_index=True)
# drop footer rows such as "Total:"
mask = data.apply(lambda c: c.astype(str).str.contains("Total", case=False, na=False)).any(axis=1)
data = data[~mask].copy()

if "ProductID" not in data.columns:
    data["ProductID"] = ""
data["ProductID"] = data["ProductID"].astype(str).str.split(".").str[0]
data["Product Name"] = clean_names(data["Product Name"])
for c in ["Qty", "TotalSales", "TotalCost", "Margin"]:
    data[c] = pd.to_numeric(data[c], errors="coerce").fillna(0)

cols = ["Date", "Location", "ProductID", "Product Name", "Qty", "TotalSales", "TotalCost", "Margin"]
data = data[cols].sort_values(["Date", "Location", "Product Name"])

OUT_DIR.mkdir(parents=True, exist_ok=True)
data.to_csv(OUT_DIR / "pesco_sales.csv", index=False)
print(f"pesco_sales.csv : {len(data):,} rows, {data['Date'].min():%Y-%m-%d} to {data['Date'].max():%Y-%m-%d}")

# ---------------- 2. ORDERS + TAX (from the monthly Tax Excel files) ----------------
orders = []
for f in sorted(BASE_DIR.glob("*_All_locations_by_Tax.xlsx")):
    try:
        try:
            t = pd.read_excel(f, sheet_name="Transaction Report")
        except ValueError:
            t = pd.read_excel(f)
        t["date"] = pd.to_datetime(t["date"], errors="coerce")
        t = t.dropna(subset=["date"])
        t["Location"] = t["location"].map(clean_location)
        t["tax"] = pd.to_numeric(t["tax"], errors="coerce").fillna(0)
        g = t.groupby([t["date"].dt.normalize(), "Location"]).agg(
            Orders=("transactionId", "count"), Tax=("tax", "sum")).reset_index()
        g = g.rename(columns={"date": "Date"})
        orders.append(g)
    except Exception as e:
        print(f"  skipped {f.name}: {e}")

if orders:
    o = pd.concat(orders, ignore_index=True)
    o = o.groupby(["Date", "Location"], as_index=False).sum()
    o.to_csv(OUT_DIR / "pesco_orders.csv", index=False)
    print(f"pesco_orders.csv: {len(o):,} rows")
else:
    print("pesco_orders.csv: no tax files found (orders/tax will be hidden)")

# ---------------- 3. STOCK (optional: newest CSV in each location folder) ----------------
stock = []
if STOCK_DIR.exists():
    for folder in sorted(STOCK_DIR.iterdir()):
        files = sorted(folder.glob("*.csv"), key=lambda p: p.stat().st_mtime) if folder.is_dir() else []
        files = [f for f in files if not any(w in f.name for w in ("Combined", "Final"))]
        if not files:
            continue
        s = pd.read_csv(files[-1]).rename(columns={"Name": "Product Name"})
        s = s[~s["Product Name"].astype(str).str.contains("TOTAL:", case=False, na=False)].copy()
        s["Location"] = clean_location(folder.name)
        s["Product Name"] = clean_names(s["Product Name"])
        keep = ["Location", "Product Name", "CurrentStock", "CostPrice", "SalePrice", "TotalCost", "TotalValue", "Margin"]
        s = s[[c for c in keep if c in s.columns]]
        for c in s.columns[2:]:
            s[c] = pd.to_numeric(s[c], errors="coerce").fillna(0)
        stock.append(s)
if stock:
    pd.concat(stock, ignore_index=True).to_csv(OUT_DIR / "pesco_stock.csv", index=False)
    print("pesco_stock.csv : saved")
else:
    print("pesco_stock.csv : no stock files found (Stock tab will be hidden)")
