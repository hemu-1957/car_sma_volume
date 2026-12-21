"""
NYSE / NASDAQ Combined Stock Scanner
==========================================
CAR Signal → SMA Filter → Volume Filter — all in ONE script

Supports:
  - Indian NSE stocks (adds .NS automatically)
  - USA stocks (NYSE / NASDAQ — no suffix needed)
  - Set MARKET = "NSE" or "USA" below

Logic:
  Step 1: CAR Signal  — 52W high → cumulative avg → last 10 strictly increasing
  Step 2: SMA Filter  — Price > SMA50, SMA100, SMA200; within 10% of SMA200
  Step 3: Volume      — Today's volume >= 20-day average volume

Input:  stocks.txt  (one symbol per line, no suffix needed)
Output: NSE_Scanner_Report.xlsx  (5 sheets, colour formatted)
        Google Sheets (ditto to Excel — same colours, fonts, sheets)

Install:
  pip install yfinance pandas openpyxl gspread gspread-formatting google-auth
"""

import yfinance as yf
import pandas as pd
import numpy as np
import os, time, warnings, tempfile, json
from datetime import date, timedelta

warnings.filterwarnings("ignore")

# ── Fix yfinance SQLite cache ─────────────────────────────────────────────────
_cache_dir = tempfile.mkdtemp(prefix="yf_cache_")
try:
    yf.set_tz_cache_location(_cache_dir)
except Exception:
    pass

# ══════════════════════════════════════════════════════════════════════════════
#  ★  CONFIG — Edit these to match your setup  ★
# ══════════════════════════════════════════════════════════════════════════════



#================FOR INDIA MARKET =======================
"""
MARKET        = "NSE"    # "NSE" for India  |  "USA" for NYSE/NASDAQ
STOCKS_FILE   = "stocks.txt"
OUTPUT_FILE   = "NSE_Scanner_Report.xlsx"
"""
#===================================== for usa ==========================
MARKET        = "USA"    # "NSE" for India  |  "USA" for NYSE/NASDAQ
STOCKS_FILE   = "nasdaq100.txt"
#STOCKS_FILE   = "sp500.txt"
OUTPUT_FILE   = "USA_Scanner_Report.xlsx"
#==========================================================================

DELAY         = 0.8      # seconds between stocks (raise to 1.2 if throttled)
MAX_RETRIES   = 3
SMA_MAX_ABOVE = 1.10     # price must be <= SMA200 x 1.10 (10% above)

# Google Sheets (leave blank to skip — or set via GitHub Secrets)
SPREADSHEET_ID = "1_nK612rE_HZMv3W2H5W12l-dDAnGMRMfb3HX892iQbM"
GOOGLE_CREDS   = "google_credentials.json"
# ══════════════════════════════════════════════════════════════════════════════

# ── Colour Palette ────────────────────────────────────────────────────────────
NAVY      = "1B2A4A"
TEAL      = "0D7377"
DGREEN    = "1A6B3C"
DRED      = "C62828"
MID_BLUE  = "2E75B6"
PURPLE    = "4A0E8F"
WHITE     = "FFFFFF"
LGREY     = "F5F5F5"
LGREEN    = "C8F5D8"
LRED      = "FDDEDE"
LYELLOW   = "FFF9C4"
GOLD_BG   = "FFEB9C"
STAR_BG   = "C6EFCE"
CAR_BG    = "F2F9EE"

TODAY = date.today()


# ─────────────────────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def load_stocks():
    if os.path.exists(STOCKS_FILE):
        with open(STOCKS_FILE) as f:
            stocks = [l.strip().upper() for l in f if l.strip()]
        print(f"Loaded {len(stocks)} stocks from {STOCKS_FILE}  [Market: {MARKET}]")
        return stocks
    demo = (["RELIANCE","TCS","INFY","HDFCBANK","ICICIBANK"]
            if MARKET == "NSE"
            else ["AAPL","MSFT","GOOGL","TSLA","NVDA"])
    print(f"'{STOCKS_FILE}' not found — using {len(demo)} demo stocks.")
    return demo


def get_ticker(symbol):
    """Return correct ticker string for yfinance based on MARKET setting."""
    s = symbol.upper()
    # Already has suffix — use as-is
    if "." in s:
        return s
    if MARKET == "NSE":
        return s + ".NS"
    else:
        return s   # USA stocks need no suffix


def fetch_history(symbol, days=420):
    ticker = get_ticker(symbol)
    end    = TODAY
    start  = end - timedelta(days=days)
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            data = yf.Ticker(ticker).history(
                start=str(start), end=str(end + timedelta(days=1)),
                auto_adjust=True, actions=False)
            if data is None or data.empty:
                return None
            if isinstance(data.columns, pd.MultiIndex):
                data.columns = data.columns.get_level_values(0)
            return data
        except Exception:
            if attempt < MAX_RETRIES:
                time.sleep(3)
    return None


# ─────────────────────────────────────────────────────────────────────────────
#  STEP 1: CAR SIGNAL
# ─────────────────────────────────────────────────────────────────────────────

def get_52w_high_date(hist):
    idx = hist["Close"].idxmax()
    return idx.date() if idx is not None else None


def cumulative_averages(series):
    values = series.dropna().tolist()
    avgs, total = [], 0.0
    for i, v in enumerate(values, 1):
        total += v
        avgs.append(total / i)
    return avgs


def is_strictly_increasing(seq):
    return all(seq[i] < seq[i + 1] for i in range(len(seq) - 1))


def check_car(hist):
    high_date = get_52w_high_date(hist)
    if high_date is None:
        return False, None, None
    closes = hist.loc[hist.index.date >= high_date, "Close"]
    if len(closes) < 10:
        return False, high_date, None
    cum = cumulative_averages(closes)
    if len(cum) < 10:
        return False, high_date, None
    last10 = cum[-10:]
    return (is_strictly_increasing(last10), high_date,
            last10 if is_strictly_increasing(last10) else None)


# ─────────────────────────────────────────────────────────────────────────────
#  STEP 2: SMA FILTER
# ─────────────────────────────────────────────────────────────────────────────

def check_sma(hist):
    closes = hist["Close"].dropna()
    if len(closes) < 50:
        return None
    curr   = round(float(closes.iloc[-1]), 2)
    sma50  = round(float(closes.tail(50).mean()),  2) if len(closes) >= 50  else None
    sma100 = round(float(closes.tail(100).mean()), 2) if len(closes) >= 100 else None
    sma200 = round(float(closes.tail(200).mean()), 2) if len(closes) >= 200 else None

    def pct(p, s): return round((p - s) / s * 100, 2) if s and s > 0 else None

    above50  = sma50  is not None and curr > sma50
    above100 = sma100 is not None and curr > sma100
    above200 = sma200 is not None and curr > sma200
    within10 = sma200 is not None and curr <= sma200 * SMA_MAX_ABOVE
    sweet    = above50 and above100 and above200 and within10

    diff200 = pct(curr, sma200)
    if sweet:
        grade = "STRONG" if (diff200 is not None and diff200 <= 5) else "GOOD"
    elif above200 and not within10: grade = "OVERBOUGHT"
    elif above100:                  grade = "BELOW 200 SMA"
    elif above50:                   grade = "BELOW 100 SMA"
    else:                           grade = "BELOW ALL SMAs"

    return {
        "Current Price":    curr,
        "SMA 50":           sma50,
        "SMA 100":          sma100,
        "SMA 200":          sma200,
        "% vs SMA 50":      pct(curr, sma50),
        "% vs SMA 100":     pct(curr, sma100),
        "% vs SMA 200":     diff200,
        "Above 50 SMA":     "YES" if above50  else "NO",
        "Above 100 SMA":    "YES" if above100 else "NO",
        "Above 200 SMA":    "YES" if above200 else "NO",
        "Within 10% SMA200":"YES" if (within10 and above200) else "NO",
        "SMA Pass":         "YES" if sweet else "NO",
        "SMA Grade":        grade,
    }


# ─────────────────────────────────────────────────────────────────────────────
#  STEP 3: VOLUME FILTER
# ─────────────────────────────────────────────────────────────────────────────

def check_volume(hist):
    if "Volume" not in hist.columns:
        return {"Volume Today": None, "Avg Volume 20D": None,
                "Volume Ratio": None, "Volume Pass": "NO",
                "Volume Grade": "NO DATA"}
    volume = hist["Volume"].dropna()
    if len(volume) < 5:
        return {"Volume Today": None, "Avg Volume 20D": None,
                "Volume Ratio": None, "Volume Pass": "NO",
                "Volume Grade": "NO DATA"}
    today_vol = int(volume.iloc[-1])
    avg20     = int(volume.tail(20).mean()) if len(volume) >= 20 else int(volume.mean())
    ratio     = round(today_vol / avg20, 2) if avg20 > 0 else 0.0
    vol_pass  = ratio >= 1.0
    if ratio >= 2.0:   grade = "STRONG SURGE (2x+)"
    elif ratio >= 1.5: grade = "GOOD SURGE (1.5x)"
    elif ratio >= 1.0: grade = "ABOVE AVERAGE"
    elif ratio >= 0.7: grade = "BELOW AVERAGE"
    else:              grade = "VERY LOW"
    return {"Volume Today": today_vol, "Avg Volume 20D": avg20,
            "Volume Ratio": ratio, "Volume Pass": "YES" if vol_pass else "NO",
            "Volume Grade": grade}


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN SCANNER
# ─────────────────────────────────────────────────────────────────────────────

def scan_all(stocks):
    results = []
    total   = len(stocks)
    print(f"\n{'='*65}")
    print(f"  NSE/USA COMBINED SCANNER  |  {TODAY}  |  {total} stocks")
    print(f"{'='*65}")
    print(f"  Step 1: CAR Signal → Step 2: SMA Filter → Step 3: Volume")
    print(f"{'='*65}\n")

    for i, symbol in enumerate(stocks, 1):
        print(f"  [{i:>3}/{total}] {symbol:<16}", end="", flush=True)
        hist = fetch_history(symbol)
        if hist is None or hist.empty or len(hist) < 11:
            print("SKIP — no data"); time.sleep(DELAY); continue

        car_pass, high_date, last10 = check_car(hist)
        if not car_pass:
            print("✗ CAR"); time.sleep(DELAY); continue

        sma = check_sma(hist)
        if sma is None:
            print("✓ CAR  |  ✗ SMA (no data)"); time.sleep(DELAY); continue

        vol      = check_volume(hist)
        sma_pass = sma["SMA Pass"] == "YES"
        vol_pass = vol["Volume Pass"] == "YES"
        all_pass = sma_pass and vol_pass

        print(f"✓ CAR  |  {'✓' if sma_pass else '✗'} SMA  |  "
              f"{'✓' if vol_pass else '✗'} VOL"
              + ("  → BUY SIGNAL" if all_pass else ""))

        if all_pass:
            signal = ("STRONG BUY"
                      if sma["SMA Grade"] == "STRONG" and vol["Volume Ratio"] >= 1.5
                      else "BUY")
        else:
            signal = "WATCH"

        record = {
            "Symbol":            symbol,
            "Signal Date":       str(TODAY),
            "52W High Date":     str(high_date),
            "Signal":            signal,
            "Current Price":     sma["Current Price"],
            "SMA 50":            sma["SMA 50"],
            "SMA 100":           sma["SMA 100"],
            "SMA 200":           sma["SMA 200"],
            "% vs SMA 50":       sma["% vs SMA 50"],
            "% vs SMA 100":      sma["% vs SMA 100"],
            "% vs SMA 200":      sma["% vs SMA 200"],
            "Above 50 SMA":      sma["Above 50 SMA"],
            "Above 100 SMA":     sma["Above 100 SMA"],
            "Above 200 SMA":     sma["Above 200 SMA"],
            "Within 10% SMA200": sma["Within 10% SMA200"],
            "SMA Pass":          sma["SMA Pass"],
            "SMA Grade":         sma["SMA Grade"],
            "Volume Today":      vol["Volume Today"],
            "Avg Volume 20D":    vol["Avg Volume 20D"],
            "Volume Ratio":      vol["Volume Ratio"],
            "Volume Pass":       vol["Volume Pass"],
            "Volume Grade":      vol["Volume Grade"],
            "CAR Day 1":  round(last10[0], 2),
            "CAR Day 2":  round(last10[1], 2),
            "CAR Day 3":  round(last10[2], 2),
            "CAR Day 4":  round(last10[3], 2),
            "CAR Day 5":  round(last10[4], 2),
            "CAR Day 6":  round(last10[5], 2),
            "CAR Day 7":  round(last10[6], 2),
            "CAR Day 8":  round(last10[7], 2),
            "CAR Day 9":  round(last10[8], 2),
            "CAR Day 10": round(last10[9], 2),
        }
        results.append(record)
        time.sleep(DELAY)

    return pd.DataFrame(results) if results else pd.DataFrame()


# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def mf(h):   return PatternFill("solid", fgColor=h)
def mfont(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, size=size, name="Arial")
def mborder():
    t = Side(style="thin", color="CCCCCC")
    return Border(left=t, right=t, top=t, bottom=t)
def mctr(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def mlft(): return Alignment(horizontal="left",   vertical="center", wrap_text=True)

COL_WIDTHS = {
    "Symbol": 14, "Signal Date": 12, "52W High Date": 13, "Signal": 14,
    "Current Price": 13, "SMA 50": 10, "SMA 100": 10, "SMA 200": 11,
    "% vs SMA 50": 11, "% vs SMA 100": 12, "% vs SMA 200": 12,
    "Above 50 SMA": 11, "Above 100 SMA": 12, "Above 200 SMA": 12,
    "Within 10% SMA200": 14, "SMA Pass": 9, "SMA Grade": 26,
    "Volume Today": 14, "Avg Volume 20D": 15, "Volume Ratio": 12,
    "Volume Pass": 10, "Volume Grade": 22, "Rank": 6,
}


def style_cell(cell, col_name, val, row_bg=WHITE):
    """Apply colour styling based on column name and value."""
    v = str(val) if val is not None else ""

    if col_name == "Signal":
        if v == "STRONG BUY":
            cell.fill = mf(DGREEN); cell.font = mfont(bold=True, color=WHITE, size=10)
        elif v == "BUY":
            cell.fill = mf(LGREEN); cell.font = mfont(bold=True, color=DGREEN, size=10)
        elif v == "WATCH":
            cell.fill = mf(LYELLOW); cell.font = mfont(bold=True, color="7F6000", size=10)
        else:
            cell.fill = mf(LGREY); cell.font = mfont(color="757575", size=10)

    elif col_name == "SMA Grade":
        if "STRONG" in v:
            cell.fill = mf(STAR_BG); cell.font = mfont(bold=True, color=DGREEN, size=10)
        elif "GOOD" in v:
            cell.fill = mf(GOLD_BG); cell.font = mfont(bold=True, color="7F6000", size=10)
        elif "OVERBOUGHT" in v:
            cell.fill = mf("FCE4D6"); cell.font = mfont(color="833C00", size=10)
        else:
            cell.fill = mf(LRED); cell.font = mfont(color=DRED, size=10)

    elif col_name in ("SMA Pass", "Volume Pass"):
        if v == "YES":
            cell.fill = mf(LGREEN); cell.font = mfont(bold=True, color=DGREEN, size=10)
        else:
            cell.fill = mf(LRED); cell.font = mfont(color=DRED, size=10)

    elif col_name in ("Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200"):
        if v == "YES":
            cell.fill = mf(LGREEN); cell.font = mfont(color=DGREEN, size=10)
        else:
            cell.fill = mf(LRED); cell.font = mfont(color=DRED, size=10)

    elif col_name == "% vs SMA 200":
        try:
            n = float(val)
            bg = (STAR_BG if 0 < n <= 5 else
                  GOLD_BG if 0 < n <= 10 else
                  "FCE4D6" if n > 10 else LRED)
            cell.fill = mf(bg)
            cell.font = mfont(bold=True, color=DGREEN if n > 0 else DRED, size=10)
        except: cell.fill = mf(row_bg); cell.font = mfont(size=10)

    elif col_name == "Volume Grade":
        if "STRONG" in v:
            cell.fill = mf(STAR_BG); cell.font = mfont(bold=True, color=DGREEN, size=10)
        elif "GOOD" in v:
            cell.fill = mf(GOLD_BG); cell.font = mfont(color="7F6000", size=10)
        elif "ABOVE" in v:
            cell.fill = mf(LGREEN); cell.font = mfont(color=DGREEN, size=10)
        else:
            cell.fill = mf(LRED); cell.font = mfont(color=DRED, size=10)

    elif col_name == "Volume Ratio":
        try:
            n = float(val)
            bg = (STAR_BG if n >= 2 else GOLD_BG if n >= 1.5 else
                  LGREEN if n >= 1 else LRED)
            cell.fill = mf(bg); cell.font = mfont(bold=(n >= 1.5), size=10)
        except: cell.fill = mf(row_bg); cell.font = mfont(size=10)

    elif col_name == "Current Price":
        cell.fill = mf(row_bg); cell.font = mfont(bold=True, color=NAVY, size=10)

    elif col_name in ("SMA 50","SMA 100","SMA 200"):
        cell.fill = mf(row_bg); cell.font = mfont(color=MID_BLUE, size=10)

    elif col_name == "Symbol":
        cell.fill = mf(row_bg); cell.font = mfont(bold=True, color=NAVY, size=10)
        cell.alignment = mlft(); return  # skip default alignment below

    elif col_name == "Rank":
        try:
            n = int(float(val))
            cell.fill = mf(STAR_BG if n <= 3 else GOLD_BG if n <= 10 else row_bg)
            cell.font = mfont(bold=(n <= 10), color=DGREEN, size=10)
        except: cell.fill = mf(row_bg); cell.font = mfont(size=10)

    elif col_name.startswith("CAR Day"):
        cell.fill = mf(CAR_BG); cell.font = mfont(size=10)

    else:
        cell.fill = mf(row_bg); cell.font = mfont(size=10)

    cell.alignment = mctr()
    cell.border    = mborder()


def write_excel_sheet(ws, df, cols, hdr_bg=NAVY, title_text=""):
    n = len(cols)
    # Title row
    ws.merge_cells(f"A1:{get_column_letter(n)}1")
    ws["A1"].value     = title_text
    ws["A1"].fill      = mf(hdr_bg)
    ws["A1"].font      = Font(bold=True, color=WHITE, size=13, name="Arial")
    ws["A1"].alignment = mctr()
    ws.row_dimensions[1].height = 40

    # Header row
    for ci, cn in enumerate(cols, 1):
        cell = ws.cell(2, ci, value=cn)
        cell.fill = mf(hdr_bg); cell.font = mfont(bold=True, color=WHITE, size=10)
        cell.alignment = mctr(); cell.border = mborder()
    ws.row_dimensions[2].height = 30

    # Data rows
    for ri, (_, row) in enumerate(df[cols].iterrows(), 3):
        ws.row_dimensions[ri].height = 20
        row_bg = LGREY if ri % 2 == 0 else WHITE
        for ci, cn in enumerate(cols, 1):
            val  = row.get(cn, None)
            cell = ws.cell(ri, ci, value=val)
            cell.border = mborder()
            style_cell(cell, cn, val, row_bg)

    ws.freeze_panes = "A3"
    for ci, cn in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(ci)].width = COL_WIDTHS.get(cn, 11)


def build_excel(df):
    wb  = Workbook()
    buy = df[df["Signal"].isin(["STRONG BUY","BUY"])].copy()
    wch = df[df["Signal"] == "WATCH"].copy()

    if not buy.empty:
        buy = buy.sort_values(
            by=["SMA Grade","Volume Ratio"],
            key=lambda x: x.map({"STRONG":0,"GOOD":1}).fillna(2) if x.name == "SMA Grade" else -x,
        )
        buy.insert(0, "Rank", range(1, len(buy)+1))

    # Column definitions
    buy_cols = [c for c in [
        "Rank","Symbol","Signal","Current Price",
        "SMA 50","SMA 100","SMA 200","% vs SMA 200",
        "Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200",
        "SMA Pass","SMA Grade",
        "Volume Today","Avg Volume 20D","Volume Ratio","Volume Pass","Volume Grade",
        "Signal Date","52W High Date",
    ] if c in (buy.columns if not buy.empty else df.columns)]

    all_cols = [c for c in [
        "Symbol","Signal","Current Price",
        "SMA 50","SMA 100","SMA 200","% vs SMA 200",
        "Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200",
        "SMA Pass","SMA Grade",
        "Volume Today","Avg Volume 20D","Volume Ratio","Volume Pass","Volume Grade",
        "Signal Date","52W High Date",
        "CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5",
        "CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10",
    ] if c in df.columns]

    # Sheet 1 — BUY Signals
    ws1 = wb.active; ws1.title = "BUY Signals"
    if not buy.empty:
        write_excel_sheet(ws1, buy, buy_cols, hdr_bg=DGREEN,
            title_text=f"BUY SIGNALS  |  CAR + SMA + VOLUME  |  "
                       f"{len(buy)} stocks  |  {TODAY}  |  Market: {MARKET}")
    else:
        ws1["A1"].value = f"No BUY signals today ({TODAY})"

    # Sheet 2 — All CAR Signals
    ws2 = wb.create_sheet("All CAR + SMA + Volume")
    write_excel_sheet(ws2, df, all_cols, hdr_bg=NAVY,
        title_text=f"ALL CAR SIGNALS + SMA + VOLUME  |  "
                   f"Total: {len(df)}  Buy: {len(buy)}  Watch: {len(wch)}  |  {TODAY}")

    # Sheet 3 — Watch List
    ws3 = wb.create_sheet("Watch List")
    if not wch.empty:
        write_excel_sheet(ws3, wch,
            [c for c in all_cols if c in wch.columns], hdr_bg=TEAL,
            title_text=f"WATCH LIST  |  CAR pass but SMA or Volume weak  |  "
                       f"{len(wch)} stocks  |  {TODAY}")
    else:
        ws3["A1"].value = "No Watch stocks today"

    # Sheet 4 — CAR Values
    ws4 = wb.create_sheet("CAR Values")
    car_cols = [c for c in [
        "Symbol","Signal","Current Price","52W High Date",
        "CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5",
        "CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10",
    ] if c in df.columns]
    write_excel_sheet(ws4, df, car_cols, hdr_bg=PURPLE,
        title_text=f"CAR VALUES — Last 10 Cumulative Averages  |  {TODAY}")

    # Sheet 5 — How to Use
    _write_guide_sheet(wb, len(buy), len(wch), len(df))

    wb.save(OUTPUT_FILE)
    print(f"\n  Excel saved: {OUTPUT_FILE}")


def _write_guide_sheet(wb, n_buy, n_watch, n_total):
    ws = wb.create_sheet("How to Use")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 62
    ws.merge_cells("A1:B1")
    ws["A1"].value     = f"HOW TO USE — {'NSE' if MARKET == 'NSE' else 'USA'} Combined Scanner"
    ws["A1"].fill      = mf(NAVY)
    ws["A1"].font      = Font(bold=True, color=WHITE, size=13, name="Arial")
    ws["A1"].alignment = mctr()
    ws.row_dimensions[1].height = 38

    guide = [
        ("HOW IT WORKS",""),
        ("Step 1 — CAR Signal",
         "Find 52W high → cumulative average of closes from that date → "
         "if LAST 10 averages are STRICTLY INCREASING → CAR confirmed"),
        ("Step 2 — SMA Filter",
         "Price > SMA50 AND SMA100 AND SMA200 AND Price ≤ SMA200 × 1.10"),
        ("Step 3 — Volume",
         "Today volume ≥ 20-day average → confirms institutional interest"),
        ("Result",
         "Only stocks passing ALL 3 steps get a BUY / STRONG BUY signal"),
        ("",""),
        ("SIGNAL MEANINGS",""),
        ("STRONG BUY",  "All 3 pass + STRONG SMA zone (0–5%) + Volume ≥ 1.5x — BEST picks"),
        ("BUY",         "All 3 pass — good entry"),
        ("WATCH",       "CAR pass but SMA or Volume weak — monitor, do not buy yet"),
        ("",""),
        ("SMA GRADE",""),
        ("STRONG",      "0%–5% above SMA200 — freshest signal — best entry zone"),
        ("GOOD",        "5%–10% above SMA200 — still ok to enter"),
        ("OVERBOUGHT",  ">10% above SMA200 — wait for pullback"),
        ("BELOW SMAs",  "Price below one or more SMAs — avoid"),
        ("",""),
        ("VOLUME GRADE",""),
        ("STRONG SURGE","Volume 2x+ 20D avg — strong institutional buying"),
        ("GOOD SURGE",  "Volume 1.5x 20D avg — good participation"),
        ("ABOVE AVERAGE","Volume ≥ 20D avg — minimum to pass filter"),
        ("BELOW AVERAGE","Volume weak — wait"),
        ("",""),
        ("MARKET SETTING",""),
        ("MARKET = 'NSE'",  "Scans Indian stocks (adds .NS). Use BSE/NSE symbols."),
        ("MARKET = 'USA'",  "Scans US stocks (NYSE/NASDAQ). Use symbols like AAPL, TSLA."),
        ("stocks.txt",      "One symbol per line, no suffix needed. Edit anytime!"),
        ("",""),
        ("DAILY ROUTINE",""),
        ("Step 1",  "After market close: python combined_scanner.py"),
        ("Step 2",  "Open NSE_Scanner_Report.xlsx → BUY Signals sheet"),
        ("Step 3",  "STRONG BUY stocks are at the top — research before buying"),
        ("Step 4",  "Cross-check with broader market trend"),
        ("IMPORTANT", "Paper trade for 2–3 months before using real money!"),
    ]

    for ri, (lbl, val) in enumerate(guide, 2):
        ws.row_dimensions[ri].height = 24
        is_sec = (val == "")
        for ci, v in enumerate([lbl, val if not is_sec else ""], 1):
            cell = ws.cell(ri, ci)
            cell.value  = v
            cell.border = mborder()
            if is_sec:
                cell.fill      = mf(MID_BLUE)
                cell.font      = Font(bold=True, color=WHITE, name="Arial", size=10)
                cell.alignment = mlft()
            else:
                cell.fill      = mf(LGREY if ri % 2 == 0 else WHITE)
                cell.font      = Font(bold=(ci == 1), name="Arial", size=10,
                                      color=NAVY if ci == 1 else "000000")
                cell.alignment = mlft()


# ─────────────────────────────────────────────────────────────────────────────
#  GOOGLE SHEETS — FULL COLOUR FORMATTING (ditto to Excel)
# ─────────────────────────────────────────────────────────────────────────────

def hex_to_rgb(h):
    """Convert hex colour string to gspread RGB dict (0–1 range)."""
    h = h.lstrip("#")
    r, g, b = int(h[0:2],16), int(h[2:4],16), int(h[4:6],16)
    return {"red": r/255, "green": g/255, "blue": b/255}


def gs_fmt(bg_hex, bold=False, color_hex="000000",
           font_size=10, h_align="CENTER"):
    """Build a gspread CellFormat-compatible dict."""
    return {
        "backgroundColor":    hex_to_rgb(bg_hex),
        "textFormat": {
            "bold":            bold,
            "fontSize":        font_size,
            "fontFamily":      "Arial",
            "foregroundColor": hex_to_rgb(color_hex),
        },
        "horizontalAlignment": h_align,
        "verticalAlignment":   "MIDDLE",
        "wrapStrategy":        "WRAP",
    }


def get_cell_format(col_name, val):
    """Return (bg_hex, bold, fg_hex) for a given column+value."""
    v = str(val) if val is not None else ""

    if col_name == "Signal":
        if v == "STRONG BUY": return DGREEN, True,  WHITE
        if v == "BUY":        return LGREEN, True,  DGREEN
        if v == "WATCH":      return LYELLOW,True,  "7F6000"
        return LGREY, False, "757575"

    if col_name == "SMA Grade":
        if "STRONG" in v:     return STAR_BG, True,  DGREEN
        if "GOOD" in v:       return GOLD_BG, True,  "7F6000"
        if "OVERBOUGHT" in v: return "FCE4D6",False, "833C00"
        return LRED, False, DRED

    if col_name in ("SMA Pass","Volume Pass"):
        return (LGREEN, True, DGREEN) if v == "YES" else (LRED, False, DRED)

    if col_name in ("Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200"):
        return (LGREEN, False, DGREEN) if v == "YES" else (LRED, False, DRED)

    if col_name == "% vs SMA 200":
        try:
            n = float(val)
            bg = (STAR_BG if 0<n<=5 else GOLD_BG if 0<n<=10 else
                  "FCE4D6" if n>10 else LRED)
            return bg, True, (DGREEN if n > 0 else DRED)
        except: return WHITE, False, "000000"

    if col_name == "Volume Grade":
        if "STRONG" in v: return STAR_BG, True,  DGREEN
        if "GOOD"   in v: return GOLD_BG, False, "7F6000"
        if "ABOVE"  in v: return LGREEN,  False, DGREEN
        return LRED, False, DRED

    if col_name == "Volume Ratio":
        try:
            n = float(val)
            bg = STAR_BG if n>=2 else GOLD_BG if n>=1.5 else LGREEN if n>=1 else LRED
            return bg, (n >= 1.5), "000000"
        except: return WHITE, False, "000000"

    if col_name == "Rank":
        try:
            n = int(float(val))
            return (STAR_BG, True, DGREEN) if n <= 3 else (GOLD_BG, True, DGREEN) if n <= 10 else (WHITE, False, "000000")
        except: return WHITE, False, "000000"

    if col_name.startswith("CAR Day"): return CAR_BG, False, "000000"
    if col_name == "Symbol":           return WHITE, True, NAVY
    if col_name == "Current Price":    return WHITE, True, NAVY
    if col_name in ("SMA 50","SMA 100","SMA 200"): return WHITE, False, MID_BLUE

    return WHITE, False, "000000"


def update_google_sheets(df):
    """
    Write scan results to Google Sheets with full colour formatting
    — ditto to Excel: same colours, fonts, multiple tabs, freeze rows.
    """
    #sheet_id = os.environ.get("SPREADSHEET_ID") or SPREADSHEET_ID
    sheet_id = SPREADSHEET_ID
    if not sheet_id:
    if not sheet_id:
        print("  Google Sheets: SPREADSHEET_ID not set — skipping")
        return

    try:
        import gspread
        from google.oauth2.service_account import Credentials

        scopes = ["https://spreadsheets.google.com/feeds",
                  "https://www.googleapis.com/auth/drive"]

        creds_json = os.environ.get("GOOGLE_CREDENTIALS_JSON")
        if creds_json:
            creds = Credentials.from_service_account_info(
                json.loads(creds_json), scopes=scopes)
        elif os.path.exists(GOOGLE_CREDS):
            creds = Credentials.from_service_account_file(GOOGLE_CREDS, scopes=scopes)
        else:
            print("  Google Sheets: no credentials found — skipping"); return

        gc = gspread.authorize(creds)
        sh = gc.open_by_key(sheet_id)
        print(f"  Google Sheets: connected to '{sh.title}'")

        buy = df[df["Signal"].isin(["STRONG BUY","BUY"])].copy()
        wch = df[df["Signal"] == "WATCH"].copy()
        if not buy.empty:
            buy.insert(0, "Rank", range(1, len(buy)+1))

        all_cols = [c for c in [
            "Symbol","Signal","Current Price",
            "SMA 50","SMA 100","SMA 200","% vs SMA 200",
            "Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200",
            "SMA Pass","SMA Grade",
            "Volume Today","Avg Volume 20D","Volume Ratio","Volume Pass","Volume Grade",
            "Signal Date","52W High Date",
            "CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5",
            "CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10",
        ] if c in df.columns]

        buy_cols = [c for c in [
            "Rank","Symbol","Signal","Current Price",
            "SMA 50","SMA 100","SMA 200","% vs SMA 200",
            "Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200",
            "SMA Pass","SMA Grade",
            "Volume Today","Avg Volume 20D","Volume Ratio","Volume Pass","Volume Grade",
            "Signal Date","52W High Date",
        ] if c in (buy.columns if not buy.empty else df.columns)]

        def write_gs_sheet(ws, frame, cols, hdr_hex, title_text):
            """Write data + apply full colour formatting to a gspread worksheet."""
            if frame.empty:
                ws.update("A1", [[title_text], ["No data today"]])
                return

            # Build data grid
            rows = [[title_text] + [""] * (len(cols) - 1)]  # row 1: title
            rows.append(cols)                                 # row 2: headers
            for _, row in frame[cols].iterrows():
                rows.append([
                    str(row[c]) if row[c] is not None and str(row[c]) != "nan"
                    else "" for c in cols
                ])

            ws.update("A1", rows, value_input_option="RAW")
            time.sleep(0.5)

            # ── Batch format requests ─────────────────────────────────────
            spreadsheet_id_val = sh.id
            requests_list = []
            ws_id = ws._properties["sheetId"]
            n_cols = len(cols)
            n_rows = len(rows)

            def cell_fmt_req(r, c, bg, bold, fg, align="CENTER"):
                return {
                    "repeatCell": {
                        "range": {
                            "sheetId": ws_id,
                            "startRowIndex": r, "endRowIndex": r+1,
                            "startColumnIndex": c, "endColumnIndex": c+1,
                        },
                        "cell": {"userEnteredFormat": gs_fmt(bg, bold, fg, 10, align)},
                        "fields": "userEnteredFormat",
                    }
                }

            def row_fmt_req(r, bg, bold=False, fg="000000"):
                return {
                    "repeatCell": {
                        "range": {
                            "sheetId": ws_id,
                            "startRowIndex": r, "endRowIndex": r+1,
                            "startColumnIndex": 0, "endColumnIndex": n_cols,
                        },
                        "cell": {"userEnteredFormat": gs_fmt(bg, bold, fg)},
                        "fields": "userEnteredFormat",
                    }
                }

            def merge_req(r):
                return {
                    "mergeCells": {
                        "range": {
                            "sheetId": ws_id,
                            "startRowIndex": r, "endRowIndex": r+1,
                            "startColumnIndex": 0, "endColumnIndex": n_cols,
                        },
                        "mergeType": "MERGE_ALL",
                    }
                }

            def freeze_req(rows_f=2, cols_f=0):
                return {
                    "updateSheetProperties": {
                        "properties": {
                            "sheetId": ws_id,
                            "gridProperties": {
                                "frozenRowCount": rows_f,
                                "frozenColumnCount": cols_f,
                            },
                        },
                        "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount",
                    }
                }

            def col_width_req(col_idx, width_px):
                return {
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": ws_id,
                            "dimension": "COLUMNS",
                            "startIndex": col_idx,
                            "endIndex": col_idx + 1,
                        },
                        "properties": {"pixelSize": width_px},
                        "fields": "pixelSize",
                    }
                }

            def row_height_req(row_idx, height_px):
                return {
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": ws_id,
                            "dimension": "ROWS",
                            "startIndex": row_idx,
                            "endIndex": row_idx + 1,
                        },
                        "properties": {"pixelSize": height_px},
                        "fields": "pixelSize",
                    }
                }

            # Title row (row 0)
            requests_list.append(merge_req(0))
            requests_list.append(row_fmt_req(0, hdr_hex, bold=True, fg=WHITE))
            requests_list.append(row_height_req(0, 40))

            # Header row (row 1)
            requests_list.append(row_fmt_req(1, hdr_hex, bold=True, fg=WHITE))
            requests_list.append(row_height_req(1, 28))

            # Freeze 2 rows
            requests_list.append(freeze_req(2))

            # Column widths
            px_map = {
                "Symbol":14*8, "Signal":14*8, "Current Price":13*8,
                "SMA 50":10*8, "SMA 100":10*8, "SMA 200":11*8,
                "% vs SMA 200":12*8, "SMA Grade":26*8, "Volume Grade":22*8,
                "Volume Ratio":12*8, "Volume Today":14*8, "Avg Volume 20D":15*8,
                "Rank":6*8,
            }
            for ci, cn in enumerate(cols):
                px = px_map.get(cn, 11*8)
                requests_list.append(col_width_req(ci, px))

            # Data rows (rows 2+)
            for ri_offset, (_, row) in enumerate(frame[cols].iterrows()):
                ri = ri_offset + 2  # 0-indexed, skip title+header
                row_bg = LGREY if ri_offset % 2 == 0 else WHITE
                for ci, cn in enumerate(cols):
                    val = row.get(cn, None)
                    bg, bold, fg = get_cell_format(cn, val)
                    # Use row_bg for neutral cells
                    if bg == WHITE and cn not in (
                        "Signal","SMA Grade","SMA Pass","Volume Pass",
                        "Above 50 SMA","Above 100 SMA","Above 200 SMA",
                        "Within 10% SMA200","% vs SMA 200","Volume Grade",
                        "Volume Ratio","Rank"
                    ) and not cn.startswith("CAR"):
                        bg = row_bg
                    align = "LEFT" if cn == "Symbol" else "CENTER"
                    requests_list.append(cell_fmt_req(ri, ci, bg, bold, fg, align))

                requests_list.append(row_height_req(ri, 20))

            # Send in batches of 500 to avoid API limits
            batch_size = 500
            for i in range(0, len(requests_list), batch_size):
                batch = requests_list[i:i + batch_size]
                sh.batch_update({"requests": batch})
                time.sleep(0.5)

            print(f"    Formatted {n_rows-2} data rows, {n_cols} columns")

        # ── Create / update dated tab ─────────────────────────────────────
        # ── Delete ALL existing sheets except first (can't delete all) ────
        tab_name = str(TODAY)
        all_sheets = sh.worksheets()
        for ws_del in all_sheets[1:]:   # keep first sheet temporarily
            sh.del_worksheet(ws_del)
            time.sleep(0.3)
        # Clear the first sheet too
        sh.worksheets()[0].clear()
        time.sleep(0.5)
        # ── Sheet 1: BUY Signals ──────────────────────────────────────────
        print(f"  Writing 'BUY Signals' tab...")
        ws1 = sh.add_worksheet(title=f"{tab_name} BUY", rows=500, cols=35)
        time.sleep(0.5)
        write_gs_sheet(ws1, buy, buy_cols, DGREEN,
            f"BUY SIGNALS | CAR+SMA+VOLUME | {len(buy)} stocks | {TODAY} | {MARKET}")

        # ── Sheet 2: All CAR ──────────────────────────────────────────────
        print(f"  Writing 'All CAR' tab...")
        ws2 = sh.add_worksheet(title=f"{tab_name} ALL", rows=600, cols=35)
        time.sleep(0.5)
        write_gs_sheet(ws2, df, all_cols, NAVY,
            f"ALL CAR SIGNALS | Total:{len(df)} Buy:{len(buy)} Watch:{len(wch)} | {TODAY}")

        # ── Sheet 3: Watch List ───────────────────────────────────────────
        if not wch.empty:
            print(f"  Writing 'Watch List' tab...")
            ws3 = sh.add_worksheet(title=f"{tab_name} WATCH", rows=300, cols=35)
            time.sleep(0.5)
            wch_cols = [c for c in all_cols if c in wch.columns]
            write_gs_sheet(ws3, wch, wch_cols, TEAL,
                f"WATCH LIST | CAR pass, SMA or Volume weak | {len(wch)} stocks | {TODAY}")

        # ── Latest tab (always current) ───────────────────────────────────
        try:
            try:
                latest_ws = sh.worksheet("Latest")
                sh.del_worksheet(latest_ws)
            except Exception: pass
            latest_ws = sh.add_worksheet(title="Latest", rows=500, cols=35)
            time.sleep(0.5)
            from datetime import datetime
            run_time = datetime.now().strftime("%d-%b-%Y %I:%M %p")
            write_gs_sheet(latest_ws, buy, buy_cols, DGREEN,
                f"LATEST BUY SIGNALS | {run_time} IST | BUY:{len(buy)} Watch:{len(wch)} | {MARKET}")
            #write_gs_sheet(latest_ws, buy, buy_cols, DGREEN,
                #f"LATEST BUY SIGNALS | {TODAY} | BUY:{len(buy)} Watch:{len(wch)} | {MARKET}")
            print(f"  'Latest' tab updated")
        except Exception as e:
            print(f"  'Latest' tab skipped: {e}")

        print(f"  Google Sheets: done — {len(buy)} BUY signals written with full formatting")

    except ImportError:
        print("  Google Sheets: pip install gspread gspread-formatting google-auth")
    except Exception as e:
        print(f"  Google Sheets error: {e}")
        import traceback; traceback.print_exc()


# ─────────────────────────────────────────────────────────────────────────────
#  SUMMARY
# ─────────────────────────────────────────────────────────────────────────────

def print_summary(df):
    buy = df[df["Signal"].isin(["STRONG BUY","BUY"])]
    wch = df[df["Signal"] == "WATCH"]
    print(f"\n{'='*65}")
    print(f"  SCAN COMPLETE  |  {TODAY}  |  Market: {MARKET}")
    print(f"{'='*65}")
    print(f"  CAR signals   : {len(df)}")
    print(f"  BUY signals   : {len(buy)}  (CAR + SMA + Volume all pass)")
    print(f"  Watch list    : {len(wch)}  (CAR pass, SMA or Volume weak)")

    if not buy.empty:
        print(f"\n  TODAY'S BUY SIGNALS:")
        print(f"  {'#':<4} {'Symbol':<13} {'Signal':<12} "
              f"{'Price':>9}  {'%vs200':>7}  {'VolRatio':>8}  Grade")
        print(f"  {'─'*70}")
        for rank, (_, row) in enumerate(buy.iterrows(), 1):
            sym   = str(row.get("Symbol",""))[:12]
            sig   = str(row.get("Signal",""))
            price = row.get("Current Price","?")
            diff  = row.get("% vs SMA 200","?")
            ratio = row.get("Volume Ratio","?")
            grade = str(row.get("SMA Grade",""))[:18]
            try:    ds = f"{float(diff):+.1f}%"
            except: ds = "?"
            try:    vr = f"{float(ratio):.2f}x"
            except: vr = "?"
            print(f"  {rank:<4} {sym:<13} {sig:<12} "
                  f"  {str(price):>9}  {ds:>7}  {vr:>8}  {grade}")

    print(f"\n  Excel : {OUTPUT_FILE}")
    print(f"  Open  : 'BUY Signals' sheet — STRONG BUY at top!")
    print(f"{'='*65}\n")


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    stocks = load_stocks()
    df     = scan_all(stocks)

    if df.empty:
        print("\nNo CAR signals found today.")
        return

    print("\nBuilding Excel report...")
    build_excel(df)

    print("Updating Google Sheets...")
    update_google_sheets(df)

    print_summary(df)


if __name__ == "__main__":
    main()
