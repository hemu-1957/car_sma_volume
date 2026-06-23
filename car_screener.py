"""
NSE Combined Stock Scanner
===========================
CAR Signal → SMA Filter → Volume Filter — all in ONE script

Logic:
  Step 1: CAR Signal  — 52W high date → cumulative avg → last 10 strictly increasing
  Step 2: SMA Filter  — Price > SMA50 > SMA100 > SMA200, within 10% of SMA200
  Step 3: Volume Filter — Today's volume > 20-day average volume

Input:  stocks.txt  (one NSE symbol per line, no .NS needed)
Output: NSE_Scanner_Report.xlsx  (5 sheets)
        + Google Sheets update (optional)

Install: pip install yfinance pandas openpyxl gspread google-auth
"""

import yfinance as yf
import pandas as pd
import numpy as np
import os, time, warnings, tempfile
from datetime import date, timedelta

warnings.filterwarnings("ignore")

# ── Fix yfinance SQLite cache ─────────────────────────────────────────────────
_cache_dir = tempfile.mkdtemp(prefix="yf_cache_")
try:
    yf.set_tz_cache_location(_cache_dir)
except Exception:
    pass

# ── CONFIG ────────────────────────────────────────────────────────────────────
STOCKS_FILE   = "stocks.txt"
OUTPUT_FILE   = "NSE_Scanner_Report.xlsx"
DELAY         = 0.8          # seconds between stocks
MAX_RETRIES   = 3
SMA_MAX_ABOVE = 1.10         # price must be <= SMA200 x 1.10

# Google Sheets (optional — leave blank to skip)
SPREADSHEET_ID = ""          # paste your Google Sheet ID here
GOOGLE_CREDS   = "google_credentials.json"

# ── Colour Palette ────────────────────────────────────────────────────────────
NAVY      = "1B2A4A"
TEAL      = "0D7377"
DGREEN    = "1A6B3C"
DRED      = "C62828"
MID_BLUE  = "2E75B6"
WHITE     = "FFFFFF"
LGREY     = "F5F5F5"
LGREEN    = "C8F5D8"
LRED      = "FDDEDE"
LYELLOW   = "FFF9C4"
LPURPLE   = "EDE7F6"
GOLD_BG   = "FFEB9C"
STAR_BG   = "C6EFCE"

TODAY = date.today()

# ─────────────────────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def load_stocks():
    if os.path.exists(STOCKS_FILE):
        with open(STOCKS_FILE) as f:
            stocks = [l.strip().upper() for l in f if l.strip()]
        print(f"Loaded {len(stocks)} stocks from {STOCKS_FILE}")
        return stocks
    demo = ["RELIANCE","TCS","INFY","HDFCBANK","ICICIBANK",
            "WIPRO","HINDUNILVR","ITC","SBIN","BAJFINANCE"]
    print(f"'{STOCKS_FILE}' not found — using {len(demo)} demo stocks.")
    return demo


def nse_ticker(symbol):
    s = symbol.upper()
    if s.endswith(".NS") or s.endswith(".BO"):
        return s
    return s + ".NS"


def fetch_history(symbol, days=420):
    ticker = nse_ticker(symbol)
    end    = TODAY
    start  = end - timedelta(days=days)
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            t    = yf.Ticker(ticker)
            data = t.history(start=str(start), end=str(end + timedelta(days=1)),
                             auto_adjust=True, actions=False)
            if data is None or data.empty:
                return None
            if isinstance(data.columns, pd.MultiIndex):
                data.columns = data.columns.get_level_values(0)
            return data
        except Exception as e:
            if attempt < MAX_RETRIES:
                time.sleep(3)
            else:
                return None
    return None


# ─────────────────────────────────────────────────────────────────────────────
#  STEP 1: CAR SIGNAL
# ─────────────────────────────────────────────────────────────────────────────

def get_52w_high_date(hist):
    if hist is None or hist.empty:
        return None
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


def check_car_signal(hist):
    """Returns (True, high_date, last10_avgs) or (False, None, None)"""
    high_date = get_52w_high_date(hist)
    if high_date is None:
        return False, None, None

    closes_from_high = hist.loc[hist.index.date >= high_date, "Close"]
    if len(closes_from_high) < 10:
        return False, high_date, None

    cum_avgs = cumulative_averages(closes_from_high)
    if len(cum_avgs) < 10:
        return False, high_date, None

    last10 = cum_avgs[-10:]
    if is_strictly_increasing(last10):
        return True, high_date, last10
    return False, high_date, None


# ─────────────────────────────────────────────────────────────────────────────
#  STEP 2: SMA FILTER
# ─────────────────────────────────────────────────────────────────────────────

def check_sma(hist):
    """Returns dict with SMA values and pass/fail"""
    closes = hist["Close"].dropna()
    if len(closes) < 50:
        return None

    curr   = round(float(closes.iloc[-1]), 2)
    sma50  = round(float(closes.tail(50).mean()),  2) if len(closes) >= 50  else None
    sma100 = round(float(closes.tail(100).mean()), 2) if len(closes) >= 100 else None
    sma200 = round(float(closes.tail(200).mean()), 2) if len(closes) >= 200 else None

    def pct(price, sma):
        if sma and sma > 0:
            return round((price - sma) / sma * 100, 2)
        return None

    above50  = sma50  is not None and curr > sma50
    above100 = sma100 is not None and curr > sma100
    above200 = sma200 is not None and curr > sma200
    within10 = sma200 is not None and curr <= sma200 * SMA_MAX_ABOVE
    sweet    = above50 and above100 and above200 and within10

    diff200 = pct(curr, sma200)
    if sweet:
        sma_grade = "STRONG" if (diff200 is not None and diff200 <= 5) else "GOOD"
    elif above200 and not within10:
        sma_grade = "OVERBOUGHT"
    elif above100:
        sma_grade = "BELOW 200 SMA"
    elif above50:
        sma_grade = "BELOW 100 SMA"
    else:
        sma_grade = "BELOW ALL SMAs"

    return {
        "Current Price": curr,
        "SMA 50":        sma50,
        "SMA 100":       sma100,
        "SMA 200":       sma200,
        "% vs SMA 200":  diff200,
        "% vs SMA 50":   pct(curr, sma50),
        "% vs SMA 100":  pct(curr, sma100),
        "Above 50 SMA":  "YES" if above50  else "NO",
        "Above 100 SMA": "YES" if above100 else "NO",
        "Above 200 SMA": "YES" if above200 else "NO",
        "Within 10%":    "YES" if (within10 and above200) else "NO",
        "SMA Pass":      "YES" if sweet else "NO",
        "SMA Grade":     sma_grade,
    }


# ─────────────────────────────────────────────────────────────────────────────
#  STEP 3: VOLUME FILTER
# ─────────────────────────────────────────────────────────────────────────────

def check_volume(hist):
    """Returns dict with volume analysis"""
    if "Volume" not in hist.columns:
        return {"Volume Today": None, "Avg Volume 20D": None,
                "Volume Ratio": None, "Volume Pass": "NO", "Volume Grade": "NO DATA"}

    volume = hist["Volume"].dropna()
    if len(volume) < 5:
        return {"Volume Today": None, "Avg Volume 20D": None,
                "Volume Ratio": None, "Volume Pass": "NO", "Volume Grade": "NO DATA"}

    today_vol  = int(volume.iloc[-1])
    avg20      = int(volume.tail(20).mean()) if len(volume) >= 20 else int(volume.mean())
    ratio      = round(today_vol / avg20, 2) if avg20 > 0 else 0.0
    vol_pass   = ratio >= 1.0      # today's volume >= 20D average

    if ratio >= 2.0:
        vol_grade = "STRONG SURGE (2x+)"
    elif ratio >= 1.5:
        vol_grade = "GOOD SURGE (1.5x)"
    elif ratio >= 1.0:
        vol_grade = "ABOVE AVERAGE"
    elif ratio >= 0.7:
        vol_grade = "BELOW AVERAGE"
    else:
        vol_grade = "VERY LOW"

    return {
        "Volume Today":   today_vol,
        "Avg Volume 20D": avg20,
        "Volume Ratio":   ratio,
        "Volume Pass":    "YES" if vol_pass else "NO",
        "Volume Grade":   vol_grade,
    }


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN SCANNER
# ─────────────────────────────────────────────────────────────────────────────

def scan_all(stocks):
    results  = []
    total    = len(stocks)

    print(f"\n{'='*65}")
    print(f"  NSE COMBINED SCANNER  |  {TODAY}  |  {total} stocks")
    print(f"{'='*65}")
    print(f"  Step 1: CAR Signal  →  Step 2: SMA Filter  →  Step 3: Volume")
    print(f"{'='*65}\n")

    for i, symbol in enumerate(stocks, 1):
        print(f"  [{i:>3}/{total}] {symbol:<16}", end="", flush=True)

        hist = fetch_history(symbol, days=420)

        if hist is None or hist.empty or len(hist) < 11:
            print("SKIP — no data")
            time.sleep(DELAY)
            continue

        # ── Step 1: CAR ───────────────────────────────────────────────────
        car_pass, high_date, last10 = check_car_signal(hist)

        if not car_pass:
            print("✗ CAR")
            time.sleep(DELAY)
            continue

        # ── Step 2: SMA ───────────────────────────────────────────────────
        sma = check_sma(hist)
        if sma is None:
            print("✓ CAR  |  ✗ SMA (no data)")
            time.sleep(DELAY)
            continue

        sma_pass = sma["SMA Pass"] == "YES"

        # ── Step 3: Volume ────────────────────────────────────────────────
        vol = check_volume(hist)
        vol_pass = vol["Volume Pass"] == "YES"

        # ── All 3 pass? ───────────────────────────────────────────────────
        all_pass = car_pass and sma_pass and vol_pass

        status = ("✓ CAR  |  ✓ SMA  |  ✓ VOL  →  BUY SIGNAL"
                  if all_pass else
                  f"✓ CAR  |  {'✓' if sma_pass else '✗'} SMA  |  "
                  f"{'✓' if vol_pass else '✗'} VOL")
        print(status)

        # ── Determine signal label ────────────────────────────────────────
        if all_pass:
            if sma["SMA Grade"] == "STRONG" and vol["Volume Ratio"] >= 1.5:
                signal = "STRONG BUY"
            elif sma["SMA Grade"] in ("STRONG","GOOD"):
                signal = "BUY"
            else:
                signal = "WATCH"
        else:
            signal = "CAR ONLY"

        record = {
            "Symbol":          symbol,
            "Signal Date":     str(TODAY),
            "52W High Date":   str(high_date),
            "Signal":          signal,
            # SMA
            "Current Price":   sma["Current Price"],
            "SMA 50":          sma["SMA 50"],
            "SMA 100":         sma["SMA 100"],
            "SMA 200":         sma["SMA 200"],
            "% vs SMA 200":    sma["% vs SMA 200"],
            "Above 50 SMA":    sma["Above 50 SMA"],
            "Above 100 SMA":   sma["Above 100 SMA"],
            "Above 200 SMA":   sma["Above 200 SMA"],
            "Within 10% SMA200": sma["Within 10%"],
            "SMA Pass":        sma["SMA Pass"],
            "SMA Grade":       sma["SMA Grade"],
            # Volume
            "Volume Today":    vol["Volume Today"],
            "Avg Volume 20D":  vol["Avg Volume 20D"],
            "Volume Ratio":    vol["Volume Ratio"],
            "Volume Pass":     vol["Volume Pass"],
            "Volume Grade":    vol["Volume Grade"],
            # CAR last 10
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

    df = pd.DataFrame(results) if results else pd.DataFrame()
    return df


# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL FORMATTING
# ─────────────────────────────────────────────────────────────────────────────

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def mf(hex_c): return PatternFill("solid", fgColor=hex_c)
def mfont(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, size=size, name="Arial")
def mborder():
    t = Side(style="thin", color="CCCCCC")
    return Border(left=t, right=t, top=t, bottom=t)
def mctr(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def mlft(): return Alignment(horizontal="left",   vertical="center", wrap_text=True)


def style_header(cell, bg=NAVY):
    cell.fill = mf(bg); cell.font = mfont(bold=True, color=WHITE, size=10)
    cell.alignment = mctr(); cell.border = mborder()


def style_data(cell, bg=WHITE, bold=False, color="000000", align=None):
    cell.fill = mf(bg); cell.font = mfont(bold=bold, color=color, size=10)
    cell.alignment = align if align else mctr(); cell.border = mborder()


def write_sheet(ws, df, cols, hdr_bg=NAVY, title_text=""):
    n = len(cols)

    # Title row
    ws.merge_cells(f"A1:{get_column_letter(n)}1")
    ws["A1"].value = title_text
    ws["A1"].fill  = mf(hdr_bg)
    ws["A1"].font  = Font(bold=True, color=WHITE, size=13, name="Arial")
    ws["A1"].alignment = mctr()
    ws.row_dimensions[1].height = 36

    # Header row
    for ci, cn in enumerate(cols, 1):
        cell = ws.cell(2, ci, value=cn)
        style_header(cell, bg=hdr_bg)
    ws.row_dimensions[2].height = 28

    # Data rows
    for ri, (_, row) in enumerate(df[cols].iterrows(), 3):
        ws.row_dimensions[ri].height = 18
        row_bg = LGREY if ri % 2 == 0 else WHITE

        for ci, cn in enumerate(cols, 1):
            val  = row.get(cn, None)
            cell = ws.cell(ri, ci, value=val)

            # Special column styling
            if cn == "Signal":
                if str(val) == "STRONG BUY":
                    style_data(cell, bg=DGREEN, bold=True, color=WHITE)
                elif str(val) == "BUY":
                    style_data(cell, bg=LGREEN, bold=True, color=DGREEN)
                elif str(val) == "WATCH":
                    style_data(cell, bg=LYELLOW, bold=True, color="7F6000")
                else:
                    style_data(cell, bg=LGREY, color="757575")

            elif cn == "SMA Grade":
                if "STRONG" in str(val):
                    style_data(cell, bg=STAR_BG, bold=True, color=DGREEN)
                elif "GOOD" in str(val):
                    style_data(cell, bg=GOLD_BG, bold=True, color="7F6000")
                elif "OVERBOUGHT" in str(val):
                    style_data(cell, bg="FCE4D6", color="833C00")
                else:
                    style_data(cell, bg=LRED, color=DRED)

            elif cn in ("SMA Pass", "Volume Pass"):
                if str(val) == "YES":
                    style_data(cell, bg=LGREEN, bold=True, color=DGREEN)
                else:
                    style_data(cell, bg=LRED, color=DRED)

            elif cn in ("Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200"):
                if str(val) == "YES":
                    style_data(cell, bg=LGREEN, color=DGREEN)
                else:
                    style_data(cell, bg=LRED, color=DRED)

            elif cn == "% vs SMA 200":
                try:
                    v = float(val)
                    bg = (STAR_BG if 0 < v <= 5 else
                          GOLD_BG if 0 < v <= 10 else
                          "FCE4D6" if v > 10 else LRED)
                    style_data(cell, bg=bg, bold=True,
                               color=DGREEN if v > 0 else DRED)
                except: style_data(cell, bg=row_bg)

            elif cn == "Volume Grade":
                if "STRONG" in str(val):
                    style_data(cell, bg=STAR_BG, bold=True, color=DGREEN)
                elif "GOOD" in str(val):
                    style_data(cell, bg=GOLD_BG, color="7F6000")
                elif "ABOVE" in str(val):
                    style_data(cell, bg=LGREEN, color=DGREEN)
                else:
                    style_data(cell, bg=LRED, color=DRED)

            elif cn == "Volume Ratio":
                try:
                    v = float(val)
                    bg = STAR_BG if v >= 2 else GOLD_BG if v >= 1.5 else LGREEN if v >= 1 else LRED
                    style_data(cell, bg=bg, bold=(v >= 1.5))
                except: style_data(cell, bg=row_bg)

            elif cn == "Current Price":
                style_data(cell, bg=row_bg, bold=True, color=NAVY)

            elif cn in ("SMA 50","SMA 100","SMA 200"):
                style_data(cell, bg=row_bg, color=MID_BLUE)

            elif cn == "Symbol":
                style_data(cell, bg=row_bg, bold=True, color=NAVY, align=mlft())

            elif cn.startswith("CAR Day"):
                style_data(cell, bg="F2F9EE")

            else:
                style_data(cell, bg=row_bg)

    ws.freeze_panes = "A3"

    # Column widths
    widths = {
        "Symbol": 14, "Signal Date": 12, "52W High Date": 13, "Signal": 14,
        "Current Price": 13, "SMA 50": 10, "SMA 100": 10, "SMA 200": 11,
        "% vs SMA 200": 12, "% vs SMA 50": 11, "% vs SMA 100": 12,
        "Above 50 SMA": 11, "Above 100 SMA": 12, "Above 200 SMA": 12,
        "Within 10% SMA200": 13, "SMA Pass": 9, "SMA Grade": 26,
        "Volume Today": 13, "Avg Volume 20D": 14, "Volume Ratio": 12,
        "Volume Pass": 10, "Volume Grade": 22,
    }
    for ci, cn in enumerate(cols, 1):
        w = widths.get(cn, 11)
        ws.column_dimensions[get_column_letter(ci)].width = w


def build_excel(df):
    wb = Workbook()

    # Split into groups
    buy_df   = df[df["Signal"].isin(["STRONG BUY","BUY"])].copy()
    watch_df = df[df["Signal"] == "WATCH"].copy()
    all_df   = df.copy()

    # Sort buy by SMA grade then volume ratio
    if not buy_df.empty:
        grade_order = {"STRONG": 0, "GOOD": 1}
        buy_df["_g"] = buy_df["SMA Grade"].apply(
            lambda x: 0 if "STRONG" in str(x) else 1 if "GOOD" in str(x) else 2)
        buy_df = buy_df.sort_values(["_g","Volume Ratio"], ascending=[True,False])
        buy_df.drop(columns=["_g"], inplace=True)
        buy_df.insert(0, "Rank", range(1, len(buy_df)+1))

    # Column sets
    main_cols = [
        "Rank","Symbol","Signal","Current Price",
        "SMA 50","SMA 100","SMA 200","% vs SMA 200",
        "SMA Grade","Volume Today","Avg Volume 20D",
        "Volume Ratio","Volume Grade","Signal Date","52W High Date",
    ]
    main_cols = [c for c in main_cols if c in buy_df.columns] if not buy_df.empty else []

    detail_cols = [
        "Symbol","Signal","Current Price",
        "SMA 50","SMA 100","SMA 200","% vs SMA 200",
        "Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200",
        "SMA Pass","SMA Grade",
        "Volume Today","Avg Volume 20D","Volume Ratio","Volume Pass","Volume Grade",
        "52W High Date","Signal Date",
        "CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5",
        "CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10",
    ]
    detail_cols = [c for c in detail_cols if c in df.columns]

    # ── Sheet 1: BUY SIGNALS (Main) ───────────────────────────────────────
    ws1 = wb.active; ws1.title = "BUY Signals"
    if not buy_df.empty:
        write_sheet(ws1, buy_df, main_cols, hdr_bg=DGREEN,
                    title_text=f"BUY SIGNALS  |  CAR + SMA + VOLUME  |  "
                               f"{len(buy_df)} stocks  |  {TODAY}")
    else:
        ws1["A1"].value = f"No BUY signals today ({TODAY})"

    # ── Sheet 2: All CAR Signals ──────────────────────────────────────────
    ws2 = wb.create_sheet("All CAR + SMA + Volume")
    write_sheet(ws2, all_df, detail_cols, hdr_bg=NAVY,
                title_text=f"ALL CAR SIGNALS + SMA + VOLUME  |  "
                           f"Total: {len(all_df)}  Buy: {len(buy_df)}  "
                           f"Watch: {len(watch_df)}  |  {TODAY}")

    # ── Sheet 3: Watch List ───────────────────────────────────────────────
    ws3 = wb.create_sheet("Watch List")
    if not watch_df.empty:
        watch_detail = [c for c in detail_cols if c in watch_df.columns]
        write_sheet(ws3, watch_df, watch_detail, hdr_bg=TEAL,
                    title_text=f"WATCH LIST  |  CAR pass but SMA or Volume weak  |  "
                               f"{len(watch_df)} stocks  |  {TODAY}")
    else:
        ws3["A1"].value = "No Watch stocks today"

    # ── Sheet 4: CAR Day Values ───────────────────────────────────────────
    ws4 = wb.create_sheet("CAR Values")
    car_cols = ["Symbol","Signal","Current Price","52W High Date",
                "CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5",
                "CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10"]
    car_cols = [c for c in car_cols if c in df.columns]
    write_sheet(ws4, df, car_cols, hdr_bg="4A0E8F",
                title_text=f"CAR VALUES — Last 10 Cumulative Averages  |  {TODAY}")

    # ── Sheet 5: How to Use ───────────────────────────────────────────────
    ws5 = wb.create_sheet("How to Use")
    ws5.column_dimensions["A"].width = 26
    ws5.column_dimensions["B"].width = 60

    ws5.merge_cells("A1:B1")
    ws5["A1"].value = "HOW TO USE — NSE Combined Scanner"
    ws5["A1"].fill  = mf(NAVY)
    ws5["A1"].font  = Font(bold=True, color=WHITE, size=13, name="Arial")
    ws5["A1"].alignment = mctr()
    ws5.row_dimensions[1].height = 36

    guide = [
        ("HOW THE SCANNER WORKS",""),
        ("Step 1: CAR Signal",  "Finds 52-week high → Computes cumulative avg from that date → If LAST 10 averages are STRICTLY INCREASING → CAR signal confirmed"),
        ("Step 2: SMA Filter",  "Price > SMA50 AND Price > SMA100 AND Price > SMA200 AND Price <= SMA200 x 1.10 (not overbought)"),
        ("Step 3: Volume Filter","Today's volume >= 20-day average volume → Confirms institutional interest"),
        ("Final Signal",        "Only stocks passing ALL 3 steps get a BUY signal"),
        ("",""),
        ("SIGNAL MEANINGS",""),
        ("STRONG BUY",  "CAR + SMA STRONG (0-5% above 200 SMA) + High Volume — BEST picks!"),
        ("BUY",         "CAR + SMA pass + Volume above average — Good entry"),
        ("WATCH",       "CAR pass but SMA or Volume weak — monitor, don't buy yet"),
        ("CAR ONLY",    "CAR signal but SMA and Volume both failed — skip today"),
        ("",""),
        ("SMA GRADE MEANINGS",""),
        ("STRONG",      "0% to 5% above SMA200 — freshest signal, best entry zone"),
        ("GOOD",        "5% to 10% above SMA200 — good entry, some upside already done"),
        ("OVERBOUGHT",  ">10% above SMA200 — wait for pullback to SMA200 zone first"),
        ("BELOW SMAs",  "Price below one or more SMAs — downtrend — avoid"),
        ("",""),
        ("VOLUME GRADE MEANINGS",""),
        ("STRONG SURGE","Today's volume is 2x+ the 20-day average — strong institutional buying"),
        ("GOOD SURGE",  "Today's volume is 1.5x the 20-day average — good participation"),
        ("ABOVE AVERAGE","Volume above 20D avg — minimum required to pass filter"),
        ("BELOW AVERAGE","Volume weak — smart money not buying yet — wait"),
        ("",""),
        ("DAILY ROUTINE",""),
        ("Step 1",  f"After 4 PM IST: python combined_scanner.py"),
        ("Step 2",  "Open NSE_Scanner_Report.xlsx"),
        ("Step 3",  "Go to BUY Signals sheet — STRONG BUY at top"),
        ("Step 4",  "Cross-check with market regime (is Nifty in uptrend?)"),
        ("Step 5",  "Paper trade first for 2-3 months before real money!"),
        ("",""),
        ("STOCKS.TXT FORMAT",""),
        ("One stock per line","Example: RELIANCE"),
        ("No .NS needed",    "The script adds .NS automatically"),
        ("To edit",          "Open stocks.txt in any text editor, add/remove symbols, save"),
    ]

    for ri, (lbl, val) in enumerate(guide, 2):
        ws5.row_dimensions[ri].height = 24
        is_section = (val == "")
        for ci, v in enumerate([lbl, val], 1):
            cell = ws5.cell(ri, ci)
            cell.value  = v if not is_section else (lbl if ci==1 else "")
            cell.border = mborder()
            if is_section:
                cell.fill      = mf(MID_BLUE)
                cell.font      = Font(bold=True, color=WHITE, name="Arial", size=10)
                cell.alignment = mlft()
            else:
                cell.fill      = mf(LGREY if ri%2==0 else WHITE)
                cell.font      = Font(bold=(ci==1), name="Arial", size=10,
                                      color=NAVY if ci==1 else "000000")
                cell.alignment = mlft()

    wb.save(OUTPUT_FILE)
    print(f"\n  Saved: {OUTPUT_FILE}")

#------------------------------------------------------------------------------
#  ORIGINAL DELETED FROM HERE
#-------------------------------------------------------------------------------
# ─────────────────────────────────────────────────────────────────────────────
#  GOOGLE SHEETS UPDATE (RECTIFIED WITH COMPLETE 5-SHEET COLOR & LAYOUT ENGINE)
# ─────────────────────────────────────────────────────────────────────────────

def update_google_sheets(df):
    """
    Updates Google Sheets with today's scan results.
    Creates 5 distinct worksheets mirroring the exact custom colors,
    alternating row styles, columns widths, alignments, and freezes of openpyxl.
    
    Credentials: GOOGLE_CREDENTIALS_JSON env var (GitHub Secrets)
                 OR google_credentials.json file (local Mac via GOOGLE_CREDS constant)
    Spreadsheet ID: SPREADSHEET_ID env var (GitHub Secrets)
                    OR SPREADSHEET_ID constant (local)
    """
    import os
    import json
    import time
    import pandas as pd
    
    # Get Spreadsheet ID — env var takes priority over constant
    sheet_id = os.environ.get("SPREADSHEET_ID") or (SPREADSHEET_ID if 'SPREADSHEET_ID' in globals() else None)
    if not sheet_id:
        print("  Google Sheets: SPREADSHEET_ID not set — skipping")
        return

    try:
        from googleapiclient.discovery import build
        from google.oauth2.service_account import Credentials

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]

        # Load credentials — env var (GitHub) or file (Mac)
        creds_json = os.environ.get("GOOGLE_CREDENTIALS_JSON")
        if creds_json:
            creds = Credentials.from_service_account_info(json.loads(creds_json), scopes=scopes)
            print("  Google Sheets: using credentials from environment variable")
        elif 'GOOGLE_CREDS' in globals() and os.path.exists(GOOGLE_CREDS):
            creds = Credentials.from_service_account_file(GOOGLE_CREDS, scopes=scopes)
            print(f"  Google Sheets: using credentials from {GOOGLE_CREDS}")
        else:
            print("  Google Sheets: no credentials found — skipping")
            return

        # Initialize the official Google Sheets API Engine
        service = build('sheets', 'v4', credentials=creds)
        
        # --- Helper: Convert Hex strings to Google RGB Percentage (0.0 - 1.0) ---
        def hex_to_rgb(hex_str):
            hex_str = hex_str.lstrip('#')
            if len(hex_str) == 6:
                r, g, b = int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16)
                return {"red": r / 255.0, "green": g / 255.0, "blue": b / 255.0, "alpha": 1.0}
            return {"red": 1.0, "green": 1.0, "blue": 1.0}

        # Safe Hex extractor matching your exact openpyxl variables
        NAVY       = hex_to_rgb(globals().get('NAVY', '1B365D'))
        WHITE      = hex_to_rgb(globals().get('WHITE', 'FFFFFF'))
        LGREY      = hex_to_rgb(globals().get('LGREY', 'F2F2F2'))
        DGREEN     = hex_to_rgb(globals().get('DGREEN', '385723'))
        LGREEN     = hex_to_rgb(globals().get('LGREEN', 'E2EFDA'))
        LYELLOW    = hex_to_rgb(globals().get('LYELLOW', 'FFF2CC'))
        STAR_BG    = hex_to_rgb(globals().get('STAR_BG', 'E2F0D9'))
        GOLD_BG    = hex_to_rgb(globals().get('GOLD_BG', 'FFF2CC'))
        LRED       = hex_to_rgb(globals().get('LRED', 'FCE4D6'))
        DRED       = hex_to_rgb(globals().get('DRED', 'C00000'))
        MID_BLUE   = hex_to_rgb(globals().get('MID_BLUE', '4F81BD'))
        TEAL       = hex_to_rgb(globals().get('TEAL', '008080'))
        BORDER_CLR = hex_to_rgb("CCCCCC")

        widths_map = {
            "Symbol": 14, "Signal Date": 12, "52W High Date": 13, "Signal": 14,
            "Current Price": 13, "SMA 50": 10, "SMA 100": 10, "SMA 200": 11,
            "% vs SMA 200": 12, "% vs SMA 50": 11, "% vs SMA 100": 12,
            "Above 50 SMA": 11, "Above 100 SMA": 12, "Above 200 SMA": 12,
            "Within 10% SMA200": 13, "SMA Pass": 9, "SMA Grade": 26,
            "Volume Today": 13, "Avg Volume 20D": 14, "Volume Ratio": 12,
            "Volume Pass": 10, "Volume Grade": 22,
        }

        # --- Recreate or clear the 5 targeted structural tabs ---
        spreadsheet = service.spreadsheets().get(spreadsheetId=sheet_id).execute()
        existing_sheets = {s['properties']['title']: s['properties']['sheetId'] for s in spreadsheet['sheets']}
        
        target_titles = ["BUY Signals", "All CAR + SMA + Volume", "Watch List", "CAR Values", "How to Use"]
        setup_requests = []
        
        for title in target_titles:
            if title in existing_sheets:
                setup_requests.append({
                    "updateCells": {
                        "range": {"sheetId": existing_sheets[title]},
                        "fields": "userEnteredValue,userEnteredFormat"
                    }
                })
            else:
                setup_requests.append({"addSheet": {"properties": {"title": title}}})
                
        if setup_requests:
            service.spreadsheets().batchUpdate(spreadsheetId=sheet_id, body={"requests": setup_requests}).execute()
            spreadsheet = service.spreadsheets().get(spreadsheetId=sheet_id).execute()
            existing_sheets = {s['properties']['title']: s['properties']['sheetId'] for s in spreadsheet['sheets']}

        # --- Prepare Data Splitting Matrices ---
        today_str = str(globals().get('TODAY', time.strftime("%Y-%m-%d")))
        buy_df = df[df["Signal"].isin(["STRONG BUY","BUY"])].copy()
        watch_df = df[df["Signal"] == "WATCH"].copy()
        all_df = df.copy()

        if not buy_df.empty:
            buy_df["_g"] = buy_df["SMA Grade"].apply(lambda x: 0 if "STRONG" in str(x) else 1 if "GOOD" in str(x) else 2)
            buy_df = buy_df.sort_values(["_g","Volume Ratio"], ascending=[True,False])
            buy_df.drop(columns=["_g"], inplace=True)
            buy_df.insert(0, "Rank", range(1, len(buy_df)+1))

        main_cols = ["Rank","Symbol","Signal","Current Price","SMA 50","SMA 100","SMA 200","% vs SMA 200",
                     "SMA Grade","Volume Today","Avg Volume 20D","Volume Ratio","Volume Grade","Signal Date","52W High Date"]
        main_cols = [c for c in main_cols if c in buy_df.columns] if not buy_df.empty else []

        detail_cols = ["Symbol","Signal","Current Price","SMA 50","SMA 100","SMA 200","% vs SMA 200",
                       "Above 50 SMA","Above 100 SMA","Above 200 SMA","Within 10% SMA200","SMA Pass","SMA Grade",
                       "Volume Today","Avg Volume 20D","Volume Ratio","Volume Pass","Volume Grade","52W High Date","Signal Date",
                       "CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5","CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10"]
        detail_cols = [c for c in detail_cols if c in df.columns]

        car_cols = ["Symbol","Signal","Current Price","52W High Date","CAR Day 1","CAR Day 2","CAR Day 3","CAR Day 4","CAR Day 5",
                    "CAR Day 6","CAR Day 7","CAR Day 8","CAR Day 9","CAR Day 10"]
        car_cols = [c for c in car_cols if c in df.columns]

        sheets_to_run = [
            {"title": "BUY Signals", "df": buy_df, "cols": main_cols, "hdr_bg": DGREEN, "title_text": f"BUY SIGNALS  |  CAR + SMA + VOLUME  |  {len(buy_df)} stocks  |  {today_str}" if not buy_df.empty else f"No BUY signals today ({today_str})"},
            {"title": "All CAR + SMA + Volume", "df": all_df, "cols": detail_cols, "hdr_bg": NAVY, "title_text": f"ALL CAR SIGNALS + SMA + VOLUME  |  Total: {len(all_df)}  Buy: {len(buy_df)}  Watch: {len(watch_df)}  |  {today_str}"},
            {"title": "Watch List", "df": watch_df, "cols": [c for c in detail_cols if c in watch_df.columns] if not watch_df.empty else [], "hdr_bg": TEAL, "title_text": f"WATCH LIST  |  CAR pass but SMA or Volume weak  |  {len(watch_df)} stocks  |  {today_str}" if not watch_df.empty else "No Watch stocks today"},
            {"title": "CAR Values", "df": all_df, "cols": car_cols, "hdr_bg": hex_to_rgb("4A0E8F"), "title_text": f"CAR VALUES — Last 10 Cumulative Averages  |  {today_str}"}
        ]

        master_requests = []

        # --- Base Cell styling definition ---
        def make_cell_payload(text, bg, fg, bold=False, align="CENTER", is_num=False):
            fmt = {
                "backgroundColor": bg,
                "textFormat": {"fontFamily": "Arial", "fontSize": 10, "bold": bold, "foregroundColor": fg},
                "alignment": align, "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP",
                "borders": {side: {"style": "SOLID", "color": BORDER_CLR} for side in ["top", "bottom", "left", "right"]}
            }
            val = {"numberValue": float(text)} if is_num and text is not None else {"stringValue": str(text) if text is not None else ""}
            return {"userEnteredValue": val, "userEnteredFormat": fmt}

        # --- Build Sheets 1 through 4 ---
        for s_info in sheets_to_run:
            s_id = existing_sheets[s_info["title"]]
            cols = s_info["cols"]
            t_df = s_info["df"]
            
            if len(cols) == 0 or (t_df.empty and s_info["title"] in ["BUY Signals", "Watch List"]):
                empty_cell = make_cell_payload(s_info["title_text"], s_info["hdr_bg"], WHITE, bold=True, align="LEFT")
                master_requests.append({"updateCells": {"rows": [{"values": [empty_cell]}], "fields": "*", "range": {"sheetId": s_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 1}}})
                continue

            rows_payload = []
            
            # Row 1: Banner Header Row
            t_cell = make_cell_payload(s_info["title_text"], s_info["hdr_bg"], WHITE, bold=True)
            t_cell["userEnteredFormat"]["textFormat"]["fontSize"] = 13
            rows_payload.append({"values": [t_cell] + [{"userEnteredFormat": t_cell["userEnteredFormat"]} for _ in range(len(cols)-1)]})
            master_requests.append({"mergeCells": {"range": {"sheetId": s_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": len(cols)}, "mergeType": "MERGE_ALL"}})
            
            # Row 2: Standard Data Column Headers
            rows_payload.append({"values": [make_cell_payload(c, s_info["hdr_bg"], WHITE, bold=True) for c in cols]})

            # Data Processing Loop (Ditto to Ditto Conditional Styles)
            for ri, (_, row) in enumerate(t_df[cols].iterrows(), 3):
                row_bg = LGREY if ri % 2 == 0 else WHITE
                row_cells = []
                
                for cn in cols:
                    val = row.get(cn, None)
                    c_bg, c_fg, is_bold, alignment = row_bg, {"red":0.0,"green":0.0,"blue":0.0}, False, "CENTER"
                    is_numeric = isinstance(val, (int, float)) and not pd.isna(val)
                    
                    if cn == "Signal":
                        if str(val) == "STRONG BUY": c_bg, is_bold, c_fg = DGREEN, True, WHITE
                        elif str(val) == "BUY": c_bg, is_bold, c_fg = LGREEN, True, DGREEN
                        elif str(val) == "WATCH": c_bg, is_bold, c_fg = LYELLOW, True, hex_to_rgb("7F6000")
                        else: c_bg, c_fg = LGREY, hex_to_rgb("757575")
                    elif cn == "SMA Grade":
                        if "STRONG" in str(val): c_bg, is_bold, c_fg = STAR_BG, True, DGREEN
                        elif "GOOD" in str(val): c_bg, is_bold, c_fg = GOLD_BG, True, hex_to_rgb("7F6000")
                        elif "OVERBOUGHT" in str(val): c_bg, c_fg = hex_to_rgb("FCE4D6"), hex_to_rgb("833C00")
                        else: c_bg, c_fg = LRED, DRED
                    elif cn in ["SMA Pass", "Volume Pass"]:
                        if str(val) == "YES": c_bg, is_bold, c_fg = LGREEN, True, DGREEN
                        else: c_bg, c_fg = LRED, DRED
                    elif cn in ["Above 50 SMA", "Above 100 SMA", "Above 200 SMA", "Within 10% SMA200"]:
                        if str(val) == "YES": c_bg, c_fg = LGREEN, DGREEN
                        else: c_bg, c_fg = LRED, DRED
                    elif cn == "% vs SMA 200":
                        try:
                            v = float(val)
                            c_bg = STAR_BG if 0 < v <= 5 else GOLD_BG if 0 < v <= 10 else hex_to_rgb("FCE4D6") if v > 10 else LRED
                            is_bold, c_fg = True, (DGREEN if v > 0 else DRED)
                        except: pass
                    elif cn == "Volume Grade":
                        if "STRONG" in str(val): c_bg, is_bold, c_fg = STAR_BG, True, DGREEN
                        elif "GOOD" in str(val): c_bg, c_fg = GOLD_BG, hex_to_rgb("7F6000")
                        elif "ABOVE" in str(val): c_bg, c_fg = LGREEN, DGREEN
                        else: c_bg, c_fg = LRED, DRED
                    elif cn == "Volume Ratio":
                        try:
                            v = float(val)
                            c_bg = STAR_BG if v >= 2 else GOLD_BG if v >= 1.5 else LGREEN if v >= 1 else LRED
                            is_bold = (v >= 1.5)
                        except: pass
                    elif cn == "Current Price":
                        is_bold, c_fg = True, NAVY
                    elif cn in ["SMA 50", "SMA 100", "SMA 200"]:
                        c_fg = MID_BLUE
                    elif cn == "Symbol":
                        is_bold, c_fg, alignment = True, NAVY, "LEFT"
                    elif cn.startswith("CAR Day"):
                        c_bg = hex_to_rgb("F2F9EE")

                    row_cells.append(make_cell_payload(val, c_bg, c_fg, bold=is_bold, align=alignment, is_num=is_numeric))
                rows_payload.append({"values": row_cells})

            # Ship out data values
            master_requests.append({"updateCells": {"rows": rows_payload, "fields": "*", "range": {"sheetId": s_id, "startRowIndex": 0, "startColumnIndex": 0}}})
            
            # Freeze setup (Row 3 freeze point in Excel means freezing the first 2 rows in Google Sheets)
            master_requests.append({"updateSheetProperties": {"properties": {"sheetId": s_id, "gridProperties": {"frozenRowCount": 2}}, "fields": "gridProperties.frozenRowCount"}})
            
            # Structure Dimension Heights Setup
            master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s_id, "dimension": "ROWS", "startIndex": 0, "endIndex": 1}, "properties": {"pixelSize": 48}, "fields": "pixelSize"}})
            master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s_id, "dimension": "ROWS", "startIndex": 1, "endIndex": 2}, "properties": {"pixelSize": 37}, "fields": "pixelSize"}})
            master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s_id, "dimension": "ROWS", "startIndex": 2, "endIndex": len(rows_payload)}, "properties": {"pixelSize": 24}, "fields": "pixelSize"}})

            # Allocate exact Column Widths
            for ci, cn in enumerate(cols):
                w_chars = widths_map.get(cn, 11)
                master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s_id, "dimension": "COLUMNS", "startIndex": ci, "endIndex": ci + 1}, "properties": {"pixelSize": int(w_chars * 9)}, "fields": "pixelSize"}})

        # --- Build Sheet 5: "How to Use" Document Tab ---
        s5_id = existing_sheets["How to Use"]
        guide = [
            ("HOW THE SCANNER WORKS",""),
            ("Step 1: CAR Signal",  "Finds 52-week high → Computes cumulative avg from that date → If LAST 10 averages are STRICTLY INCREASING → CAR signal confirmed"),
            ("Step 2: SMA Filter",  "Price > SMA50 AND Price > SMA100 AND Price > SMA200 AND Price <= SMA200 x 1.10 (not overbought)"),
            ("Step 3: Volume Filter","Today's volume >= 20-day average volume → Confirms institutional interest"),
            ("Final Signal",        "Only stocks passing ALL 3 steps get a BUY signal"),
            ("",""),
            ("SIGNAL MEANINGS",""),
            ("STRONG BUY",  "CAR + SMA STRONG (0-5% above 200 SMA) + High Volume — BEST picks!"),
            ("BUY",         "CAR + SMA pass + Volume above average — Good entry"),
            ("WATCH",       "CAR pass but SMA or Volume weak — monitor, don't buy yet"),
            ("CAR ONLY",    "CAR signal but SMA and Volume both failed — skip today"),
            ("",""),
            ("SMA GRADE MEANINGS",""),
            ("STRONG",      "0% to 5% above SMA200 — freshest signal, best entry zone"),
            ("GOOD",        "5% to 10% above SMA200 — good entry, some upside already done"),
            ("OVERBOUGHT",  ">10% above SMA200 — wait for pullback to SMA200 zone first"),
            ("BELOW SMAs",  "Price below one or more SMAs — downtrend — avoid"),
            ("",""),
            ("VOLUME GRADE MEANINGS",""),
            ("STRONG SURGE","Today's volume is 2x+ the 20-day average — strong institutional buying"),
            ("GOOD SURGE",  "Today's volume is 1.5x the 20-day average — good participation"),
            ("ABOVE AVERAGE","Volume above 20D avg — minimum required to pass filter"),
            ("BELOW AVERAGE","Volume weak — smart money not buying yet — wait"),
            ("",""),
            ("DAILY ROUTINE",""),
            ("Step 1",      "After 4 PM IST: python combined_scanner.py"),
            ("Step 2",      "Open Sheets Report"),
            ("Step 3",      "Go to BUY Signals sheet — STRONG BUY at top"),
            ("Step 4",      "Cross-check with market regime (is Nifty in uptrend?)"),
            ("Step 5",      "Paper trade first for 2-3 months before real money!"),
            ("",""),
            ("STOCKS.TXT FORMAT",""),
            ("One stock per line","Example: RELIANCE"),
            ("No .NS needed",    "The script adds .NS automatically"),
            ("To edit",          "Open stocks.txt in any text editor, add/remove symbols, save"),
        ]

        h_payload = []
        t5_cell = make_cell_payload("HOW TO USE — NSE Combined Scanner", NAVY, WHITE, bold=True)
        t5_cell["userEnteredFormat"]["textFormat"]["fontSize"] = 13
        h_payload.append({"values": [t5_cell, {"userEnteredFormat": t5_cell["userEnteredFormat"]}]})
        master_requests.append({"mergeCells": {"range": {"sheetId": s5_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 2}, "mergeType": "MERGE_ALL"}})

        for ri, (lbl, val) in enumerate(guide, 2):
            is_section = (val == "")
            bg = MID_BLUE if is_section else (LGREY if ri % 2 == 0 else WHITE)
            fg = WHITE if is_section else NAVY
            
            c1 = make_cell_payload(lbl, bg, fg, bold=True, align="LEFT")
            c2 = make_cell_payload("" if is_section else val, bg, {"red":0.0,"green":0.0,"blue":0.0}, bold=False, align="LEFT")
            h_payload.append({"values": [c1, c2]})

        master_requests.append({"updateCells": {"rows": h_payload, "fields": "*", "range": {"sheetId": s5_id, "startRowIndex": 0, "startColumnIndex": 0}}})
        
        # Sizing Rules for Tab 5
        master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s5_id, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 1}, "properties": {"pixelSize": 240}, "fields": "pixelSize"}})
        master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s5_id, "dimension": "COLUMNS", "startIndex": 1, "endIndex": 2}, "properties": {"pixelSize": 550}, "fields": "pixelSize"}})
        master_requests.append({"updateDimensionProperties": {"range": {"sheetId": s5_id, "dimension": "ROWS", "startIndex": 0, "endIndex": len(h_payload)}, "properties": {"pixelSize": 32}, "fields": "pixelSize"}})

        # --- Execute Global Atomic Pipeline Batch Call ---
        service.spreadsheets().batchUpdate(spreadsheetId=sheet_id, body={"requests": master_requests}).execute()
        print(f"  Google Sheets: Successfully built all 5 formatted tabs on Sheet ID: {sheet_id}")

    except Exception as e:
        print(f"  Google Sheets styling engine failed: {e}")
# ─────────────────────────────────────────────────────────────────────────────
#  SUMMARY PRINT
# ─────────────────────────────────────────────────────────────────────────────

def print_summary(df):
    buy_df   = df[df["Signal"].isin(["STRONG BUY","BUY"])]
    watch_df = df[df["Signal"] == "WATCH"]

    print(f"\n{'='*65}")
    print(f"  SCAN COMPLETE  |  {TODAY}")
    print(f"{'='*65}")
    print(f"  CAR signals found  : {len(df)}")
    print(f"  BUY signals        : {len(buy_df)}  (CAR + SMA + Volume all pass)")
    print(f"  Watch list         : {len(watch_df)}  (CAR pass, SMA or Volume weak)")

    if not buy_df.empty:
        print(f"\n  TODAY'S BUY SIGNALS:")
        print(f"  {'#':<4} {'Symbol':<13} {'Signal':<12} {'Price':>9}  "
              f"{'%vs200':>7}  {'Vol Ratio':>9}  SMA Grade")
        print(f"  {'─'*72}")
        for rank, (_, row) in enumerate(buy_df.iterrows(), 1):
            sym   = str(row.get("Symbol",""))[:12]
            sig   = str(row.get("Signal",""))
            price = row.get("Current Price","?")
            diff  = row.get("% vs SMA 200","?")
            ratio = row.get("Volume Ratio","?")
            grade = str(row.get("SMA Grade",""))[:20]
            try:    ds = f"{float(diff):+.1f}%"
            except: ds = "?"
            try:    vr = f"{float(ratio):.2f}x"
            except: vr = "?"
            print(f"  {rank:<4} {sym:<13} {sig:<12} Rs{str(price):>8}  "
                  f"{ds:>7}  {vr:>9}  {grade}")

    print(f"\n  Open: {OUTPUT_FILE}  →  'BUY Signals' sheet")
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

    print(f"\nBuilding Excel report...")
    build_excel(df)

    print(f"Updating Google Sheets...")
    update_google_sheets(df)

    print_summary(df)


if __name__ == "__main__":
    main()
