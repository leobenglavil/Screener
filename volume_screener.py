"""NSE volume spike screener. Setup:  pip install yfinance pandas openpyxl
Run:  python volume_screener.py            (keep DEC.xlsx in the same folder)
Daily: double-click setup_daily.bat once (Windows).
Data comes from Yahoo Finance, so figures can differ slightly from Excel's."""
import datetime as dt
import os
import time
from pathlib import Path
import openpyxl
import pandas as pd
import yfinance as yf

END_DATE = dt.date(2025, 05, 30)   # or dt.date(2026, 12, 23)
DAYS_BACK = 500              # calendar days
RATIO = 5                    # volume / average volume
RECENT = 5                   # spike within last N sessions (1 = latest day only)
MIN_AVG_VOL = 0              # e.g. 50000 to drop thin stocks
MIN_SPIKE_CHANGE = 0         # drop spikes where price fell that day (percent)
BATCH = 100
OPEN_WHEN_DONE = True

os.chdir(Path(__file__).resolve().parent)   # Task Scheduler starts elsewhere

wb = openpyxl.load_workbook("DEC.xlsx", read_only=True)
symbols = [str(r[0]).strip() for r in wb.worksheets[0].iter_rows(
    min_row=3, min_col=2, max_col=2, values_only=True) if r[0]]


def analyse(symbol, df):
    df = df[["Close", "Volume"]].dropna()
    df = df[df["Volume"] > 0]
    if df.empty:
        return None
    close, volume = df["Close"], df["Volume"]
    ratio = volume / volume.mean()
    hits = [i for i, x in enumerate(ratio) if x > RATIO]
    row = {"Symbol": symbol, "Latest date": df.index[-1].date(),
           "Close": round(float(close.iloc[-1]), 2), "Volume": int(volume.iloc[-1]),
           "Avg volume": round(float(volume.mean())),
           "Latest ratio": round(float(ratio.iloc[-1]), 2),
           "Max ratio": round(float(ratio.max()), 2), "Days above limit": len(hits),
           "Above 50-day average?": "Yes" if close.iloc[-1] > close.tail(50).mean() else "No"}
    if hits:
        i = hits[-1]
        row["Last spike date"] = df.index[i].date()
        row["Spike day ratio"] = round(float(ratio.iloc[i]), 2)
        row["Sessions since spike"] = len(df) - 1 - i
        row["Spike day price change %"] = round(float(close.iloc[i] / close.iloc[i - 1] - 1) * 100, 4) if i else None
        row["Price change since spike %"] = round(float(close.iloc[-1] / close.iloc[i] - 1) * 100, 1)
    return row


results, missing = [], []
start = END_DATE - dt.timedelta(days=DAYS_BACK)
for n in range(0, len(symbols), BATCH):
    group = symbols[n:n + BATCH]
    print(f"Downloading {n + 1}-{n + len(group)} of {len(symbols)}")
    try:
        data = yf.download([s + ".NS" for s in group], start=start,
                           end=END_DATE + dt.timedelta(days=1), group_by="ticker",
                           auto_adjust=False, progress=False, threads=True)
    except Exception as e:
        print("  batch failed:", e)
        missing += group
        continue
    for s in group:
        try:
            row = analyse(s, data[s + ".NS"])
        except KeyError:
            row = None
        if row:
            results.append(row)
        else:
            missing.append(s)
    time.sleep(1)

if not results:
    raise SystemExit("No data downloaded. Check your internet connection and run: pip install -U yfinance")

columns = ["Symbol", "Latest date", "Close", "Volume", "Avg volume", "Latest ratio", "Max ratio",
           "Days above limit", "Last spike date", "Spike day ratio", "Sessions since spike",
           "Spike day price change %", "Price change since spike %", "Above 50-day average?"]
all_stocks = pd.DataFrame(results).reindex(columns=columns)
short = all_stocks[(all_stocks["Sessions since spike"] < RECENT) &
                   (all_stocks["Avg volume"] >= MIN_AVG_VOL) &
                   (all_stocks["Spike day price change %"] >= MIN_SPIKE_CHANGE)].sort_values("Spike day ratio", ascending=False)

folder = Path("results")
folder.mkdir(exist_ok=True)
name = folder / f"shortlist_{END_DATE:%Y-%m-%d}.xlsx"

# mark stocks that were not in the previous day's shortlist
older = sorted(p for p in folder.glob("shortlist_????-??-??.xlsx") if p.name < name.name)
short = short.copy()
if older:
    before = set(pd.read_excel(older[-1], sheet_name="Shortlist")["Symbol"].astype(str))
    short.insert(1, "New since last run", ["Yes" if x not in before else "" for x in short["Symbol"]])
try:
    open(name, "ab").close()
    if name.stat().st_size == 0:
        name.unlink()
except PermissionError:     # today's file is already open in Excel
    name = folder / f"shortlist_{END_DATE:%Y-%m-%d}_{dt.datetime.now():%H%M}.xlsx"

with pd.ExcelWriter(name, engine="openpyxl") as out:
    short.to_excel(out, sheet_name="Shortlist", index=False)
    all_stocks.to_excel(out, sheet_name="All_Stocks", index=False)
    pd.DataFrame({"No data": missing}).to_excel(out, sheet_name="No_Data", index=False)
    for ws in out.book.worksheets:
        ws.freeze_panes = "B2"
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 18
print(f"{len(short)} stocks shortlisted, {len(missing)} without data. Saved {name}")
if OPEN_WHEN_DONE and hasattr(os, "startfile"):
    os.startfile(name.resolve())
