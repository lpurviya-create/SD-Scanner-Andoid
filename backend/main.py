# -*- coding: utf-8 -*-
"""Supply & Demand Scanner - API server for the Android app.

The scanner logic is the notebook v5.63 code (scanner_body.py), run as a background process.
This file only: (1) runs/cancels scans, (2) turns the Excel output into JSON rows,
(3) serves zones, stock detail and chart data to the app.
"""
import json
import math
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd
from fastapi import Depends, FastAPI, File, Header, HTTPException, Query, UploadFile

HERE = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("SD_DATA_DIR", HERE / "data")).resolve()
API_TOKEN = os.environ.get("SD_API_TOKEN", "")
DATA_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_XLSX = DATA_DIR / "demand_zones_output.xlsx"
ZONES_JSON = DATA_DIR / "zones.json"
TICKERS_CSV = DATA_DIR / "tickers.csv"
CACHE_DIR = DATA_DIR / "cache"
NIFTY500_URL = "https://archives.nseindia.com/content/indices/ind_nifty500list.csv"
IST = timezone(timedelta(hours=5, minutes=30))

TF_NAMES = {"D": "Daily", "W": "Weekly", "M": "Monthly", "Q": "Quarterly", "H": "Half-Yearly", "Y": "Yearly"}
DEMAND_SHEETS = {"D": "Daily_Zones", "W": "Weekly_Zones", "M": "Monthly_Zones",
                 "Q": "Quarterly_Zones", "H": "HalfYearly_Zones", "Y": "Yearly_Zones"}
SUPPLY_SHEETS = {"D": "Supply_Daily_Zones", "W": "Supply_Weekly_Zones", "M": "Supply_Monthly_Zones",
                 "Q": "Supply_Quarterly_Zones", "H": "Supply_HalfYearly_Zones", "Y": "Supply_Yearly_Zones"}
ZH_TF = {"DAILY": "D", "WEEKLY": "W", "MONTHLY": "M", "QUARTERLY": "Q", "HALF YEARLY": "H", "YEARLY": "Y",
         "15 MIN": "I15", "75 MIN": "I75", "125 MIN": "I125"}

app = FastAPI(title="Supply & Demand Scanner API", version="1.0")


# ----------------------------------------------------------------------------- auth
def auth(x_api_key: str = Header(default="")):
    if API_TOKEN and x_api_key != API_TOKEN:
        raise HTTPException(status_code=401, detail="Bad or missing API key")


# ----------------------------------------------------------------------------- state
_lock = threading.Lock()
JOB = {"state": "idle", "started": None, "finished": None, "log_tail": [], "error": None,
       "lines": 0, "last_line": "", "universe": None}
_proc: Optional[subprocess.Popen] = None
ZONES: list = []
META: dict = {"last_scan": None, "data_asof": None, "zone_count": 0}


def _load_zones():
    global ZONES, META
    if ZONES_JSON.exists():
        try:
            blob = json.loads(ZONES_JSON.read_text(encoding="utf-8"))
            ZONES, META = blob["zones"], blob["meta"]
        except Exception:
            ZONES, META = [], {"last_scan": None, "data_asof": None, "zone_count": 0}


_load_zones()


# ----------------------------------------------------------------------------- helpers
def _clean(v):
    if v is None:
        return None
    if isinstance(v, (np.bool_, bool)):
        return bool(v)
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (float, np.floating)):
        f = float(v)
        return None if (math.isnan(f) or math.isinf(f)) else round(f, 4)
    if isinstance(v, (pd.Timestamp, datetime)):
        return None if pd.isna(v) else v.strftime("%Y-%m-%d")
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v


def _row(rec: dict) -> dict:
    return {str(k): _clean(v) for k, v in rec.items()}


def _num(v):
    v = _clean(v)
    return v if isinstance(v, (int, float)) else None


def _sym(s) -> str:
    return str(s).strip()


def _ema_last(close: pd.Series, n: int) -> float:
    # identical rule to the notebook's _zh_ema
    if len(close) < max(5, n // 2):
        return float("nan")
    return float(close.ewm(span=n, adjust=False).mean().iloc[-1])


def _bias(close: pd.Series) -> str:
    # identical rule to the notebook's zh_bias_tag (EMA20 / EMA50 on the zone's own timeframe)
    c = close.dropna()
    f, s = _ema_last(c, 20), _ema_last(c, 50)
    if math.isnan(f) or math.isnan(s):
        return "NEUTRAL"
    last = float(c.iloc[-1])
    if last > s and f > s:
        return "BULLISH"
    if last < s and f < s:
        return "BEARISH"
    return "NEUTRAL"


def _load_pickle(name: str) -> dict:
    p = CACHE_DIR / name
    if not p.exists():
        return {}
    try:
        return pd.read_pickle(p)
    except Exception:
        return {}


def _tf_frame(symbol: str, tf: str, daily: dict, weekly: dict, monthly: dict) -> Optional[pd.DataFrame]:
    d = daily.get(symbol)
    if d is None or len(d) == 0:
        return None
    if tf == "D":
        return d
    if tf == "W":
        w = weekly.get(symbol)
        return w if w is not None and len(w) > 0 else _resample(d, "W-FRI")
    if tf == "M":
        m = monthly.get(symbol)
        return m if m is not None and len(m) > 0 else _resample(d, "MS")
    if tf == "Q":
        return _resample(d, "QS")
    return None


def _resample(d: pd.DataFrame, rule: str) -> pd.DataFrame:
    agg = {"Open": "first", "High": "max", "Low": "min", "Close": "last"}
    if "Volume" in d.columns:
        agg["Volume"] = "sum"
    return d.resample(rule).agg(agg).dropna(subset=["Close"])


# ----------------------------------------------------------------------------- parse scanner output
def parse_output() -> tuple:
    if not OUTPUT_XLSX.exists():
        raise RuntimeError("Scanner output file not found")
    book = pd.read_excel(OUTPUT_XLSX, sheet_name=None)
    daily = _load_pickle("daily_data_cache.pkl")
    weekly = _load_pickle("native_1wk_cache.pkl")
    monthly = _load_pickle("native_1mo_cache.pkl")
    bias_cache: dict = {}

    def bias_for(sym: str, tf: str):
        key = (sym, tf)
        if key not in bias_cache:
            fr = _tf_frame(sym, tf, daily, weekly, monthly)
            bias_cache[key] = _bias(fr["Close"]) if fr is not None else None
        return bias_cache[key]

    # ZoneHunter rows (status, position, touch count, bias, ERC grade) keyed by symbol+tf
    zh_rows = []
    zh = book.get("ZH_Zones")
    if zh is not None and "Stock Name" in zh.columns:
        for rec in zh.to_dict("records"):
            r = _row(rec)
            r["_tf"] = ZH_TF.get(str(r.get("TF Label", "")).upper())
            zh_rows.append(r)

    def match_zh(sym, tf, high, low):
        best = None
        for r in zh_rows:
            if r["_tf"] != tf or _sym(r.get("Stock Name")) != sym:
                continue
            zt, zb = _num(r.get("Zone Top")), _num(r.get("Zone Bottom"))
            if zt is None or zb is None or not high:
                continue
            if abs(zt - high) / high <= 0.01 and abs(zb - low) / max(low, 1e-9) <= 0.01:
                best = r
                break
        return best

    zones, used_zh = [], set()

    def add(side, tf, r, zhr):
        sym = _sym(r.get("Stock Name"))
        high, low = _num(r.get("Zone Top")), _num(r.get("Zone Bottom"))
        if not sym or high is None or low is None:
            return
        wick = str(r.get("Wick Touched", "")).strip().lower() == "yes"
        zid = f"{side[0]}|{sym}|{tf}|{round(high, 2)}|{round(low, 2)}"
        status = r.get("Status")
        z = {
            "id": zid, "side": side, "symbol": sym, "tf": tf, "tf_name": TF_NAMES.get(tf, tf),
            "cmp": _num(r.get("Current Price")), "high": high, "low": low,
            "dist": _num(r.get("Distance %")), "status": status,
            "fresh": ("Fresh (wick touched)" if wick else "Fresh") if side == "DEMAND" else
                     ("Fresh" if str(r.get("Status", "")) != "" else "-"),
            "touch": None, "priority": _num(r.get("Priority Score")), "stars": r.get("Priority Stars"),
            "strength": _num(r.get("Strength Score")), "book": _num(r.get("Book Total Score (/10)")),
            "seiden": _num(r.get("Seiden Total Score (/10)")), "trend": r.get("Final Trend Verdict"),
            "pattern": r.get("Zone Type"), "grade": None, "bias": None, "position": None,
            "consumed": None, "zh_status": None, "legout_date": None, "raw": r,
        }
        if zhr:
            z.update({"touch": zhr.get("Touch Count"), "grade": zhr.get("ERC Grade"),
                      "bias": zhr.get("Bias"), "position": zhr.get("Zone Position"),
                      "consumed": zhr.get("Zone Consumed % (wick)"), "zh_status": zhr.get("Status"),
                      "legout_date": zhr.get("Leg-Out Date"), "ema_confluence": zhr.get("EMA Confluence"),
                      "momentum": zhr.get("Momentum")})
        if side == "DEMAND" and "Wick Touched" not in r:   # ZoneHunter-only row (not in the fresh-only sheets)
            st = str(z.get("zh_status") or "").upper()
            z["fresh"] = "Breached" if "BREACH" in st else ("Tested" if (z.get("touch") or 0) else "Fresh")
        if z["bias"] is None:
            z["bias"] = bias_for(sym, tf)
        if z["grade"] in ("-", ""):
            z["grade"] = None
        zones.append(z)

    for tf, sheet in DEMAND_SHEETS.items():
        df = book.get(sheet)
        if df is None or "Stock Name" not in df.columns:
            continue
        for rec in df.to_dict("records"):
            r = _row(rec)
            sym, high, low = _sym(r.get("Stock Name")), _num(r.get("Zone Top")), _num(r.get("Zone Bottom"))
            zhr = match_zh(sym, tf, high, low) if high else None
            if zhr is not None:
                used_zh.add(id(zhr))
            add("DEMAND", tf, r, zhr)

    for tf, sheet in SUPPLY_SHEETS.items():
        df = book.get(sheet)
        if df is None or "Stock Name" not in df.columns:
            continue
        for rec in df.to_dict("records"):
            add("SUPPLY", tf, _row(rec), None)

    # ZoneHunter zones that the fresh-only per-TF sheets dropped (price inside / reacting / breached)
    for r in zh_rows:
        if id(r) in used_zh or r["_tf"] not in TF_NAMES:
            continue
        r2 = dict(r)
        r2["Distance %"] = r.get("Dist to Zone Top %")
        r2["Status"] = r.get("Status")
        add("DEMAND", r["_tf"], r2, r)

    # de-duplicate by id (keep the richer row = first)
    seen, uniq = set(), []
    for z in zones:
        if z["id"] in seen:
            continue
        seen.add(z["id"])
        uniq.append(z)

    asof = None
    dc = book.get("Data_Check")
    meta = {"last_scan": datetime.now(IST).strftime("%Y-%m-%d %H:%M IST"), "data_asof": asof,
            "zone_count": len(uniq),
            "demand": sum(1 for z in uniq if z["side"] == "DEMAND"),
            "supply": sum(1 for z in uniq if z["side"] == "SUPPLY"),
            "symbols": len({z["symbol"] for z in uniq})}
    return uniq, meta


# ----------------------------------------------------------------------------- scan job
def _universe_file() -> Path:
    try:
        req = urllib.request.Request(NIFTY500_URL, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=30) as r:
            data = r.read()
        if b"Symbol" in data[:400]:
            TICKERS_CSV.write_bytes(data)
            return TICKERS_CSV
    except Exception:
        pass
    if TICKERS_CSV.exists():
        return TICKERS_CSV
    shutil.copy(HERE / "tickers_sample.csv", TICKERS_CSV)
    return TICKERS_CSV


def _scan_thread(universe: Path):
    global _proc
    try:
        shutil.copy(HERE / "scanner_body.py", DATA_DIR / "scanner_body.py")
        env = os.environ.copy()
        env.update({"PYTHONUNBUFFERED": "1", "PYTHONIOENCODING": "utf-8"})
        _proc = subprocess.Popen([sys.executable, "scanner_body.py", str(universe)], cwd=str(DATA_DIR), env=env,
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                 text=True, encoding="utf-8", errors="replace")
        for line in _proc.stdout:
            line = line.rstrip()
            if not line:
                continue
            with _lock:
                JOB["lines"] += 1
                JOB["last_line"] = line[:200]
                JOB["log_tail"] = (JOB["log_tail"] + [line[:300]])[-40:]
        rc = _proc.wait()
        with _lock:
            cancelled = JOB["state"] == "cancelling"
        if cancelled:
            with _lock:
                JOB.update(state="cancelled", finished=time.time())
            return
        if rc != 0:
            raise RuntimeError(f"scanner exited with code {rc}")
        zones, meta = parse_output()
        ZONES_JSON.write_text(json.dumps({"zones": zones, "meta": meta}, ensure_ascii=False), encoding="utf-8")
        global ZONES, META
        ZONES, META = zones, meta
        with _lock:
            JOB.update(state="done", finished=time.time(), error=None)
    except Exception as e:  # noqa: BLE001
        with _lock:
            JOB.update(state="failed", finished=time.time(), error=str(e))
    finally:
        _proc = None


@app.get("/health")
def health():
    return {"ok": True, "time": datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S IST")}


@app.post("/scan/run", dependencies=[Depends(auth)])
def scan_run(refresh_universe: bool = True):
    with _lock:
        if JOB["state"] in ("running", "cancelling"):
            raise HTTPException(409, "A scan is already running")
        JOB.update(state="running", started=time.time(), finished=None, error=None, log_tail=[], lines=0,
                   last_line="starting...")
    universe = _universe_file() if refresh_universe else (TICKERS_CSV if TICKERS_CSV.exists() else _universe_file())
    with _lock:
        JOB["universe"] = universe.name
    threading.Thread(target=_scan_thread, args=(universe,), daemon=True).start()
    return {"started": True}


@app.get("/scan/status", dependencies=[Depends(auth)])
def scan_status():
    with _lock:
        j = dict(JOB)
    j["elapsed_sec"] = int((j["finished"] or time.time()) - j["started"]) if j["started"] else 0
    j["meta"] = META
    return j


@app.post("/scan/cancel", dependencies=[Depends(auth)])
def scan_cancel():
    with _lock:
        if JOB["state"] != "running" or _proc is None:
            raise HTTPException(409, "No running scan")
        JOB["state"] = "cancelling"
    _proc.terminate()
    return {"cancelling": True}


@app.get("/scan/last", dependencies=[Depends(auth)])
def scan_last():
    return META


@app.post("/universe", dependencies=[Depends(auth)])
async def upload_universe(file: UploadFile = File(...)):
    TICKERS_CSV.write_bytes(await file.read())
    return {"saved": TICKERS_CSV.name}


# ----------------------------------------------------------------------------- zones
SORTABLE = {"priority", "dist", "cmp", "strength", "book", "seiden", "touch", "symbol", "tf", "high", "low"}


def _list_view(z: dict) -> dict:
    return {k: v for k, v in z.items() if k != "raw"}


@app.get("/zones", dependencies=[Depends(auth)])
def zones(side: Optional[str] = None, tf: Optional[str] = None, q: Optional[str] = None,
          grade: Optional[str] = None, bias: Optional[str] = None, status: Optional[str] = None,
          fresh_only: bool = False, min_priority: Optional[float] = None,
          max_distance: Optional[float] = None, sort: str = "priority", order: str = "desc",
          limit: int = Query(200, le=1000), offset: int = 0):
    items = ZONES
    if side:
        items = [z for z in items if z["side"] == side.upper()]
    if tf:
        tfs = {t.strip().upper() for t in tf.split(",")}
        items = [z for z in items if z["tf"] in tfs]
    if q:
        items = [z for z in items if q.upper() in z["symbol"].upper()]
    if grade:
        items = [z for z in items if z.get("grade") and grade.upper() in str(z["grade"]).upper()]
    if bias:
        items = [z for z in items if (z.get("bias") or "").upper() == bias.upper()]
    if status:
        items = [z for z in items if status.upper() in str(z.get("zh_status") or z.get("status") or "").upper()]
    if fresh_only:
        items = [z for z in items if str(z.get("fresh", "")).startswith("Fresh")]
    if min_priority is not None:
        items = [z for z in items if (z.get("priority") or 0) >= min_priority]
    if max_distance is not None:
        items = [z for z in items if z.get("dist") is not None and abs(z["dist"]) <= max_distance]
    if sort not in SORTABLE:
        sort = "priority"
    rev = order.lower() != "asc"

    def val(z):
        v = z.get(sort)
        return abs(v) if (sort == "dist" and v is not None) else v

    if sort in ("symbol", "tf"):
        items = sorted(items, key=lambda z: str(z.get(sort) or ""), reverse=rev)
    else:
        have = sorted([z for z in items if val(z) is not None], key=val, reverse=rev)
        items = have + [z for z in items if val(z) is None]
    total = len(items)
    return {"total": total, "items": [_list_view(z) for z in items[offset:offset + limit]], "meta": META}


@app.get("/zones/detail", dependencies=[Depends(auth)])
def zone_detail(id: str):
    for z in ZONES:
        if z["id"] == id:
            return z
    raise HTTPException(404, "Zone not found (scan again?)")


@app.get("/dashboard", dependencies=[Depends(auth)])
def dashboard():
    by_tf = {}
    for z in ZONES:
        by_tf.setdefault(z["tf"], {"DEMAND": 0, "SUPPLY": 0})[z["side"]] += 1
    status = {}
    for z in ZONES:
        s = z.get("zh_status") or z.get("status") or "-"
        status[s] = status.get(s, 0) + 1
    top = sorted([z for z in ZONES if z["side"] == "DEMAND" and z.get("priority") is not None],
                 key=lambda z: -z["priority"])[:10]
    return {"meta": META, "by_tf": by_tf, "by_status": status, "top_demand": [_list_view(z) for z in top],
            "job": scan_status()}


# ----------------------------------------------------------------------------- stocks
@app.get("/stocks/search", dependencies=[Depends(auth)])
def stock_search(q: str = ""):
    syms = {}
    for z in ZONES:
        syms.setdefault(z["symbol"], 0)
        syms[z["symbol"]] += 1
    daily = _load_pickle("daily_data_cache.pkl")
    out = []
    for s in sorted(set(syms) | set(daily)):
        if q.upper() in s.upper():
            out.append({"symbol": s, "zones": syms.get(s, 0)})
    return out[:60]


@app.get("/stocks/detail", dependencies=[Depends(auth)])
def stock_detail(symbol: str):
    zs = [_list_view(z) for z in ZONES if z["symbol"] == symbol]
    daily = _load_pickle("daily_data_cache.pkl")
    d = daily.get(symbol)
    cmp_ = float(d["Close"].iloc[-1]) if d is not None and len(d) else (zs[0]["cmp"] if zs else None)
    verdicts = {}
    for z in ZONES:
        if z["symbol"] == symbol and z.get("trend"):
            verdicts[z["tf"]] = z["trend"]
    return {"symbol": symbol, "cmp": cmp_, "zones": zs, "trend_by_tf": verdicts}


@app.get("/stocks/chart", dependencies=[Depends(auth)])
def stock_chart(symbol: str, tf: str = "D", bars: int = 400):
    tf = tf.upper()
    daily, weekly, monthly = (_load_pickle("daily_data_cache.pkl"), _load_pickle("native_1wk_cache.pkl"),
                              _load_pickle("native_1mo_cache.pkl"))
    fr = _tf_frame(symbol, tf, daily, weekly, monthly)
    if fr is None or len(fr) == 0:
        raise HTTPException(404, "No price data for this symbol/timeframe")
    fr = fr.dropna(subset=["Close"])
    ema20 = fr["Close"].ewm(span=20, adjust=False).mean()
    ema50 = fr["Close"].ewm(span=50, adjust=False).mean()
    tail = fr.tail(bars)
    candles, volume, e20, e50 = [], [], [], []
    for ts, row in tail.iterrows():
        t = pd.Timestamp(ts).strftime("%Y-%m-%d")
        candles.append({"time": t, "open": round(float(row["Open"]), 2), "high": round(float(row["High"]), 2),
                        "low": round(float(row["Low"]), 2), "close": round(float(row["Close"]), 2)})
        if "Volume" in tail.columns and not pd.isna(row["Volume"]):
            volume.append({"time": t, "value": float(row["Volume"]),
                           "color": "#26a69a55" if row["Close"] >= row["Open"] else "#ef535055"})
        e20.append({"time": t, "value": round(float(ema20.loc[ts]), 2)})
        e50.append({"time": t, "value": round(float(ema50.loc[ts]), 2)})
    zl = [{"id": z["id"], "side": z["side"], "tf": z["tf"], "high": z["high"], "low": z["low"],
           "grade": z.get("grade"), "priority": z.get("priority"), "fresh": z.get("fresh"),
           "status": z.get("zh_status") or z.get("status"), "from": z.get("legout_date")}
          for z in ZONES if z["symbol"] == symbol]
    return {"symbol": symbol, "tf": tf, "cmp": candles[-1]["close"], "candles": candles, "volume": volume,
            "ema20": e20, "ema50": e50, "zones": zl}
