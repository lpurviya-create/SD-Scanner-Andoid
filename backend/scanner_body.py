# -*- coding: utf-8 -*-
"""NSE Multi-Timeframe Demand Zone Scanner v5.63 -- desktop/.exe build.
All scanner logic is the notebook's code, cell by cell, unchanged (tests and the Colab-only
cells removed). Run:  python NSE_Scanner.py [tickers.csv]   or double-click NSE_Scanner.exe
"""
import sys, os, traceback

# ======================= NOTEBOOK CELL 3 =======================
import time
import logging
import copy
from dataclasses import dataclass, field
from typing import Optional, List, Dict, Tuple

import numpy as np
import pandas as pd

try:
    import yfinance as yf
except ImportError:
    raise ImportError("yfinance not installed. Re-run the install cell above.")

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule, ColorScaleRule
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger("demand_zone_scanner")

print("Imports OK. yfinance version:", yf.__version__)


# ═══════════════════════════════════════════════════════════════════════════
# v5.60: IST (India) clock helpers -- the scanner must NEVER depend on the PC's own
# timezone/clock (a Windows .exe on a PC set to another timezone / wrong date gave
# wrong 'today' -> wrong end-date, stale/future bars, wrong CMP date).
# Fixed UTC+5:30 offset: no tzdata/zoneinfo needed inside a PyInstaller .exe.
# ═══════════════════════════════════════════════════════════════════════════
import os
import sys
from datetime import datetime, timezone, timedelta

IST = timezone(timedelta(hours=5, minutes=30))


def market_now() -> datetime:
    """Current time in India (IST), independent of the local PC timezone."""
    return datetime.now(timezone.utc).astimezone(IST)


def market_today() -> pd.Timestamp:
    """Today's DATE in India as a tz-naive Timestamp (00:00)."""
    return pd.Timestamp(market_now().date())


def market_status_line(now: Optional[datetime] = None) -> str:
    now = now or market_now()
    wd, hm = now.weekday(), now.hour * 60 + now.minute
    if wd >= 5:
        return f"CLOSED (weekend) - CMP = last Friday close | IST {now:%d-%b-%Y %H:%M}"
    if hm < 9 * 60 + 15:
        return f"PRE-OPEN - CMP = previous session close | IST {now:%d-%b-%Y %H:%M}"
    if hm <= 15 * 60 + 30:
        return f"OPEN - CMP is the LIVE/delayed last price of today | IST {now:%d-%b-%Y %H:%M}"
    return f"CLOSED - CMP = today's close | IST {now:%d-%b-%Y %H:%M}"


def expected_last_session(now: Optional[datetime] = None) -> pd.Timestamp:
    """Latest weekday whose candle should exist (holidays not modelled -> use with a tolerance)."""
    now = now or market_now()
    d = pd.Timestamp(now.date())
    if now.weekday() < 5 and (now.hour * 60 + now.minute) < 9 * 60 + 15:
        d -= pd.Timedelta(days=1)
    while d.weekday() >= 5:
        d -= pd.Timedelta(days=1)
    return d


# ======================= NOTEBOOK CELL 5 =======================
def _default_cache_dir() -> str:
    """v5.60: cache folder is anchored next to the .exe (frozen build) or the working folder, so the
    .exe no longer reads/writes a different 'cache' folder depending on where it was double-clicked from."""
    base = os.path.dirname(os.path.abspath(sys.executable)) if getattr(sys, "frozen", False) else os.getcwd()
    return os.path.join(base, "cache")


@dataclass
class Config:
    # --- Input ---
    csv_path: str = "tickers.csv"
    ticker_column: str = "Ticker"

    # --- Data fetch ---
    use_max_history: bool = True
    years_of_history: int = 25
    batch_size: int = 50   # PERF-4: bumped back up — bigger batches = fewer sequential round-trips
    max_retries: int = 3
    # v5.59: yfinance multi-ticker downloads with threads=True can mix up / drop rows between
    # tickers (-> wrong CMP for some stocks). Default OFF = correct but a bit slower.
    yf_threads: bool = False
    # v5.59: a cached ticker is re-validated against fresh Yahoo data on every run; if its
    # overlapping closes differ by more than this % (split / bonus / corrupted cache) it is re-downloaded in full.
    cache_mismatch_pct: float = 2.0
    retry_sleep_seconds: float = 3.0   # PERF-4: was 5.0
    inter_batch_sleep_seconds: float = 0.3   # PERF-4: was 1.0

    # --- Timeframes scanned ---
    timeframes: list = field(default_factory=lambda: ["D", "W", "M", "Q", "H", "Y"])
    tf_sheet_names: dict = field(default_factory=lambda: {
        "D": "Daily_Zones", "W": "Weekly_Zones", "M": "Monthly_Zones",
        "Q": "Quarterly_Zones", "H": "HalfYearly_Zones", "Y": "Yearly_Zones",
    })
    tf_full_names: dict = field(default_factory=lambda: {
        "D": "Daily", "W": "Weekly", "M": "Monthly",
        "Q": "Quarterly", "H": "Half-Yearly", "Y": "Yearly",
    })
    tf_rank: list = field(default_factory=lambda: ["D", "W", "M", "Q", "H", "Y"])

    # --- Base pattern detection: TIGHT BASE ONLY (1-4 candles) ---
    min_base_bars: int = 1
    max_base_bars: int = 4
    base_compression_pct: float = 0.5

    # ── FIX 4 (v5.33 REVISED): HTF base-candle body/range thresholds ──
    # v5.33: Q=0.60, H=0.55, Y=0.50 (was Q:0.90/H:0.92/Y:0.95 — far too high).
    # The old values let big trending candles pass as "base", corrupting zone
    # placement. New values still allow looser bases than D/W/M (0.70 default)
    # but reject obvious trending candles.
    # D/W/M stay at default 0.7 — unchanged.
    # v5.33 FIX: base_candle_body_ratio thresholds were WAY too high (Q:0.90,
    # H:0.92, Y:0.95), meaning almost every candle qualified as a "base" —
    # including big 30%+ trending candles. This caused the scanner to pick the
    # WRONG candle as the base and produce zones at incorrect price levels.
    # Lowered to levels that only genuine consolidation candles (body/range
    # below ~50-60%) qualify, matching the D/W/M default of 0.70 more closely
    # while still allowing slightly looser bases on higher timeframes.
    base_candle_body_ratio_by_tf: dict = field(default_factory=lambda: {
        "Q": 0.60, "H": 0.55, "Y": 0.50
    })
    base_candle_body_ratio_default: float = 0.7   # D / W / M

    # --- Displacement / leg-out ---
    legout_lookahead_bars_by_tf: dict = field(default_factory=lambda: {
        "D": 3, "W": 3, "M": 3, "Q": 5, "H": 4, "Y": 4
    })
    legout_lookahead_bars: int = 3   # backward-compat scalar

    # ── FIX 5: min displacement — realistic thresholds per TF ────────────────
    # Y:25% (was 35%), H:22% (was 28%), Q:20% (was 25%).
    # D/W/M unchanged.
    min_displacement_pct_by_tf: dict = field(default_factory=lambda: {
        "D": 6.0, "W": 12.0, "M": 20.0, "Q": 20.0, "H": 22.0, "Y": 25.0
    })
    displacement_cap_pct_by_tf: dict = field(default_factory=lambda: {
        "D": 25.0, "W": 40.0, "M": 60.0, "Q": 70.0, "H": 80.0, "Y": 100.0
    })

    # ── FIX 6: min body-to-range ratio per TF ────────────────────────────────
    # Y:0.35, H:0.38, Q:0.42 — aggregated HTF candles naturally have lower ratios.
    # D/W/M still use min_body_to_range_ratio = 0.55 (unchanged).
    min_body_to_range_ratio: float = 0.55         # D / W / M default
    min_body_ratio_by_tf: dict = field(default_factory=lambda: {
        "D": 0.55, "W": 0.55, "M": 0.55,
        "Q": 0.42, "H": 0.38, "Y": 0.35,
    })

    marubozu_body_ratio: float = 0.85

    # --- Single-candle explosive override ---
    single_candle_explosive_pct: float = 15.0
    single_candle_min_quality: float = 0.60

    # ── v4.7: Aggregate (multi-candle) leg-out for Q/H/Y ─────────────────────
    # A single HTF candle's body/range ratio is a poor leg-out test: institutional
    # order-slicing spreads the mark-up over several bars, and intra-period wicks
    # (profit-taking, macro/earnings noise) shrink any one bar's body even during a
    # genuine breakout. `_measure_legout_arr` already tracks a *per-candle average*
    # body ratio across the lookahead window (existing FIX 6 path) — this adds a
    # second, independent qualifying path: treat the whole lookahead block as one
    # aggregate candle (block Open -> block Close, over block High/Low) and require
    # a minimum fraction of bars in that block to close green, so a wick-heavy but
    # genuinely directional mark-up still qualifies without loosening D/W/M at all.
    legout_aggregate_ratio_tfs: list = field(default_factory=lambda: ["Q", "H", "Y"])
    legout_directional_theta_by_tf: dict = field(default_factory=lambda: {
        "Q": 0.66, "H": 0.66, "Y": 0.66   # >=2/3 of bars in the block must close green
    })
    score_weight_aggregate_legout: float = 9.0   # was 6.0 -- volume weight removed, redirected here

    # --- Gap-Up Leg-Out ---
    gap_up_legout_bonus: float = 10.0

    # --- HTF Leg-Out -> Daily Base Lookup ---
    # v5.3.4 FIX (explicit requirement): a zone's leg-out / base must be judged
    # ONLY on its own timeframe's candles -- Monthly with Monthly, Quarterly
    # with Quarterly, Half-Yearly with Half-Yearly, Yearly with Yearly.
    # Never borrow another timeframe's candles to build or re-shape a zone.
    # This used to be ["M","Q","H","Y"], pulling in a separate Daily-timeframe
    # zone for every HTF zone -- disabled entirely so nothing crosses timeframes.
    htf_daily_base_lookup_tfs: list = field(default_factory=lambda: [])
    htf_daily_lookup_window: int = 63
    htf_daily_min_displacement_pct: float = 6.0

    # --- Zone geometry ---
    max_zone_width_pct: float = 12.0   # D/W fallback only (backward-compat)
    # FIX 9 (v4.6): per-TF width cap — HTF candles are naturally far wider than
    # daily/weekly ones, so a flat 12% cap was silently deleting almost all
    # Quarterly/Half-Yearly/Yearly zones before scoring. Caps below are sized
    # from empirical bar-width distributions per timeframe (~p75-p80):
    # tight enough to still reject sloppy wide bases, loose enough that a real
    # 1-4 candle tight base on that timeframe can survive.
    max_zone_width_pct_by_tf: dict = field(default_factory=lambda: {
        "D": 12.0, "W": 14.0, "M": 16.0, "Q": 24.0, "H": 32.0, "Y": 42.0
    })
    price_round_decimals: int = 2

    # ── FIX 3: Freshness — D/W/M strict wick, Q/H/Y close-based only ─────────
    only_fresh_zones: bool = True
    # Q/H/Y: close-based (wick touches too common over many years)
    # v5.3.6 REVERT (user confirmed): body/close-based freshness for ALL
    # timeframes is correct and intentional -- a zone should only be marked
    # tested when price's BODY (not a bare wick) touches it. v5.3.5's wick-
    # based revert for W/M was wrong and is undone here. See v5.3.6 fix below
    # in evaluate_freshness() for the real bug: "body touch" must mean the
    # candle's full body RANGE overlapping the zone, not just the Close point
    # landing inside it.
    htf_close_based_freshness_tfs: list = field(default_factory=lambda: ["D", "W", "M", "Q", "H", "Y"])

    # v5.3.2 FIX: proximal for D/W/M = base candle BODY high (max(Open,Close)),
    # not wick high. Institutional body-marking convention: on lower TFs the
    # wick above the base is noise/liquidity-grab, not real supply/demand.
    # Q/H/Y KEEP wick-based proximal (FIX 2) — HTF wicks are real, multi-week
    # accumulation and wick-based proximal was specifically needed there to
    # stop HTF zones undershooting.
    proximal_body_based_tfs: list = field(default_factory=lambda: ["D", "W", "M"])

    # ── FIX 1: Distance bands per TF ─────────────────────────────────────────
    # D/W = 15% max.  M = 30%.  Q = 40%.  H = 50%.  Y = 60%.
    # near / approaching stay the same; only far_max changes per TF.
    # v5.60 BEST SETTINGS: 0-8% actionable band. 0-2% NEAR (alert/entry), 2-5% APPROACHING (watchlist),
    # 5-8% FAR AWAY (= "WATCH" in the v5.60 sheets). near_min_pct=0 so a "touch and rocket" zone is not missed.
    # (old v5.59 values: near_min 0.5, near_max 3, approaching_max 8, far_max D/W 15 / M 30 / Q 40 / H 50 / Y 60)
    near_min_pct: float = 0.0
    near_max_pct: float = 2.0
    approaching_max_pct: float = 5.0
    far_max_pct: float = 8.0          # default for every TF
    far_max_pct_by_tf: dict = field(default_factory=lambda: {
        "D": 8.0, "W": 8.0, "M": 8.0,
        "Q": 8.0, "H": 8.0, "Y": 8.0,
    })
    exclude_outside_bands: bool = True

    # --- Nested / confluence ---
    overlap_threshold_pct: float = 60.0

    # --- Strength Score weights (sum to 100) ---
    score_weight_displacement: float = 45.0
    score_weight_candle_quality: float = 30.0
    score_weight_base_tightness: float = 15.0
    score_weight_profit_vacuum: float = 10.0
    htf_strength_bonus: dict = field(default_factory=lambda: {
        "D": 0.0, "W": 4.0, "M": 8.0, "Q": 11.0, "H": 14.0, "Y": 17.0
    })
    score_weight_explosive_candle: float = 12.0  # was 8.0 -- volume weight removed, redirected here
    score_weight_daily_refined: float = 5.0

    # --- Dedup ---
    keep_best_n_per_symbol_per_tf: int = 3

    # --- Output ---
    output_path: str = "demand_zones_output.xlsx"

    # --- v5.10: Calendar-year resampling (Jan->Dec) ---
    # Switched OFF fiscal (Apr->Mar) alignment per user request: Half-Yearly
    # and Yearly bars now use plain calendar boundaries -- Half-Yearly ends
    # Jun30/Dec31 (H1=Jan-Jun, H2=Jul-Dec), Yearly ends Dec31 (Jan-Dec).
    # Quarterly was already calendar-aligned (Mar/Jun/Sep/Dec ends) -- no
    # change there either way. resample_fiscal() (Section 5) is kept in the
    # notebook but unused while this flag is False; flip back to True to
    # restore Apr->Mar fiscal-year bars.
    use_fiscal_calendar: bool = False

    # --- v5.1 FIX: HTF distance-exclusion was killing valid old zones ---
    # exclude_outside_bands used to apply the SAME far_max_pct_by_tf cutoff to
    # every TF. A Yearly zone from 3-4 years ago is often 100-300% below
    # current price on a stock that has run up hard since -- that's not a bad
    # zone, it's just old. Excluding it throws away genuine long-term S/D
    # data. D/W stay strict (near-term trade zones must be within reach);
    # M/Q/H/Y are kept regardless of distance so they still show up as
    # reference zones.
    exclude_outside_bands_by_tf: dict = field(default_factory=lambda: {
        "D": True, "W": True, "M": True, "Q": True, "H": True, "Y": True
    })
    # v5.1.1 REVERT: user wants NEAR zones only across every timeframe (paas
    # wale zones), not old far-away reference zones cluttering the sheets.
    # far_max_pct_by_tf (D/W:15%, M:30%, Q:40%, H:50%, Y:60%) already does the
    # right per-TF distance tiering -- the earlier idea of exempting M/Q/H/Y
    # from exclusion entirely was wrong for this use case. Set any of these to
    # False yourself if you ever want a specific TF to show far/reference
    # zones again.

    # --- v5.1 FIX: HTF daily-refinement lookback window was one-size-fits-all ---
    # 63 bars (~3 months) is fine for Monthly zones but far too short to find
    # a matching daily base under a Yearly/Half-Yearly/Quarterly leg-out,
    # whose base can form over many months. Per-TF window replaces the flat
    # constant (cfg.htf_daily_lookup_window stays as the fallback default).
    htf_daily_lookup_window_by_tf: dict = field(default_factory=lambda: {
        "M": 63, "Q": 126, "H": 180, "Y": 252
    })

    # --- v5.1: EMA trend context (informational tag, not a filter) ---
    ema_periods: list = field(default_factory=lambda: [50, 200])

    # --- v5.1: Multi-timeframe confluence score boost ---
    # A D/W/M zone that overlaps a higher-TF zone (>= overlap_threshold_pct)
    # is a materially higher-probability zone -- the nested/confluence sheets
    # already surfaced this as a *report*; this adds the same signal as a
    # *score bonus* + tag directly on the zone row so it's visible/sortable
    # in the main per-TF sheets too.
    confluence_score_bonus: float = 8.0

    # --- PERF-2/3: fetch caching ---
    cache_dir: str = field(default_factory=_default_cache_dir)   # v5.60: absolute, exe-safe
    cache_file: str = "daily_data_cache.pkl"
    force_refetch: bool = False   # set True to ignore cache and re-download everything

    # --- v5.16: Cross-Timeframe HTF Influence Engine ────────────────────────
    # User's rule: a lower-TF demand zone sitting under a still-unbroken HIGHER
    # TF demand zone (price has already escaped that HTF zone upward) is real
    # institutional support underneath -- even a comparatively "weak" lower-TF
    # zone earns a score bonus for that context (can decide keep_best survival).
    # Mirror case: a lower-TF demand zone sitting under a HIGHER TF supply zone
    # that price recently tested and got rejected back out of is under real
    # overhead pressure -- flagged + penalised (never silently deleted, since
    # this is a risk flag / "may break", not a certainty).
    enable_htf_influence: bool = True
    htf_demand_support_bonus: float = 8.0
    htf_supply_pressure_penalty: float = 8.0
    htf_supply_rejection_lookback_bars: int = 5
    htf_near_zone_pct: float = 3.0   # v5.20: "within X%" threshold for flagging proximity to a higher-TF demand zone
    swing_strength: int = 2          # v5.21: candles required on each side to confirm a swing high/low

    # --- v5.22: Polarity Flip (old resistance -> new demand zone) ------------
    enable_polarity_flip_detection: bool = True
    polarity_flip_tolerance_pct: float = 3.0   # zone top must sit within this %% of the old broken high
    score_weight_polarity_flip: float = 6.0

    # --- v5.16: Break of Structure (BOS) -------------------------------------
    # A demand zone whose leg-out CLOSED above the highest High made in the
    # `bos_lookback_bars` bars right before its base formed -- i.e. the leg-out
    # broke the prior swing-high structure, not just its own base. A BOS zone
    # stays powerful regardless of HTF context and gets its own score bonus.
    enable_bos_detection: bool = True
    bos_lookback_bars: int = 20
    score_weight_bos_zone: float = 10.0

    # --- v5.9: measure_total_rally() stops the rally leg at the first RED
    # candle (Close < Open) after the breakout, or at zone-retest -- whichever
    # comes first. No config knob needed; this is a literal candle-color rule,
    # not a tunable threshold. (Replaces the v5.8 50%-retracement guard, which
    # still let slow grinding rallies run for 100s of candles.)
    # --- v5.19: Priority Watchlist Engine (user's 100-pt daily-monitoring score) ---
    # Deliberately separate from Strength Score / Book Score -- this answers
    # one narrow question: "which handful of zones out of 750 stocks actually
    # deserve a look TODAY?" Points sum to 100 by construction.
    priority_pts_wick_untouched: float = 30.0
    priority_pts_fresh: float = 20.0
    priority_pts_legout: float = 20.0
    priority_legout_min_pct: float = 5.0        # "Leg-out > 5%"
    # v5.19.2 (user request): volume-based check replaced with rally-
    # CONTINUATION quality -- how far price actually ran away from the base
    # (total_rally_pct), with big/explosive candles, or a gap-up leg-out.
    # Any ONE of the three qualifies (it's an "or", not all three required).
    priority_pts_rally_continuation: float = 15.0
    priority_rally_min_pct: float = 10.0        # base -> actual peak, not just the leg-out bar
    priority_pts_tight_base: float = 10.0
    priority_tight_base_max_bars: int = 3       # "Base 1-3 candles"
    priority_pts_low_atr: float = 5.0
    priority_low_atr_pct: float = 5.0           # "ATR Risk < 5%"
    priority_atr_period: int = 14
    # Level 3: final watchlist keeps only score >= this, capped at max_rows,
    # one (best) zone per symbol -- "out of 750 stocks, usually 10-20 survive".
    priority_watchlist_min_score: float = 85.0
    priority_watchlist_max_rows: int = 20

    # --- v5.23: Own-TF Trend Gate + Top-Down (D/W/M) Alignment + 52-Week-High scan ---
    # User's course notes (GTF Trading-in-the-Zone) + two live losing trades (INOXWIND,
    # ASIANTILES weekly demand zones) both confirmed the same gap: Final Trend Verdict /
    # Type1-Type2 were computed but never actually GATED anything -- a demand zone sitting
    # inside its OWN confirmed downtrend could still score 85-100 and land in the Watchlist.
    enable_trend_gate: bool = True
    # A demand zone whose OWN timeframe Final Trend Verdict == "DOWNTREND (confirmed)" gets
    # its Priority Score hard-capped here (never fully zeroed -- a confirmed BOS zone, which
    # already proved it can break structure, is exempt from the cap entirely).
    trend_gate_downtrend_score_cap: float = 25.0

    # --- v5.23: Top-Down 3-Screen Alignment (Daily + Weekly + Monthly agree) ---
    # Course rule: "3 charts side-by-side (Daily/Weekly/Monthly), verify trend instantly
    # instead of flipping back and forth." ALIGNED-UPTREND only when all three TFs' own
    # Final Trend Verdict agree bullish -- earns a bonus on top of the normal 100-pt score.
    priority_pts_topdown_bonus: float = 10.0

    # --- v5.23: 52-Week-High proximity ("Buy on Dips" scan) ---
    # Course rule: scan for stocks near their 52-week high -- these usually already carry
    # strong Daily/Weekly/Monthly uptrends, making pullbacks into fresh demand zones the
    # highest-probability "buy on dip" setups rather than falling-knife counter-trend bets.
    near_52wk_high_pct: float = 10.0
    week52_lookback_weeks: int = 52   # v5.31 FIX: calendar weeks (52*7 days back from latest bar), not a 252-trading-day approximation

    # --- v5.24: 52-Week-High "Buy on Dip" scan restricted to Daily + Weekly only ---
    # User request: Quarterly (and other HTF) zones were showing up in the
    # TopDown_BuyOnDip sheet; only near-term Daily/Weekly demand zones belong there.
    near_52wk_high_tfs: list = field(default_factory=lambda: ["D", "W"])

    # --- v5.24: "Strong Move" blue flag ---
    # User request (Hinglish): stocks with a genuinely big move -- Daily leg >15%,
    # Weekly leg >25% -- should be visually called out (blue) in the output.
    # Measured off Total Rally % (zone bottom -> swing high, v5.24 fix below),
    # per-timeframe; only Daily/Weekly have a defined threshold (per user's ask) --
    # any TF not listed here is never flagged.
    strong_move_min_pct_by_tf: dict = field(default_factory=lambda: {"D": 15.0, "W": 25.0})
    strong_move_fill_hex: str = "FF3399FF"   # blue

    # --- v5.27: Trend-Strength Filter (3-Month / 6-Month / 52-Week High Proximity) ---
    # Research question: "should Daily/Weekly Demand Zones get a trend-strength filter --
    # stock making/near a 3M High, 6M High, and 52W High?" Answer: yes, but as an ADDITIVE
    # SCORE BONUS, not a mandatory gate (see v5.27 changelog for the full reasoning). This
    # is deliberately SEPARATE from the v5.23 near_52wk_high_pct / week52_lookback_weeks /
    # near_52wk_high_tfs fields above -- those still drive the existing TopDown_BuyOnDip
    # sheet exactly as before and are left untouched.
    trend_strength_tfs: list = field(default_factory=lambda: ["D", "W"])
    # near_pct = max %% BELOW the rolling high that still counts as "near" for that window.
    # Widens for longer lookbacks -- more time = more legitimate room for a healthy pullback.
    # A stock that has ALREADY made a fresh high (negative distance) also still qualifies --
    # "near" is deliberately not lower-bounded at 0%%.
    trend_strength_windows: dict = field(default_factory=lambda: {
        "3M":  {"months": 3, "near_pct": 6.0},   # v5.31: calendar months, not a 63-trading-day approximation
        "6M":  {"months": 6, "near_pct": 10.0},  # v5.31: calendar months, not a 126-trading-day approximation
        "52W": {"weeks": 52, "near_pct": 12.0},  # v5.31: calendar weeks, not a 252-trading-day approximation
    })
    # Full bonus only when the stock is "near" on all 3 windows at once; 1/3 or 2/3 windows
    # earn a proportional slice. Kept modest -- same order of magnitude as
    # htf_demand_support_bonus / score_weight_bos_zone -- so it nudges ranking without
    # dominating displacement/quality/tightness.
    score_weight_trend_strength: float = 8.0

    # ═══ v5.60: ERC (Extended Range Candle) grading + Nested A++/A+++ + BEST_OF_BEST ═══════════
    # ERC = bullish leg-out candle, body/range >= erc_body_pct AND body >= erc_size_mult x avg body of the
    # previous erc_avg_lookback candles. Volume filter is OFF (not used anywhere).
    erc_body_pct: float = 60.0               # 60-65 sweet spot (75 is too strict even on Nifty 500)
    erc_size_mult: float = 1.5               # 1.5x of the previous 10 candles' average body
    erc_avg_lookback: int = 10
    erc_min_consecutive: int = 2             # A+ base = 2 consecutive ERC + structure break
    erc_max_run: int = 5
    erc_structure_lookback_bars: int = 20    # leg-out must close above the highest High of these bars before the base
    # Grade "A (Single Explosive ERC)" -- kept separate from A+/A++
    erc_single_body_pct: float = 75.0
    erc_single_move_pct_by_tf: dict = field(default_factory=lambda: {"D": 15.0, "W": 20.0, "M": 30.0})
    # HTF relaxed base for nested pairs: 1 strong ERC is enough
    erc_htf_body_pct: float = 65.0
    erc_htf_size_mult: float = 1.8
    erc_htf_relaxed_tfs: list = field(default_factory=lambda: ["W", "M", "Q", "H", "Y"])
    erc_score_bonus_a_plus: float = 10.0     # additive nudge so graded zones survive keep-best-N
    erc_score_bonus_single: float = 6.0
    # ═══ v5.62: GAP-UP FIRST-CANDLE ERC grade (no FVG, no liquidity sweep -- pure supply/demand) ═══
    # Grade "A (Gap-Up ERC)": the FIRST candle after the base opens ABOVE the base wick-High by
    # >= gap_min_pct AND is itself an ERC (body >= erc_body_pct, size >= erc_size_mult). One candle
    # is enough -- a 2nd ERC is NOT required. Volume is not used.
    gap_min_pct: float = 0.5                 # open[first] must be >= this % above base High (filters tiny gaps)
    gap_grade_require_structure_break: bool = False   # True = Gap-Up ERC must also close above prior swing high
    erc_score_bonus_gap: float = 8.0
    enable_supply_scan: bool = False         # v5.60: supply zone scan + Supply_* sheets OFF (helpers stay for internal scoring)
    erc_strict_mode: bool = False            # True = per-TF sheets keep ONLY graded zones (A+/A/HTF base)
    # Nested rules
    nested_htf_tfs: list = field(default_factory=lambda: ["M", "Q", "H", "Y"])   # no hourly anywhere
    nested_min_overlap_pct: float = 50.0     # LTF zone fully inside HTF zone OR >= 50% of it overlapping
    nested_allow_renested: bool = True       # HTF tested exactly once + fresh LTF A+ = "Re-nested A++"
    # Distance bands for the v5.60 sheets
    band_near_max_pct: float = 2.0
    band_approaching_max_pct: float = 5.0
    v560_max_distance_pct: float = 8.0       # both nested legs must be within this
    bestofbest_nonnested_max_pct: float = 8.0   # set 5.0 to be stricter for plain (non-nested) A+
    best_of_best_top_n: int = 20
    erc_tighten_hint_count: int = 30         # > this many candidates -> hint to raise ERC body to 65%

    # ═══ v5.61: weak-zone filter -- minimum Total Rally floor per timeframe ═══════════════════
    # Weak = BOTH Leg-Out Move % and Total Rally % below the floor (e.g. NIRLON 0.45 / 0.94).
    rally_floor_enabled: bool = True
    rally_floor_pct_by_tf: dict = field(default_factory=lambda: {
        "D": 6.0, "W": 10.0, "M": 15.0, "Q": 20.0, "H": 25.0, "Y": 30.0
    })



CFG = Config()
CFG.enable_supply_scan = os.environ.get('SD_SUPPLY','1') == '1'   # Android-app build: supply zones ON
print("Configuration loaded.")
for k, v in vars(CFG).items():
    print(f"  {k}: {v}")

# ======================= NOTEBOOK CELL 7 =======================
import os

def ensure_sample_csv(path: str, ticker_col: str):
    if os.path.exists(path):
        return
    sample = pd.DataFrame({
        ticker_col: ["TCS", "INFY.NS", "RELIANCE", "HDFCBANK.NS",
                     "ICICIBANK", "SBIN", "TATAMOTORS", "AXISBANK"]
    })
    sample.to_csv(path, index=False)
    logger.info(f"No file found at '{path}'. Created a sample CSV.")

# --- EXE/desktop version of the old Colab upload cell -----------------------------------
# Ticker file: 1st command-line argument, else tickers.csv / tickers.xlsx next to the .exe,
# else a file-picker window, else the built-in 8-stock sample list.
def _app_dir() -> str:
    return os.path.dirname(os.path.abspath(sys.executable)) if getattr(sys, "frozen", False) \
        else os.path.dirname(os.path.abspath(__file__))

APP_DIR = _app_dir()
CFG.output_path = os.path.join(APP_DIR, os.path.basename(CFG.output_path))
_chosen = None
if len(sys.argv) > 1 and os.path.exists(sys.argv[1]):
    _chosen = sys.argv[1]
else:
    for _n in ("tickers.csv", "tickers.xlsx", "tickers.xls"):
        if os.path.exists(os.path.join(APP_DIR, _n)):
            _chosen = os.path.join(APP_DIR, _n)
            break
if _chosen is None:
    try:
        import tkinter as _tk
        from tkinter import filedialog as _fd
        _root = _tk.Tk(); _root.withdraw(); _root.attributes("-topmost", True)
        _chosen = _fd.askopenfilename(title="Select ticker CSV/Excel (Cancel = sample list)",
                                      filetypes=[("Ticker list", "*.csv *.xlsx *.xls")]) or None
        _root.destroy()
    except Exception:
        _chosen = None
CFG.csv_path = _chosen or os.path.join(APP_DIR, "tickers.csv")
logger.info(f"Ticker file: '{CFG.csv_path}'  |  Output: '{CFG.output_path}'")

ensure_sample_csv(CFG.csv_path, CFG.ticker_column)

# ======================= NOTEBOOK CELL 8 =======================
def load_tickers(path: str, ticker_col: str = "Ticker") -> List[str]:
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path)

    col_map = {c.lower().strip(): c for c in df.columns}
    candidate_names = [ticker_col, "Ticker", "Symbol", "Ticker Symbol", "NSE Symbol", "Scrip Code"]
    actual_col = None
    for candidate in candidate_names:
        if candidate.lower().strip() in col_map:
            actual_col = col_map[candidate.lower().strip()]
            break
    if actual_col is None:
        raise ValueError(f"Could not find a ticker column. Tried: {candidate_names}. Found: {list(df.columns)}")

    series_col = col_map.get("series")
    if series_col is not None:
        before = len(df)
        df = df[df[series_col].astype(str).str.strip().str.upper() == "EQ"]
        if len(df) < before:
            logger.info(f"Filtered to 'EQ' series rows: {len(df)}/{before} kept.")

    raw = df[actual_col].dropna().astype(str).str.strip()
    raw = raw[raw != ""]

    def normalize(sym: str) -> str:
        sym = sym.upper()
        if not sym.endswith(".NS"):
            sym = sym + ".NS"
        return sym

    tickers = [normalize(s) for s in raw]
    seen, deduped = set(), []
    for t in tickers:
        if t not in seen:
            seen.add(t); deduped.append(t)

    logger.info(f"Loaded {len(deduped)} unique tickers from '{path}' (column: '{actual_col}').")
    return deduped


TICKERS = load_tickers(CFG.csv_path, CFG.ticker_column)
print(f"Loaded {len(TICKERS)} tickers. First 10: {TICKERS[:10]}")

# ======================= NOTEBOOK CELL 10 =======================
import os
import pickle


def _cache_path(cfg: Config) -> str:
    os.makedirs(cfg.cache_dir, exist_ok=True)
    return os.path.join(cfg.cache_dir, cfg.cache_file)


def load_cached_daily_data(cfg: Config) -> Dict[str, pd.DataFrame]:
    """PERF-2: load previously fetched OHLC data from disk, if present."""
    path = _cache_path(cfg)
    if cfg.force_refetch or not os.path.exists(path):
        return {}
    try:
        with open(path, "rb") as f:
            cached = pickle.load(f)
        logger.info(f"Loaded {len(cached)} cached ticker(s) from '{path}'.")
        return cached
    except Exception as e:
        logger.warning(f"Failed to load cache ('{e}') — will re-fetch from scratch.")
        return {}


def save_cached_daily_data(data: Dict[str, pd.DataFrame], cfg: Config):
    path = _cache_path(cfg)
    try:
        with open(path, "wb") as f:
            pickle.dump(data, f)
        logger.info(f"Cached {len(data)} ticker(s) to '{path}'.")
    except Exception as e:
        logger.warning(f"Failed to write cache: {e}")


def chunked(lst: List[str], n: int):
    for i in range(0, len(lst), n):
        yield lst[i:i + n]


def _extract_ticker_frame(data: pd.DataFrame, ticker: str) -> pd.DataFrame:
    """v5.58 FIX (KeyError: 'Close' crash): robustly pull one ticker's OHLCV
    frame out of a yf.download() result, whatever column shape yfinance
    handed back this run.
    ROOT CAUSE: for a single-ticker batch, yf.download(..., group_by="ticker")
    USED TO always return flat columns (Open/High/Low/Close/Volume). Recent
    yfinance versions sometimes return a MultiIndex even for a single ticker
    (and the level order -- (Ticker, Field) vs (Field, Ticker) -- has also
    changed across yfinance versions). The old code did
    `data.copy().rename(columns=str.title)` and then indexed df["Close"]
    directly, which only works for the flat-columns case; with a MultiIndex,
    "Close" isn't a top-level label, so pandas raised KeyError: 'Close' and
    the whole fetch died.
    FIX: detect a MultiIndex and pull the ticker out with .xs(), checking
    both possible levels; flat columns pass through unchanged.
    """
    if isinstance(data.columns, pd.MultiIndex):
        level0 = data.columns.get_level_values(0)
        level1 = data.columns.get_level_values(1)
        if ticker in level0:
            df = data.xs(ticker, axis=1, level=0)
        elif ticker in level1:
            df = data.xs(ticker, axis=1, level=1)
        else:
            # Last-resort fallback -- shouldn't normally trigger -- so one
            # oddly-labeled batch can't crash the whole fetch loop.
            df = data.copy()
            df.columns = df.columns.get_level_values(0)
    else:
        df = data.copy()
    return df.rename(columns=str.title)



# ═══════════════════════════════════════════════════════════════════════════
# v5.59 FIX (wrong CMP / zones that no longer exist still showing)
# ROOT CAUSES found:
#  1. STALE CACHE: fetch_daily_data() only downloaded tickers that were NOT in
#     the pickle cache. A ticker cached on day 1 was NEVER updated again -> CMP
#     (= last cached Close) stayed frozen, and zones that price had since
#     broken through still looked "fresh"/"near". The Windows exe keeps the
#     'cache' folder between runs, so it hit this every day.
#  2. yf.download(threads=True) on 50-ticker batches can misalign rows between
#     tickers (the notebook already documents yfinance is not thread-safe).
#  3. Rows with Close = NaN (no trade yet / partial batch row) were kept
#     (dropna(how="all")), and Yahoo's weekly/monthly "current" bar is
#     sometimes dated by today instead of the week/month start -> duplicate
#     bar for the same week, Close not equal to the daily CMP.
# FIX: every run now re-downloads the recent tail of every cached ticker,
# validates it against the cache (split/bonus/corruption -> full re-download),
# merges it in, and canonicalises/reconciles weekly+monthly bars with daily.
# ═══════════════════════════════════════════════════════════════════════════
_OHLCV = ["Open", "High", "Low", "Close", "Volume"]
_TAIL_PAD_DAYS = {"1d": 15, "1wk": 35, "1mo": 75}


def _yf_threads(cfg) -> bool:
    return bool(getattr(cfg, "yf_threads", False))


def _finalize_frame(df: pd.DataFrame, interval: str = "1d") -> pd.DataFrame:
    """tz-naive, date-normalised, period-canonical index; drop NaN-Close rows and duplicate bars."""
    if df is None or df.empty:
        return df
    df = df.copy()
    idx = pd.DatetimeIndex(pd.to_datetime(df.index))
    if idx.tz is not None:
        idx = idx.tz_localize(None)
    idx = idx.normalize()
    if interval == "1wk":      # weekly bars are keyed by their Monday
        idx = idx - pd.to_timedelta(idx.weekday, unit="D")
    elif interval == "1mo":    # monthly bars are keyed by the 1st of the month
        idx = idx.to_period("M").to_timestamp()
    df.index = idx
    df = df.dropna(subset=["Close"])
    df = df[~df.index.duplicated(keep="last")].sort_index()
    df = df[df.index <= market_today()]      # v5.60: never keep bars dated after today (India date)
    return df


def refresh_cached_data(cached: Dict[str, pd.DataFrame], tickers: List[str], cfg: Config,
                        interval: str = "1d") -> Dict[str, pd.DataFrame]:
    """Update EVERY cached ticker with fresh bars. Tickers whose cache disagrees with
    Yahoo (split/bonus/corruption) are removed from `cached` so the caller re-downloads
    them in full. Returns the (mutated) dict."""
    have = [t for t in tickers if t in cached and cached[t] is not None and not cached[t].empty]
    if not have or getattr(cfg, "force_refetch", False):
        return cached

    for t in have:
        try:
            cached[t] = _finalize_frame(cached[t][_OHLCV], interval)
        except Exception:
            del cached[t]
    have = [t for t in have if t in cached and not cached[t].empty]

    tol = float(getattr(cfg, "cache_mismatch_pct", 2.0)) / 100.0
    pad = _TAIL_PAD_DAYS[interval]
    need_full, merged_n, failed = [], 0, []

    for batch in chunked(have, cfg.batch_size):
        oldest_last = min(cached[t].index.max() for t in batch)
        start = (oldest_last - pd.Timedelta(days=pad)).strftime("%Y-%m-%d")
        tail = None
        for attempt in range(cfg.max_retries):
            try:
                tail = yf.download(batch, start=start, interval=interval, group_by="ticker",
                                   auto_adjust=False, threads=_yf_threads(cfg), progress=False)
                break
            except Exception as e:
                logger.warning(f"[{interval}] tail refresh attempt {attempt + 1} failed: {e}")
                time.sleep(cfg.retry_sleep_seconds)
        if tail is None or tail.empty:
            failed.extend(batch)
            continue

        for t in batch:
            try:
                new = _finalize_frame(_extract_ticker_frame(tail, t)[_OHLCV], interval)
            except Exception:
                failed.append(t)
                continue
            if new is None or new.empty:
                failed.append(t)
                continue
            old = cached[t]
            overlap = new.index.intersection(old.index)
            check = overlap[:-2]       # newest 2 overlapping bars may legitimately still change
            if len(check):
                o = old.loc[check, "Close"]
                rel = (new.loc[check, "Close"] - o).abs() / o.abs()
                if bool((rel > tol).any()):
                    need_full.append(t)
                    continue
            cached[t] = pd.concat([old[~old.index.isin(new.index)], new]).sort_index()
            merged_n += 1
        time.sleep(cfg.inter_batch_sleep_seconds)

    for t in need_full:
        cached.pop(t, None)
    logger.info(f"[{interval}] cache refresh: {merged_n} updated, {len(need_full)} mismatched "
                f"(split/bonus/corrupt -> full re-download), {len(failed)} had no fresh data.")
    if need_full:
        logger.warning(f"[{interval}] re-downloading in full: {need_full}")
    return cached


def fetch_daily_data(tickers: List[str], cfg: Config) -> Dict[str, pd.DataFrame]:
    """PERF-1/2/3: batch_size lowered via Config; results loaded from / saved to a
    disk cache so re-running the notebook doesn't re-download max history every time.
    Tickers already present in the cache are skipped — only missing/forced tickers
    are fetched and the cache is updated (checkpointed) after every batch.
    """
    results: Dict[str, pd.DataFrame] = load_cached_daily_data(cfg)
    # v5.59 FIX: refresh the tail of every cached ticker (old code never updated cached tickers)
    results = refresh_cached_data(results, tickers, cfg, "1d")
    if results:
        save_cached_daily_data(results, cfg)

    pending = [t for t in tickers if t not in results] if not cfg.force_refetch else list(tickers)
    if not pending:
        logger.info("All requested tickers already in cache — nothing to fetch.")
        return {t: results[t] for t in tickers if t in results}

    failed: List[str] = []
    batches = list(chunked(pending, cfg.batch_size))
    mode = "max history (IPO → today)" if cfg.use_max_history else f"{cfg.years_of_history} years"
    logger.info(f"Fetching {len(pending)} ticker(s) (of {len(tickers)} requested; "
                f"{len(tickers) - len(pending)} already cached) in {len(batches)} batch(es) — mode: {mode}.")

    for b_idx, batch in enumerate(batches, start=1):
        attempt, data = 0, None
        while attempt < cfg.max_retries:
            try:
                if cfg.use_max_history:
                    data = yf.download(batch, period="max", interval="1d",
                                       group_by="ticker", auto_adjust=False,
                                       threads=_yf_threads(cfg), progress=False)
                else:
                    end = market_today() + pd.Timedelta(days=1)   # v5.60: yfinance `end` is EXCLUSIVE -> old code never fetched today's candle; IST date, not PC clock
                    start = end - pd.DateOffset(years=cfg.years_of_history)
                    data = yf.download(batch, start=start.strftime("%Y-%m-%d"),
                                       end=end.strftime("%Y-%m-%d"), interval="1d",
                                       group_by="ticker", auto_adjust=False,
                                       threads=_yf_threads(cfg), progress=False)
                break
            except Exception as e:
                attempt += 1
                logger.warning(f"Batch {b_idx}/{len(batches)} attempt {attempt} failed: {e}")
                time.sleep(cfg.retry_sleep_seconds)

        if data is None or data.empty:
            logger.warning(f"Batch {b_idx}/{len(batches)} returned no data. Tickers: {batch}")
            failed.extend(batch)
            time.sleep(cfg.inter_batch_sleep_seconds)
            continue

        batch_ok = []
        if len(batch) == 1:
            df = _extract_ticker_frame(data, batch[0])
            if not df.empty and "Close" in df.columns and df["Close"].notna().any():
                df_clean = df[["Open", "High", "Low", "Close", "Volume"]].pipe(_finalize_frame, "1d")
                results[batch[0]] = df_clean
                batch_ok.append(batch[0])
            else:
                failed.append(batch[0])
        else:
            for t in batch:
                try:
                    df_t = _extract_ticker_frame(data, t)
                    df_t = df_t[["Open", "High", "Low", "Close", "Volume"]].pipe(_finalize_frame, "1d")
                    if df_t.empty:
                        failed.append(t)
                    else:
                        results[t] = df_t
                        batch_ok.append(t)
                except KeyError:
                    failed.append(t)

        # PERF-3: checkpoint after every batch so a crash/hang doesn't lose progress
        if batch_ok:
            save_cached_daily_data(results, cfg)
        logger.info(f"Batch {b_idx}/{len(batches)}: {len(batch_ok)} ok, "
                    f"{len(batch) - len(batch_ok)} failed.")

        time.sleep(cfg.inter_batch_sleep_seconds)

    logger.info(f"Fetched {len(results)}/{len(tickers)} ticker(s) total. Failed this run: {len(failed)}.")
    if failed:
        logger.warning(f"Failed tickers: {failed}")

    return {t: results[t] for t in tickers if t in results}


# ======================= NOTEBOOK CELL 12 =======================
import os
import pickle


def _native_cache_path(cfg: Config, interval: str) -> str:
    os.makedirs(cfg.cache_dir, exist_ok=True)
    fname = f"native_{interval.replace('1','one_')}_cache.pkl" if False else f"native_{interval}_cache.pkl"
    return os.path.join(cfg.cache_dir, fname)


def _load_native_cache(cfg: Config, interval: str) -> Dict[str, pd.DataFrame]:
    path = _native_cache_path(cfg, interval)
    if cfg.force_refetch or not os.path.exists(path):
        return {}
    try:
        with open(path, "rb") as f:
            cached = pickle.load(f)
        logger.info(f"Loaded {len(cached)} cached ticker(s) for native '{interval}' from '{path}'.")
        return cached
    except Exception as e:
        logger.warning(f"Failed to load native '{interval}' cache ('{e}') — will re-fetch from scratch.")
        return {}


def _save_native_cache(data: Dict[str, pd.DataFrame], cfg: Config, interval: str):
    path = _native_cache_path(cfg, interval)
    try:
        with open(path, "wb") as f:
            pickle.dump(data, f)
        logger.info(f"Cached {len(data)} ticker(s) for native '{interval}' to '{path}'.")
    except Exception as e:
        logger.warning(f"Failed to write native '{interval}' cache: {e}")


def _drop_incomplete_last_bar(df: pd.DataFrame, interval: str) -> pd.DataFrame:
    """v5.16.1 FIX (bug report: wick/body touch on the CURRENT week's candle
    invisible to Fresh / Wick Touched): this function used to be called at
    FETCH time (below, inside fetch_native_interval_data), which physically
    deleted the still-forming week's/month's candle from weekly_native_data /
    monthly_native_data -- i.e. from cache, forever, for everyone downstream.
    run_symbol_pipeline() (v5.15) already does its OWN "drop last bar" for
    DETECTION ONLY (tf_df_scan = tf_df.iloc[:-1]) and deliberately passes the
    FULL tf_df (latest bar included) to freshness / wick-touch / rally, on
    the assumption that "full" really means full. But for native Weekly/
    Monthly, tf_df was never full to begin with -- the current candle was
    already gone before the pipeline ever saw it. Net effect: a live wick or
    body poke into a zone during the current, not-yet-closed week/month was
    silently invisible to BOTH Fresh and Wick Touched (and also caused a
    DOUBLE drop at the detection stage -- the already-stripped cache lost a
    second, fully-closed bar to tf_df_scan on top of that).
    FIX: this function is no longer called at fetch time (see
    fetch_native_interval_data below) -- native weekly/monthly data is now
    cached and passed through in FULL, including the current in-progress
    candle. Detection still correctly excludes it via tf_df_scan (same
    treatment Daily already gets); freshness/wick-touch/rally now correctly
    SEE it, since tf_df is finally actually full. Kept here (unused) only so
    old cached call sites / external references don't break.
    """
    if df.empty:
        return df
    last_ts = df.index[-1]
    today = market_today()

    if interval == "1wk":
        period_end = last_ts + pd.Timedelta(days=6)
    elif interval == "1mo":
        period_end = last_ts + pd.offsets.MonthEnd(0)
    else:
        return df

    if period_end >= today:
        return df.iloc[:-1]
    return df


def fetch_native_interval_data(tickers: List[str], cfg: Config, interval: str) -> Dict[str, pd.DataFrame]:
    """Fetch Yahoo's native weekly ('1wk') or monthly ('1mo') OHLCV bars directly
    -- same batching/retry/cache/checkpoint pattern as fetch_daily_data().
    v5.16.1: no longer drops the in-progress last bar here (see
    _drop_incomplete_last_bar() docstring) -- the full native series, including
    the current not-yet-closed week/month candle, is cached and returned so
    freshness / wick-touch / total-rally checks downstream can actually see a
    live touch. Detection still excludes that candle, but only inside
    run_symbol_pipeline()'s tf_df_scan, same as Daily already does. Tickers
    that fail here are simply absent from the returned dict; build_multi_timeframe()
    falls back to daily-resample for those so the scan never silently loses a
    ticker."""
    results: Dict[str, pd.DataFrame] = _load_native_cache(cfg, interval)
    # v5.59 FIX: refresh the tail of every cached ticker (old code never updated cached tickers)
    results = refresh_cached_data(results, tickers, cfg, interval)
    if results:
        _save_native_cache(results, cfg, interval)

    pending = [t for t in tickers if t not in results] if not cfg.force_refetch else list(tickers)
    if not pending:
        logger.info(f"All requested tickers already in native '{interval}' cache — nothing to fetch.")
        return {t: results[t] for t in tickers if t in results}

    failed: List[str] = []
    batches = list(chunked(pending, cfg.batch_size))
    logger.info(f"Fetching {len(pending)} ticker(s) for native '{interval}' in {len(batches)} batch(es).")

    for b_idx, batch in enumerate(batches, start=1):
        attempt, data = 0, None
        while attempt < cfg.max_retries:
            try:
                data = yf.download(batch, period="max", interval=interval,
                                   group_by="ticker", auto_adjust=False,
                                   threads=_yf_threads(cfg), progress=False)
                break
            except Exception as e:
                attempt += 1
                logger.warning(f"[{interval}] Batch {b_idx}/{len(batches)} attempt {attempt} failed: {e}")
                time.sleep(cfg.retry_sleep_seconds)

        if data is None or data.empty:
            logger.warning(f"[{interval}] Batch {b_idx}/{len(batches)} returned no data. Tickers: {batch}")
            failed.extend(batch)
            time.sleep(cfg.inter_batch_sleep_seconds)
            continue

        batch_ok = []
        if len(batch) == 1:
            df = _extract_ticker_frame(data, batch[0])
            if not df.empty and "Close" in df.columns and df["Close"].notna().any():
                df_clean = df[["Open", "High", "Low", "Close", "Volume"]].pipe(_finalize_frame, interval)
                # v5.16.1 FIX: do NOT drop the in-progress candle here -- see
                # _drop_incomplete_last_bar() docstring above. Keep it in the
                # cache; run_symbol_pipeline() strips it for DETECTION only
                # and correctly keeps it for freshness/wick-touch/rally.
                results[batch[0]] = df_clean
                batch_ok.append(batch[0])
            else:
                failed.append(batch[0])
        else:
            for t in batch:
                try:
                    df_t = _extract_ticker_frame(data, t)
                    df_t = df_t[["Open", "High", "Low", "Close", "Volume"]].pipe(_finalize_frame, interval)
                    if df_t.empty:
                        failed.append(t)
                    else:
                        # v5.16.1 FIX: no longer dropped here -- see
                        # _drop_incomplete_last_bar() docstring above.
                        results[t] = df_t
                        batch_ok.append(t)
                except KeyError:
                    failed.append(t)

        if batch_ok:
            _save_native_cache(results, cfg, interval)
        logger.info(f"[{interval}] Batch {b_idx}/{len(batches)}: {len(batch_ok)} ok, "
                    f"{len(batch) - len(batch_ok)} failed.")

        time.sleep(cfg.inter_batch_sleep_seconds)

    logger.info(f"[{interval}] Fetched {len(results)}/{len(tickers)} ticker(s) total. Failed this run: {len(failed)}.")
    if failed:
        logger.warning(f"[{interval}] Failed tickers: {failed}")

    return {t: results[t] for t in tickers if t in results}


# ======================= NOTEBOOK CELL 13 =======================
# PERF-4 (FIXED): sequential fetches instead of concurrent.
# ROOT CAUSE: yfinance is NOT thread-safe. Running Daily + native Weekly +
# native Monthly fetches simultaneously in 3 threads caused yfinance's
# internal shared dicts to be mutated concurrently -> "dictionary changed
# size during iteration" + Colab session crashes (RAM/thread spike).
# Fix: run them one after another. Slower wall-time than the old parallel
# version, but correct and stable. Disk cache (PERF-2) still means repeat
# runs only re-fetch missing tickers.

daily_data = fetch_daily_data(TICKERS, CFG)
logger.info(f"Sequential fetch 'daily' finished: {len(daily_data)} ticker(s).")

weekly_native_data = fetch_native_interval_data(TICKERS, CFG, "1wk")
logger.info(f"Sequential fetch 'weekly' finished: {len(weekly_native_data)} ticker(s).")

monthly_native_data = fetch_native_interval_data(TICKERS, CFG, "1mo")
logger.info(f"Sequential fetch 'monthly' finished: {len(monthly_native_data)} ticker(s).")

print(f"\n{'Symbol':<20} {'Daily Bars':>10} {'From':>12} {'To':>12} {'Yearly Bars':>12} {'Monthly Bars':>13}")
print("-" * 80)
for sym, df in daily_data.items():
    yearly_bars  = len(df.resample("YE").last().dropna())
    monthly_bars = len(df.resample("ME").last().dropna())
    print(f"{sym:<20} {len(df):>10} {str(df.index.min().date()):>12} {str(df.index.max().date()):>12} "
          f"{yearly_bars:>12} {monthly_bars:>13}")

print(f"\nNative Weekly fetched: {len(weekly_native_data)}/{len(TICKERS)} tickers.")
print(f"Native Monthly fetched: {len(monthly_native_data)}/{len(TICKERS)} tickers.")


# ======================= NOTEBOOK CELL 15 =======================
# ═══════════════════════════════════════════════════════════════════════════
# v5.60 Section 4b-2: AUTO-HEAL stale / wrongly-dated prices (runs right after the fetch)
# 1. drops bars dated AFTER today's India date (future-dated / timezone-shifted bars)
# 2. any ticker whose last bar is older than the newest bar of the universe is re-pulled
#    one-by-one (yf.Ticker().history) and merged -- if its overlap disagrees with the
#    cache (split/bonus) it is re-downloaded in full
# 3. prints a loud warning when the WHOLE universe is older than the last trading session
# ═══════════════════════════════════════════════════════════════════════════
def heal_stale_prices(daily: Dict[str, pd.DataFrame], cfg: Config, history_fn=None):
    """Returns (daily, healed_list, still_stale_list). `history_fn(ticker, period)` is injectable for tests."""
    if history_fn is None:
        def history_fn(t, period):
            return yf.Ticker(t).history(period=period, interval="1d", auto_adjust=False)
    today = market_today()
    for t in list(daily):
        df = daily[t]
        if df is not None and not df.empty:
            daily[t] = df[df.index <= today]

    last = {t: df.index.max() for t, df in daily.items() if df is not None and not df.empty}
    if not last:
        return daily, [], []
    latest = max(last.values())
    lagging = [t for t, d in last.items() if d < latest]
    tol = float(getattr(cfg, "cache_mismatch_pct", 2.0)) / 100.0
    healed, still = [], []
    for t in lagging:
        try:
            new = _finalize_frame(history_fn(t, "3mo")[_OHLCV], "1d")
            new = new[new.index <= today]
            if new is None or new.empty or new.index.max() <= last[t]:
                still.append(t); continue
            old = daily[t]
            ov = new.index.intersection(old.index)[:-2]
            if len(ov):
                o = old.loc[ov, "Close"]
                if bool((((new.loc[ov, "Close"] - o).abs() / o.abs()) > tol).any()):
                    full = _finalize_frame(history_fn(t, "max")[_OHLCV], "1d")
                    daily[t] = full[full.index <= today]
                    healed.append(t); continue
            daily[t] = pd.concat([old[~old.index.isin(new.index)], new]).sort_index()
            healed.append(t)
        except Exception as e:
            logger.warning(f"heal_stale_prices: {t} failed ({e})")
            still.append(t)
        time.sleep(cfg.inter_batch_sleep_seconds)
    return daily, healed, still


daily_data, _healed, _still = heal_stale_prices(daily_data, CFG)
if _healed:
    try:                                   # update the disk cache without dropping other tickers from it
        _cache = load_cached_daily_data(CFG)
        _cache.update({t: daily_data[t] for t in _healed})
        save_cached_daily_data(_cache, CFG)
    except Exception as _e:
        logger.warning(f"could not update cache after heal: {_e}")
print(f"[Price heal] {len(_healed)} lagging ticker(s) refreshed, {len(_still)} still older than the newest bar "
      f"(probably suspended/illiquid). {market_status_line()}")
if daily_data:
    _newest = max(df.index.max() for df in daily_data.values() if df is not None and not df.empty)
    _exp = expected_last_session()
    if (_exp - _newest).days > 3:
        print(f"\n!! WARNING: newest bar in the data is {_newest:%d-%b-%Y} but the last trading session should be "
              f"~{_exp:%d-%b-%Y}. Yahoo returned old data -> CMP is NOT current. "
              f"Set CFG.force_refetch = True and re-run, or check internet / VPN.")


# ======================= NOTEBOOK CELL 17 =======================
def strip_stale_holiday_candles(data: Dict[str, pd.DataFrame], label: str = "", verbose: bool = True) -> Dict[str, pd.DataFrame]:
    """v5.18 FIX: yfinance sometimes injects a phantom bar for a day the
    exchange was actually closed (e.g. Bakrid/Eid or other NSE-only holidays
    that aren't in Yahoo's generic/US-centric holiday calendar). These
    phantom bars are a flat-lined copy of the previous close:
        Open == High == Low == Close   AND   Volume == 0 (or NaN)
    A genuine trading session essentially never has zero range AND zero
    volume at the same time -- if even one trade happened, volume > 0; if
    volume is truly 0, nothing traded and there is no real candle. So this
    combined signature is a safe, ticker-agnostic way to detect and drop
    these bars, without needing to hardcode an NSE holiday calendar.

    Dropping these BEFORE detect_zones() runs matters a lot: a single
    phantom flat candle sitting inside a tight base changes body_ratio,
    is_base_arr and base_bars for that base -- which can make
    detect_zones() consume the wrong (weaker) candidate zone and skip the
    real, higher-quality zone entirely (exactly what happened with the
    28-May-2026 Bakrid phantom candle on SUPRIYA.NS).
    """
    cleaned: Dict[str, pd.DataFrame] = {}
    total_stale = 0
    for sym, df in data.items():
        if df is None or df.empty:
            cleaned[sym] = df
            continue
        zero_range  = (df["High"] == df["Low"]) & (df["Open"] == df["Close"]) & (df["Open"] == df["High"])
        zero_volume = df["Volume"].fillna(0) == 0
        stale_mask  = zero_range & zero_volume
        n_stale = int(stale_mask.sum())
        if n_stale:
            total_stale += n_stale
            if verbose:
                dates = [str(d.date()) for d in df.index[stale_mask]]
                logger.warning(f"[{label}] {sym}: dropping {n_stale} stale/holiday phantom candle(s): {dates}")
            cleaned[sym] = df.loc[~stale_mask].copy()
        else:
            cleaned[sym] = df
    if verbose:
        logger.info(f"[{label}] strip_stale_holiday_candles: {total_stale} phantom candle(s) removed across {len(data)} ticker(s).")
    return cleaned


daily_data          = strip_stale_holiday_candles(daily_data, "daily")
weekly_native_data  = strip_stale_holiday_candles(weekly_native_data, "weekly_native")
monthly_native_data = strip_stale_holiday_candles(monthly_native_data, "monthly_native")


# ═══════════════════════════════════════════════════════════════════════════
# v5.59: make Weekly / Monthly bars agree with Daily + CMP Data_Check table
# ═══════════════════════════════════════════════════════════════════════════
def reconcile_native_with_daily(native: pd.DataFrame, daily: pd.DataFrame, interval: str,
                                n_periods: int = 2) -> pd.DataFrame:
    """Rebuild the last `n_periods` (current + previous) weekly/monthly bars from the
    Daily data, so the in-progress bar's Close always equals the Daily CMP (Yahoo's
    native current bar can be stale, duplicated or dated wrongly)."""
    if native is None or native.empty or daily is None or daily.empty:
        return native
    d = _finalize_frame(daily[_OHLCV], "1d")
    if interval == "1wk":
        keys = d.index - pd.to_timedelta(d.index.weekday, unit="D")
    else:
        keys = d.index.to_period("M").to_timestamp()
    keys = pd.DatetimeIndex(keys)
    last_keys = sorted(set(keys))[-n_periods:]
    m = keys.isin(last_keys)
    agg = (d[m].groupby(keys[m])
              .agg({"Open": "first", "High": "max", "Low": "min", "Close": "last", "Volume": "sum"}))
    nat = _finalize_frame(native[_OHLCV], interval)
    nat = nat[~nat.index.isin(agg.index)]
    return pd.concat([nat, agg]).sort_index()


weekly_native_data  = {s: reconcile_native_with_daily(df, daily_data.get(s), "1wk") for s, df in weekly_native_data.items()}
monthly_native_data = {s: reconcile_native_with_daily(df, daily_data.get(s), "1mo") for s, df in monthly_native_data.items()}


def build_data_check(daily: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    """One row per ticker: which date its CMP is from, and whether it looks stale/suspicious."""
    today = market_today()
    last_dates = {s: df.index.max() for s, df in daily.items() if df is not None and not df.empty}
    valid = [d for d in last_dates.values() if d <= today]
    latest = max(valid) if valid else None
    rows = []
    for s, df in daily.items():
        if df is None or df.empty:
            continue
        c = df["Close"].dropna()
        cmp_ = float(c.iloc[-1])
        prev = float(c.iloc[-2]) if len(c) > 1 else float("nan")
        chg = (cmp_ - prev) / prev * 100 if prev == prev and prev else float("nan")
        behind = (latest - df.index.max()).days if latest is not None else 0
        if behind > 0:
            status = f"STALE - last bar is {behind} day(s) older than latest market date"
        elif chg == chg and abs(chg) > 20:
            status = "CHECK - 1-day move > 20% (split/bonus? verify on chart)"
        else:
            status = "OK"
        rows.append({"Stock Name": s, "Last Bar Date": df.index.max().date(), "CMP (Last Close)": round(cmp_, 2),
                     "Prev Close": round(prev, 2) if prev == prev else None,
                     "1-Day Change %": round(chg, 2) if chg == chg else None,
                     "Days Behind Latest": behind, "Total Daily Bars": len(df), "Status": status})
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(["Status", "Stock Name"], key=lambda col: col.eq("OK") if col.name == "Status" else col)
    return out


def add_data_check_sheet(wb, check_df: pd.DataFrame, sheet_name: str = "Data_Check"):
    """Adds the Data_Check sheet (CMP date + stale flags) to an openpyxl workbook."""
    if check_df is None or check_df.empty:
        return
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    ws.append(list(check_df.columns))
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in check_df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and v != v) else v for v in r])
    bad = PatternFill("solid", fgColor="FFFFC7CE")
    for row in ws.iter_rows(min_row=2):
        if str(row[-1].value) != "OK":
            for c in row:
                c.fill = bad
    for i, w in enumerate([18, 14, 16, 12, 14, 18, 16, 60], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for _row in ws.iter_rows(min_row=2, min_col=2, max_col=2):      # v5.60: unambiguous date format (no dd/mm vs mm/dd mix-up)
        for _c in _row:
            _c.number_format = "DD-MMM-YYYY"
    ws.freeze_panes = "A2"


DATA_CHECK = build_data_check(daily_data)
if not DATA_CHECK.empty:
    _bad = DATA_CHECK[DATA_CHECK["Status"] != "OK"]
    print(f"\n[Data check] CMP date range: {DATA_CHECK['Last Bar Date'].min()} -> {DATA_CHECK['Last Bar Date'].max()} | "
          f"{len(_bad)} of {len(DATA_CHECK)} ticker(s) flagged (see 'Data_Check' sheet).")
    if len(_bad):
        print(_bad[["Stock Name", "Last Bar Date", "CMP (Last Close)", "Status"]].head(25).to_string(index=False))
    _newest = pd.to_datetime(DATA_CHECK["Last Bar Date"]).max()
    if (market_today() - _newest).days > 4:
        print(f"\n!! WARNING: newest bar in ALL data is {_newest.date()} -- Yahoo refresh failed or data is old, "
              f"CMP is NOT current. Check internet, set CFG.force_refetch = True and re-run.")


# ======================= NOTEBOOK CELL 21 =======================
AGG_LOGIC   = {"Open": "first", "High": "max", "Low": "min", "Close": "last", "Volume": "sum"}
RESAMPLE_RULE = {"W": "W", "M": "ME", "Q": "QE", "H": "6ME", "Y": "YE"}


def resample_ohlc(daily_df: pd.DataFrame, rule: str) -> pd.DataFrame:
    """Original calendar-based resampler. Kept as-is (and still used directly
    by the test suite / anyone who wants plain calendar bars) -- v5.1 does NOT
    change this function's behaviour, it adds a separate fiscal-aware path
    below and only switches the *pipeline* (build_multi_timeframe) to use it
    for H and Y."""
    if daily_df.empty:
        return daily_df.copy()
    out = daily_df.resample(rule).apply(AGG_LOGIC).dropna(how="all")
    if rule == "W":
        from pandas.tseries.offsets import Week
        out.index = out.index - Week(weekday=0)
    return out


# ── v5.1: Fiscal-calendar resampling (Indian FY = Apr -> Mar) ──────────────
# WHY: pandas' default period-end aliases are calendar-anchored:
#   "QE" ends Mar/Jun/Sep/Dec  -> this ALREADY matches Indian FY quarter ends,
#                                  so Quarterly was never actually broken.
#   "6ME" ends Jun/Dec         -> WRONG. Indian fiscal halves end Sep/Mar.
#   "YE"  ends Dec             -> WRONG. Indian fiscal year ends Mar.
# A genuine multi-month institutional accumulation/rally that runs from (say)
# Feb through May gets sliced in half by a Dec31 year-end or Jun30 half-end
# boundary that has no relevance to Indian markets -- each half then fails
# its own min_displacement_pct check even though the real move was valid.
# resample_fiscal() buckets by true FY quarter/half/year and is used for the
# H and Y timeframes only (Q is left on the old QE path since it already
# aligns; W/D are untouched).

def _fiscal_year(ts: pd.Timestamp) -> int:
    # FY label = the calendar year in which that fiscal year's March 31 falls.
    # Jan-Mar dates belong to the FY ending in the SAME calendar year.
    # Apr-Dec dates belong to the FY ending in the NEXT calendar year.
    return ts.year if ts.month <= 3 else ts.year + 1


def _fiscal_half(ts: pd.Timestamp) -> int:
    # H1 = Apr-Sep (ends Sep30), H2 = Oct-Mar (ends Mar31)
    return 1 if 4 <= ts.month <= 9 else 2


def resample_fiscal(daily_df: pd.DataFrame, freq: str) -> pd.DataFrame:
    """freq: 'FH' (fiscal half-year, ends Sep30/Mar31) or 'FY' (fiscal year,
    ends Mar31). Buckets are built directly from FY/half labels rather than a
    pandas offset alias, since pandas has no built-in alias for a fiscal half
    that ends Sep/Mar."""
    if daily_df.empty:
        return daily_df.copy()

    fy = daily_df.index.map(_fiscal_year)

    if freq == "FY":
        keys = pd.Index(fy, name="_fy")
        grouped = daily_df.groupby(keys)
        rows, idx_out = [], []
        for fy_val, g in grouped:
            rows.append({
                "Open": g["Open"].iloc[0], "High": g["High"].max(),
                "Low": g["Low"].min(), "Close": g["Close"].iloc[-1],
                "Volume": g["Volume"].sum(),
            })
            idx_out.append(pd.Timestamp(year=int(fy_val), month=3, day=31))
    elif freq == "FH":
        half = daily_df.index.map(_fiscal_half)
        keys = pd.MultiIndex.from_arrays([fy, half], names=["_fy", "_h"])
        grouped = daily_df.groupby(keys)
        rows, idx_out = [], []
        for (fy_val, h_val), g in grouped:
            rows.append({
                "Open": g["Open"].iloc[0], "High": g["High"].max(),
                "Low": g["Low"].min(), "Close": g["Close"].iloc[-1],
                "Volume": g["Volume"].sum(),
            })
            end = (pd.Timestamp(year=int(fy_val) - 1, month=9, day=30) if h_val == 1
                   else pd.Timestamp(year=int(fy_val), month=3, day=31))
            idx_out.append(end)
    else:
        raise ValueError(f"resample_fiscal: unsupported freq '{freq}' (use 'FH' or 'FY')")

    out = pd.DataFrame(rows, index=pd.DatetimeIndex(idx_out))
    out = out.sort_index()
    out = out.dropna(how="all")
    return out


# ── v5.10: Calendar-year resampling (Jan -> Dec), built the same explicit-
# bucket way as resample_fiscal() -- NOT via pandas' "6ME" alias.
# BUG FOUND while wiring this up: pandas' "6ME" offset is anchored to
# wherever the data's FIRST bar happens to fall, not to a fixed Jun30/Dec31
# calendar boundary -- e.g. data starting in January resamples to
# Jan31/Jul31 half-ends instead of Jun30/Dec31. "YE" (used for Yearly) does
# NOT have this problem since a single yearly anchor is unambiguous, but "H"
# needs the same explicit-label approach as the fiscal path to be reliable
# regardless of where a symbol's price history starts.

def _calendar_half(ts: pd.Timestamp) -> int:
    # H1 = Jan-Jun (ends Jun 30), H2 = Jul-Dec (ends Dec 31)
    return 1 if ts.month <= 6 else 2


def resample_calendar_half(daily_df: pd.DataFrame) -> pd.DataFrame:
    """Calendar half-year bars: H1 ends Jun 30, H2 ends Dec 31. Buckets are
    built directly from calendar-year/half labels (same pattern as
    resample_fiscal) so the boundary is always fixed, not data-start-
    dependent like pandas' "6ME" alias."""
    if daily_df.empty:
        return daily_df.copy()

    yr = daily_df.index.map(lambda ts: ts.year)
    half = daily_df.index.map(_calendar_half)
    keys = pd.MultiIndex.from_arrays([yr, half], names=["_yr", "_h"])
    grouped = daily_df.groupby(keys)
    rows, idx_out = [], []
    for (yr_val, h_val), g in grouped:
        rows.append({
            "Open": g["Open"].iloc[0], "High": g["High"].max(),
            "Low": g["Low"].min(), "Close": g["Close"].iloc[-1],
            "Volume": g["Volume"].sum(),
        })
        end = (pd.Timestamp(year=int(yr_val), month=6, day=30) if h_val == 1
               else pd.Timestamp(year=int(yr_val), month=12, day=31))
        idx_out.append(end)

    out = pd.DataFrame(rows, index=pd.DatetimeIndex(idx_out))
    out = out.sort_index()
    out = out.dropna(how="all")
    return out


def build_multi_timeframe(daily_df: pd.DataFrame, cfg: Config, symbol: Optional[str] = None,
                          weekly_native: Optional[Dict[str, pd.DataFrame]] = None,
                          monthly_native: Optional[Dict[str, pd.DataFrame]] = None) -> Dict[str, pd.DataFrame]:
    """v5.5.0: Weekly/Monthly now prefer Yahoo's native '1wk'/'1mo' bars
    (fetched in Section 4b) over daily-resample. If native data is missing or
    empty for this symbol (fetch failure, delisted, etc.), falls back to the
    original resample_ohlc() path so no ticker/timeframe silently disappears.
    Quarterly/Half-Yearly/Yearly are UNCHANGED -- still daily-resample, since
    Yahoo has no reliable calendar/fiscal-aligned native interval beyond 3mo."""
    out = {"D": daily_df}

    native_w = weekly_native.get(symbol) if (weekly_native and symbol) else None
    if native_w is not None and not native_w.empty:
        out["W"] = native_w
    else:
        out["W"] = resample_ohlc(daily_df, RESAMPLE_RULE["W"])

    native_m = monthly_native.get(symbol) if (monthly_native and symbol) else None
    if native_m is not None and not native_m.empty:
        out["M"] = native_m
    else:
        out["M"] = resample_ohlc(daily_df, RESAMPLE_RULE["M"])

    out["Q"] = resample_ohlc(daily_df, RESAMPLE_RULE["Q"])   # already FY-aligned (== calendar), unchanged
    if cfg.use_fiscal_calendar:
        out["H"] = resample_fiscal(daily_df, "FH")
        out["Y"] = resample_fiscal(daily_df, "FY")
    else:
        # v5.10: calendar Jan->Dec. Y uses "YE" (pandas' Dec31 anchor is fine,
        # unambiguous). H uses the explicit resample_calendar_half() bucketer
        # instead of "6ME", because "6ME" anchors to the data's start month
        # rather than a fixed Jun30/Dec31 boundary (see note above).
        out["H"] = resample_calendar_half(daily_df)
        out["Y"] = resample_ohlc(daily_df, RESAMPLE_RULE["Y"])
    return out


multi_tf_data: Dict[str, Dict[str, pd.DataFrame]] = {
    symbol: build_multi_timeframe(df, CFG, symbol=symbol,
                                   weekly_native=weekly_native_data,
                                   monthly_native=monthly_native_data)
    for symbol, df in daily_data.items()
}

_native_w_used = sum(1 for s in daily_data if s in weekly_native_data and not weekly_native_data[s].empty)
_native_m_used = sum(1 for s in daily_data if s in monthly_native_data and not monthly_native_data[s].empty)
print(f"Weekly: native Yahoo bars used for {_native_w_used}/{len(daily_data)} tickers "
      f"(rest fell back to daily-resample).")
print(f"Monthly: native Yahoo bars used for {_native_m_used}/{len(daily_data)} tickers "
      f"(rest fell back to daily-resample).")

if multi_tf_data:
    sample_ticker = next(iter(multi_tf_data))
    print(f"Sample ticker: {sample_ticker}")
    for tf, df in multi_tf_data[sample_ticker].items():
        label = CFG.tf_full_names.get(tf, tf)
        if not df.empty:
            print(f"  {label:12s}: {len(df)} bars, range {df.index.min()} -> {df.index.max()}")
        else:
            print(f"  {label:12s}: empty")


# ======================= NOTEBOOK CELL 23 =======================
@dataclass
class DemandZone:
    symbol: str
    timeframe: str
    zone_type: str
    proximal: float
    distal: float
    base_start: pd.Timestamp
    base_end: pd.Timestamp
    breakout_date: pd.Timestamp
    base_bars: int
    displacement_pct: float = 0.0
    candle_quality: float = 0.0
    is_marubozu: bool = False
    is_engulfing: bool = False
    is_single_candle_explosive: bool = False
    is_aggregate_legout: bool = False   # v4.7: qualified via block-aggregate ratio + directional consistency
    is_gap_up_legout: bool = False
    profit_vacuum_pct: float = 0.0
    total_rally_pct: float = 0.0        # v5.6: full rally size, base -> actual peak (not just legout bar)
    continued_move_pct: float = 0.0     # v5.6: total_rally_pct minus the qualifying leg-out move
    rally_candles: int = 0              # v5.6: candle count from breakout to the rally peak
    is_daily_refined: bool = False
    refined_proximal: float = 0.0
    refined_distal: float = 0.0
    score: float = 0.0
    score_breakdown: str = ""
    fresh: bool = True
    wick_touched: bool = False   # v5.12: True if a wick ever pierced the zone, even though body-fresh
    base_wick_high: float = 0.0  # v5.17: base candle(s) own wick High -- upper bound for wick-touch
                                  # check specifically (independent of zone.proximal, which stays
                                  # body-based for D/W/M by design -- see Section 7 FIX 2 / v5.3.2).
    distance_status: str = ""
    distance_pct: float = 0.0
    nested_with: List[str] = field(default_factory=list)
    trend_context: str = ""        # v5.1: EMA-based trend tag (informational)
    is_confluence: bool = False     # v5.1: overlaps a higher-TF zone
    confluence_tfs: str = ""        # v5.1: which other TF(s) it overlaps with
    htf_demand_support: str = ""    # v5.16: higher TFs with unbroken demand support beneath price
    htf_supply_pressure: str = ""   # v5.16: higher TFs whose supply zone was recently tested & rejected
    is_bos: bool = False            # v5.16: leg-out closed above the prior swing-high (Break of Structure)
    near_htf_demand_zone: str = ""  # v5.20: nearest higher-TF demand zone within cfg.htf_near_zone_pct, e.g. "Monthly (2.1%)"; blank if none
    swing_trend: str = ""           # v5.21: HH/HL vs LH/LL read, same TF as this zone
    final_trend_verdict: str = ""   # v5.21: combine_trend_verdict(structural_trend, swing_trend), same TF
    is_polarity_flip: bool = False   # v5.22: zone base sits at a prior resistance high that price broke through
    topdown_alignment: str = ""      # v5.23: combined Daily+Weekly+Monthly Final Trend Verdict read
    dist_from_52wk_high_pct: float = 0.0  # v5.23: %% below the 52-week (252-bar) rolling High, daily data
    near_52wk_high: bool = False     # v5.23: True if dist_from_52wk_high_pct <= cfg.near_52wk_high_pct
    legout_move_pct: float = 0.0     # v5.24: Leg-Out Move %, ZONE-BOTTOM (distal) based -- see measure_total_rally()
    is_strong_move: bool = False     # v5.24: True if Total Rally %% clears cfg.strong_move_min_pct_by_tf for this zone's own TF
    dist_from_3m_high_pct: float = 0.0   # v5.27: %% below rolling 3-Month (63-bar) daily High
    dist_from_6m_high_pct: float = 0.0   # v5.27: %% below rolling 6-Month (126-bar) daily High
    near_3m_high: bool = False           # v5.27: True if dist_from_3m_high_pct within its window's near_pct
    near_6m_high: bool = False           # v5.27
    trend_strength_windows_hit: int = 0  # v5.27: how many of {3M,6M,52W} the stock is currently "near" (0-3)
    trend_strength_label: str = ""       # v5.27: e.g. "3/3 (3M+6M+52W)"
    trend_strength_bonus: float = 0.0    # v5.27: score points actually added to Strength Score (0 if TF not in cfg.trend_strength_tfs)

    def as_row(self, current_price: float) -> dict:
        # v5.3.3 FIX (bug report: HTF zones "match anywhere" / don't match the
        # chart): Zone Top/Bottom must ALWAYS be the zone's own timeframe
        # boundary (self.proximal / self.distal) -- the same candle high/low
        # a trader would draw by eye on the Monthly/Quarterly/Half-Yearly/
        # Yearly chart, and the SAME values freshness + distance were tested
        # against. Previously this silently swapped in a much narrower,
        # separately-detected Daily-timeframe zone (found in a small lookback
        # window with as little as 30% price overlap) whenever is_daily_refined
        # was True -- so the displayed zone often had no visible relationship
        # to the actual HTF candle, and didn't match Distance %, which was
        # (correctly) always computed from self.proximal. The daily-refined
        # zone is still useful as a tighter *entry* reference, so it's kept as
        # separate "Refined ..." columns instead of overwriting the real zone.
        return {
            "Stock Name":     self.symbol,
            "Current Price":  round(current_price, 2) if not np.isnan(current_price) else np.nan,
            "Zone Bottom":    self.distal,
            "Zone Top":       self.proximal,
            "Distance %":     self.distance_pct,
            "Status":         self.distance_status,
            "Wick Touched":   "Yes" if self.wick_touched else "No",
            "Explosive Candle": "Yes" if self.is_single_candle_explosive else "No",
            "Aggregate Leg-Out": "Yes" if self.is_aggregate_legout else "No",
            "Gap-Up Leg-Out": "Yes" if self.is_gap_up_legout else "No",
            "Refined Zone":   "Yes" if self.is_daily_refined else "No",
            "Refined Zone Bottom (Daily)": round(self.refined_distal, 2) if self.is_daily_refined else "",
            "Refined Zone Top (Daily)":    round(self.refined_proximal, 2) if self.is_daily_refined else "",
            "Base Bars":      self.base_bars,
            "Leg-Out Move %":     round(self.legout_move_pct, 2),
            "Continuation Move %": round(self.continued_move_pct, 2),
            "Total Rally %":      round(self.total_rally_pct, 2),
            "Rally Candles":      self.rally_candles,
            "Gate Move % (3-candle)": round(self.displacement_pct, 2),   # v5.61
            "Trend Context":  self.trend_context,
            "Confluence":     "Yes" if self.is_confluence else "No",
            "Confluence TFs": self.confluence_tfs,
            "HTF Demand Support": self.htf_demand_support if self.htf_demand_support else "None",
            "HTF Supply Pressure": self.htf_supply_pressure if self.htf_supply_pressure else "None",
            "Break of Structure": "Yes" if self.is_bos else "No",
            "Near Higher TF Demand Zone (<=3%)": self.near_htf_demand_zone if self.near_htf_demand_zone else "No",
            "Swing Trend (HH/LL)": self.swing_trend if self.swing_trend else "N/A",
            "Final Trend Verdict": self.final_trend_verdict if self.final_trend_verdict else "N/A",
            "Polarity Flip (Old Resistance)": "Yes" if self.is_polarity_flip else "No",
            "Top-Down Alignment (D/W/M)": self.topdown_alignment if self.topdown_alignment else "N/A",
            "Dist from 52W High (%)": round(self.dist_from_52wk_high_pct, 2),
            "Near 52W High (Buy-on-Dip)": "Yes" if self.near_52wk_high else "No",
            "Dist from 3M High (%)": round(self.dist_from_3m_high_pct, 2),
            "Near 3M High": "Yes" if self.near_3m_high else "No",
            "Dist from 6M High (%)": round(self.dist_from_6m_high_pct, 2),
            "Near 6M High": "Yes" if self.near_6m_high else "No",
            "Trend Strength (Windows Hit)": self.trend_strength_label if self.trend_strength_label else "0/3",
            "Trend Strength Bonus": self.trend_strength_bonus,
            "Strong Move (Blue Flag)": "Yes" if self.is_strong_move else "No",
            "Strength Score": self.score,
        }

# ======================= NOTEBOOK CELL 25 =======================

def _is_marubozu(row: pd.Series, cfg: Config) -> bool:
    rng = row["High"] - row["Low"]
    if rng <= 0: return False
    return (abs(row["Close"] - row["Open"]) / rng) >= cfg.marubozu_body_ratio


def _is_bullish_engulfing(prev_row: pd.Series, row: pd.Series) -> bool:
    if not (prev_row["Close"] < prev_row["Open"] and row["Close"] > row["Open"]):
        return False
    return (row["Open"] <= prev_row["Close"]) and (row["Close"] >= prev_row["Open"])


def _measure_legout_arr(o, h, l, c, breakout_idx, proximal, cfg, n,
                        lookahead_bars=None, min_move=None, base_high=None,
                        min_body_ratio=None, use_aggregate=False, directional_theta=None):
    if lookahead_bars is None: lookahead_bars = cfg.legout_lookahead_bars
    if min_move is None:       min_move = 6.0
    if min_body_ratio is None: min_body_ratio = cfg.min_body_to_range_ratio
    if directional_theta is None: directional_theta = 0.66
    end_idx = min(breakout_idx + lookahead_bars, n)
    if end_idx <= breakout_idx or proximal <= 0:
        return 0.0, 0.0, 0, False, False, False, False, False

    closes = c[breakout_idx:end_idx]
    n_bars = len(closes)

    def _quality_up_to(pos):
        seg_end = breakout_idx + pos + 1
        oo = o[breakout_idx:seg_end]; hh = h[breakout_idx:seg_end]
        ll = l[breakout_idx:seg_end]; cc = c[breakout_idx:seg_end]
        rng = hh - ll; valid = rng > 0
        body_ratio_arr = np.zeros_like(rng)
        body_ratio_arr[valid] = np.abs(cc[valid] - oo[valid]) / rng[valid]
        body_ratios = body_ratio_arr[valid]
        avg = float(body_ratios.mean()) if body_ratios.size else 0.0
        return avg, body_ratio_arr, valid

    running_best_close = -np.inf; running_best_pos = 0
    last_move_pct, last_body_ratio = 0.0, 0.0
    chosen_pos, chosen_move_pct, chosen_body_ratio = None, 0.0, 0.0
    chosen_explosive = False
    chosen_aggregate = False
    green_count = 0
    agg_open = o[breakout_idx]

    for k in range(n_bars):
        if closes[k] > running_best_close:
            running_best_close = closes[k]; running_best_pos = k
        move_pct_k = (running_best_close - proximal) / proximal * 100
        avg_body_ratio_k, _, _ = _quality_up_to(running_best_pos)
        last_move_pct, last_body_ratio = move_pct_k, avg_body_ratio_k

        bar_idx = breakout_idx + k
        bar_rng = h[bar_idx] - l[bar_idx]
        own_move_pct  = (c[bar_idx] - proximal) / proximal * 100
        own_body_ratio = (abs(c[bar_idx] - o[bar_idx]) / bar_rng) if bar_rng > 0 else 0.0
        is_explosive_k = (own_move_pct >= cfg.single_candle_explosive_pct and
                          own_body_ratio >= cfg.single_candle_min_quality)

        if c[bar_idx] > o[bar_idx]: green_count += 1
        green_ratio_k = green_count / (k + 1)

        if chosen_pos is None and is_explosive_k:
            chosen_pos = k; chosen_move_pct = max(own_move_pct, move_pct_k)
            chosen_body_ratio = own_body_ratio; chosen_explosive = True; break

        if chosen_pos is None and move_pct_k >= min_move and avg_body_ratio_k >= min_body_ratio:
            chosen_pos = running_best_pos; chosen_move_pct = move_pct_k
            chosen_body_ratio = avg_body_ratio_k; chosen_explosive = False; break

        # v4.7: aggregate (block) leg-out path — treat bars breakout_idx..bar_idx as one
        # candle (block Open -> this bar's Close, over block High/Low). Qualifies only if
        # the move also clears min_move AND the block is directionally consistent (>= theta
        # of bars closed green), so a volatile chop with one lucky wide wick can't sneak in.
        if chosen_pos is None and use_aggregate and move_pct_k >= min_move:
            agg_high_k = h[breakout_idx: bar_idx + 1].max()
            agg_low_k  = l[breakout_idx: bar_idx + 1].min()
            agg_rng_k  = agg_high_k - agg_low_k
            agg_ratio_k = (abs(c[bar_idx] - agg_open) / agg_rng_k) if agg_rng_k > 0 else 0.0
            if agg_ratio_k >= min_body_ratio and green_ratio_k >= directional_theta:
                chosen_pos = k; chosen_move_pct = move_pct_k
                chosen_body_ratio = agg_ratio_k; chosen_explosive = False; chosen_aggregate = True
                break

    if chosen_pos is None:
        chosen_pos = running_best_pos; chosen_move_pct = last_move_pct
        chosen_body_ratio = last_body_ratio; chosen_explosive = False

    _, body_ratio_arr, valid = _quality_up_to(chosen_pos)
    has_marubozu = bool(valid.any() and (body_ratio_arr[valid] >= cfg.marubozu_body_ratio).any())

    is_engulfing = False
    if breakout_idx >= 1:
        prev_bearish = c[breakout_idx-1] < o[breakout_idx-1]
        cur_bullish  = c[breakout_idx]   > o[breakout_idx]
        if prev_bearish and cur_bullish:
            is_engulfing = (o[breakout_idx] <= c[breakout_idx-1]) and (c[breakout_idx] >= o[breakout_idx-1])

    is_gap_up = False
    if base_high is not None:
        is_gap_up = bool(o[breakout_idx] > base_high)

    return (float(chosen_move_pct), chosen_body_ratio, int(chosen_pos+1), has_marubozu,
            is_engulfing, chosen_explosive, is_gap_up, chosen_aggregate)


def _measure_profit_vacuum_arr(c, breakout_idx, bars_to_best, proximal, cfg, n, lookahead_bars=None):
    if lookahead_bars is None: lookahead_bars = cfg.legout_lookahead_bars
    start_idx = breakout_idx + bars_to_best
    end_idx   = min(start_idx + lookahead_bars, n)
    if start_idx >= n or proximal <= 0 or end_idx <= start_idx:
        return 0.0
    best_close = c[start_idx:end_idx].max()
    return float(max(0.0, (best_close - proximal) / proximal * 100))


def detect_zones(df: pd.DataFrame, symbol: str, timeframe: str, cfg: Config) -> List[DemandZone]:
    """Scan a single-timeframe OHLCV DataFrame for DBR/RBR demand zones.

    FIX 2: proximal = base_high.max() (was max(Open, Close) — undershoots on HTF).
    FIX 6: min_body_to_range_ratio is now looked up per TF from cfg.min_body_ratio_by_tf.
    v5.17: also stamps base_wick_high on the zone -- the base candle's own wick High
    (base_high_arr.max(), same as base_block_high already computed below), regardless
    of whether proximal itself is body- or wick-based for this TF. Used exclusively by
    evaluate_wick_touch() so the wick-touch check always uses the true candle wick as
    its upper bound, even on D/W/M where proximal (score/display) stays body-based.
    """
    zones: List[DemandZone] = []
    if df is None or len(df) < (cfg.min_base_bars + 2):
        return zones

    df = df.sort_index(); n = len(df)
    min_move       = cfg.min_displacement_pct_by_tf.get(timeframe, 6.0)
    lookahead_bars = cfg.legout_lookahead_bars_by_tf.get(timeframe, cfg.legout_lookahead_bars)
    # FIX 6 — per-TF body/range ratio
    min_body_ratio = cfg.min_body_ratio_by_tf.get(timeframe, cfg.min_body_to_range_ratio)
    # v4.7 — aggregate block-ratio leg-out path (Q/H/Y only, see Config)
    use_aggregate     = timeframe in cfg.legout_aggregate_ratio_tfs
    directional_theta = cfg.legout_directional_theta_by_tf.get(timeframe, 0.66)

    o = df["Open"].to_numpy(); h = df["High"].to_numpy()
    l = df["Low"].to_numpy();  c = df["Close"].to_numpy()
    idx = df.index

    body = np.abs(c - o); rng = h - l
    base_ratio_threshold = cfg.base_candle_body_ratio_by_tf.get(timeframe, cfg.base_candle_body_ratio_default)
    is_base_arr = np.where(rng == 0, True, (body / np.where(rng == 0, 1, rng)) <= base_ratio_threshold)

    i = 0; consumed_until = -1
    while i <= n - cfg.min_base_bars - 2:
        if i <= consumed_until: i += 1; continue

        is_bearish_legin = c[i] < o[i]; is_bullish_legin = c[i] > o[i]
        if not (is_bearish_legin or is_bullish_legin): i += 1; continue

        zone_type = "DBR" if is_bearish_legin else "RBR"
        legin_range = h[i] - l[i]
        best_candidate = None; best_consumed_until = i

        for base_len in range(cfg.min_base_bars, cfg.max_base_bars + 1):
            base_start_idx = i + 1
            base_end_idx   = base_start_idx + base_len - 1
            breakout_idx   = base_end_idx + 1

            if breakout_idx >= n: break
            if not is_base_arr[base_start_idx: base_end_idx + 1].all(): continue

            base_high_arr  = h[base_start_idx: base_end_idx + 1]
            base_low_arr   = l[base_start_idx: base_end_idx + 1]
            base_open_arr  = o[base_start_idx: base_end_idx + 1]
            base_close_arr = c[base_start_idx: base_end_idx + 1]

            # ── FIX 2 (HTF): proximal = base HIGH wick max, for Q/H/Y ──
            # ── v5.3.2 FIX (D/W/M): proximal = base candle BODY high ──
            if timeframe in cfg.proximal_body_based_tfs:
                base_body_high_arr = np.maximum(base_open_arr, base_close_arr)
                proximal = round(base_body_high_arr.max(), cfg.price_round_decimals)
            else:
                proximal = round(base_high_arr.max(), cfg.price_round_decimals)
            distal   = round(base_low_arr.min(),  cfg.price_round_decimals)

            if proximal <= distal: continue

            if legin_range > 0:
                max_base_range = (base_high_arr - base_low_arr).max()
                if max_base_range > legin_range * (1.0 + cfg.base_compression_pct):
                    continue

            base_block_high = base_high_arr.max()

            # v5.33 FIX 3: Breakout-direction validation for Q/H/Y.
            # The scanner's lookahead window (4-5 bars on Q/H/Y) can find a
            # "displacement" that passes the min_move check even when the
            # FIRST post-base candle moved in the WRONG direction (e.g. a 22%
            # drop after a bullish base, where the scanner picks up a rally
            # 3-4 bars LATER as the "leg-out"). This produced phantom zones at
            # completely wrong price levels. Fix: for Q/H/Y, require the first
            # post-base candle to close in the breakout direction (above
            # proximal for a demand zone) before measuring displacement.
            if timeframe in ("Q", "H", "Y"):
                first_close = c[breakout_idx]
                if first_close < proximal:
                    continue

            move_pct, body_ratio, bars_to_best, has_marubozu, is_engulfing, is_explosive, is_gap_up, is_aggregate = \
                _measure_legout_arr(o, h, l, c, breakout_idx, proximal, cfg, n,
                                    lookahead_bars=lookahead_bars, min_move=min_move,
                                    base_high=base_block_high, min_body_ratio=min_body_ratio,
                                    use_aggregate=use_aggregate, directional_theta=directional_theta)

            if not is_explosive and move_pct < min_move: continue
            if body_ratio < min_body_ratio: continue

            vacuum_pct = _measure_profit_vacuum_arr(c, breakout_idx, bars_to_best, proximal, cfg, n,
                                                    lookahead_bars=lookahead_bars)

            legout_end_idx = min(breakout_idx + bars_to_best - 1, n - 1)
            candidate = DemandZone(
                symbol=symbol, timeframe=timeframe, zone_type=zone_type,
                proximal=proximal, distal=distal,
                base_start=idx[base_start_idx], base_end=idx[base_end_idx],
                breakout_date=idx[legout_end_idx], base_bars=base_len,
                displacement_pct=move_pct, candle_quality=body_ratio,
                is_marubozu=has_marubozu, is_engulfing=is_engulfing,
                is_single_candle_explosive=is_explosive,
                is_gap_up_legout=is_gap_up, profit_vacuum_pct=vacuum_pct,
                is_aggregate_legout=is_aggregate,
                base_wick_high=round(float(base_block_high), cfg.price_round_decimals),  # v5.17
            )

            cand_rank = move_pct + (5.0 if is_explosive else 0.0)
            best_rank = ((best_candidate.displacement_pct +
                          (5.0 if best_candidate.is_single_candle_explosive else 0.0))
                         if best_candidate else -1.0)
            if best_candidate is None or cand_rank > best_rank:
                best_candidate = candidate
                # v5.33 FIX 2: consumed_until was breakout_idx + bars_to_best - 1,
                # which skipped the ENTIRE legout window (up to 4-5 bars on Q/H/Y).
                # This caused the scanner to miss valid zones that formed inside
                # the skipped window. Now only consume up to the breakout bar itself.
                best_consumed_until = breakout_idx

        if best_candidate is not None:
            zones.append(best_candidate)
            consumed_until = best_consumed_until; i = consumed_until + 1
        else:
            i += 1

    return zones


# Quick smoke test
if multi_tf_data:
    t0 = next(iter(multi_tf_data))
    smoke_zones = detect_zones(multi_tf_data[t0]["D"], t0, "D", CFG)
    print(f"Detected {len(smoke_zones)} raw zone(s) on {t0} (Daily) before filtering.")


# ======================= NOTEBOOK CELL 27 =======================

# ── Section 7b: HTF Leg-Out → Daily Base Lookup ─────────────────────────────
# FIX 7: window_end = breakout_dt (was breakout_dt + 5 BDay → future data leakage)

def _find_daily_base_for_htf_zone(zone: DemandZone, daily_df: pd.DataFrame, cfg: Config) -> Optional["DemandZone"]:
    if daily_df is None or daily_df.empty:
        return None
    breakout_dt = zone.breakout_date
    try:
        # FIX 7: use breakout_dt as window_end (no +5 BDay future buffer)
        window_end   = breakout_dt
        lookup_window = cfg.htf_daily_lookup_window_by_tf.get(
            zone.timeframe, cfg.htf_daily_lookup_window)  # v5.1: per-TF window
        window_start = breakout_dt - pd.offsets.BDay(lookup_window)
        daily_slice  = daily_df.loc[(daily_df.index >= window_start) & (daily_df.index <= window_end)].copy()
    except Exception:
        return None

    if len(daily_slice) < 4:
        return None
    daily_slice = daily_slice.iloc[:-1]   # drop incomplete bar
    if len(daily_slice) < 4:
        return None

    daily_cfg = copy.copy(cfg)
    daily_cfg.min_displacement_pct_by_tf = {k: cfg.htf_daily_min_displacement_pct for k in ["D","W","M","Q","H","Y"]}
    daily_cfg.legout_lookahead_bars_by_tf = {k: 3 for k in ["D","W","M","Q","H","Y"]}
    daily_cfg.min_body_ratio_by_tf        = {k: cfg.min_body_to_range_ratio for k in ["D","W","M","Q","H","Y"]}

    try:
        candidate_zones = detect_zones(daily_slice, zone.symbol, "D", daily_cfg)
    except Exception:
        return None

    if not candidate_zones:
        return None

    htf_top = zone.proximal; htf_bot = zone.distal; htf_height = htf_top - htf_bot
    if htf_height <= 0:
        return None

    best_zone, best_overlap = None, 0.0
    for dz in candidate_zones:
        inter_top = min(dz.proximal, htf_top); inter_bot = max(dz.distal, htf_bot)
        intersection = max(0.0, inter_top - inter_bot)
        smaller = min(dz.proximal - dz.distal, htf_height)
        if smaller <= 0: continue
        overlap_ratio = intersection / smaller
        if overlap_ratio >= 0.30 and overlap_ratio > best_overlap:
            best_overlap = overlap_ratio; best_zone = dz

    return best_zone


def apply_htf_daily_refinement(zones: List[DemandZone], daily_df: pd.DataFrame, cfg: Config) -> List[DemandZone]:
    if daily_df is None or daily_df.empty:
        return zones
    refined_count = 0
    for zone in zones:
        if zone.timeframe not in cfg.htf_daily_base_lookup_tfs:
            continue
        daily_base = _find_daily_base_for_htf_zone(zone, daily_df, cfg)
        if daily_base is not None:
            zone.is_daily_refined  = True
            zone.refined_proximal  = daily_base.proximal
            zone.refined_distal    = daily_base.distal
            refined_count += 1
    if refined_count:
        logger.info(f"Daily-refined {refined_count}/{len(zones)} HTF zone(s).")
    return zones


# ======================= NOTEBOOK CELL 29 =======================
def _zone_width_pct(z: DemandZone) -> float:
    top    = z.refined_proximal if z.is_daily_refined else z.proximal
    bottom = z.refined_distal   if z.is_daily_refined else z.distal
    if top <= 0: return float("inf")
    return (top - bottom) / top * 100.0

def apply_width_filter(zones: List[DemandZone], cfg: Config) -> List[DemandZone]:
    """FIX 9 (v4.6): cap is now looked up per-timeframe via max_zone_width_pct_by_tf
    (falls back to the flat max_zone_width_pct for any TF not in the dict)."""
    kept, dropped_widths = [], []
    for z in zones:
        cap = cfg.max_zone_width_pct_by_tf.get(z.timeframe, cfg.max_zone_width_pct)
        w = _zone_width_pct(z)
        if w <= cap:
            kept.append(z)
        else:
            dropped_widths.append(w)

    if dropped_widths:
        by_tf_cap = {}
        for z in zones:
            by_tf_cap.setdefault(z.timeframe, cfg.max_zone_width_pct_by_tf.get(z.timeframe, cfg.max_zone_width_pct))
        caps_used = ", ".join(f"{tf}:{cap}%" for tf, cap in sorted(by_tf_cap.items()))
        logger.info(f"Width filter dropped {len(dropped_widths)} zone(s) "
                    f"(widest dropped={max(dropped_widths):.1f}%). Caps in use -> {caps_used}")
    if kept:
        widest_kept = max(_zone_width_pct(z) for z in kept)
        if dropped_widths or widest_kept > 0:
            pass  # widest_kept available if you want to print it; kept quiet to avoid log spam
    return kept


# ======================= NOTEBOOK CELL 31 =======================

def evaluate_freshness(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> bool:
    """v5.3.6 FIX: "body touch" means the candle's BODY RANGE
    [min(Open,Close), max(Open,Close)] overlapping the zone [distal, proximal]
    -- not just the Close price landing inside the band. The old check
    (`distal <= Close <= proximal`) missed the case where a candle's body
    punches all the way THROUGH the zone (opens above, closes below distal) --
    that candle's Close is below distal so it failed the old point-in-band
    test and the zone stayed "fresh" even though price's body clearly crossed
    the whole zone. Standard interval-overlap test fixes this: body_high >=
    distal AND body_low <= proximal catches every case -- close-inside-band,
    open-inside-band, and a body that fully spans/pierces the zone.
    A wick-only poke (body stays outside the zone, only the shadow reaches in)
    still does NOT count as tested -- that part of the original intent is
    unchanged.
    """
    after = df[df.index > zone.breakout_date]
    if after.empty:
        return True
    if zone.timeframe in cfg.htf_close_based_freshness_tfs:
        body_hi = after[["Open", "Close"]].max(axis=1)
        body_lo = after[["Open", "Close"]].min(axis=1)
        touched = ((body_hi >= zone.distal) & (body_lo <= zone.proximal)).any()
    else:
        touched = ((after["Low"] <= zone.proximal) & (after["High"] >= zone.distal)).any()
    return not touched

def apply_freshness(zones: List[DemandZone], df: pd.DataFrame, cfg: Config, drop_stale: bool = True) -> List[DemandZone]:
    out = []
    for z in zones:
        z.fresh = evaluate_freshness(z, df, cfg)
        if z.fresh or not drop_stale:
            out.append(z)
    return out


# ── v5.12: Wick-touch tracking (user request) ───────────────────────────────
# "Fresh" (evaluate_freshness above) is deliberately BODY/close-based -- a bare
# wick poke into the zone does NOT invalidate freshness, by design. But a
# trader still wants to know, among the fresh zones, which ones are TRULY
# virgin (not even a shadow has ever reached in) vs. which ones have already
# had a wick dip into them once. This is purely an informational flag -- it
# never drops a zone, it only tags it so the Excel output can highlight the
# fully-untouched ones separately.
def evaluate_wick_touch(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> bool:
    """Returns True if ANY candle's wick (High/Low range) has overlapped the
    zone since breakout -- regardless of the timeframe's body/close-based
    freshness rule. Stricter than evaluate_freshness(): a zone can be
    wick_touched=True while still fresh=True.

    v5.17 FIX: the upper bound for THIS check is the base candle's own wick
    High (zone.base_wick_high) -- NOT zone.proximal. On D/W/M, proximal is
    deliberately body-based (tight, institutional-style boundary used for
    scoring/R:R/display -- see FIX 2 / v5.3.2) so it stays unchanged. But a
    price poking back up into the base candle's upper wick (the zone as it
    visually appears on a chart, e.g. TradingView) IS a genuine retest for
    the purpose of this informational flag. Example: a Monthly base candle
    with Open=8540, High=9009, Close=8685.5 -> proximal (body-high) stays
    8685.5, but base_wick_high=9009; a later candle with Low=8950 sits
    inside the real (wick) zone even though it never reached body-high, so
    it correctly flags wick_touched=True here.
    On Q/H/Y, proximal is already wick-based (base_high_arr.max()), so
    base_wick_high == proximal there and behaviour is unchanged.
    Falls back to zone.proximal if base_wick_high wasn't stamped (e.g.
    zones constructed directly in tests without it) -- preserves prior
    behaviour for those callers.
    """
    after = df[df.index > zone.breakout_date]
    if after.empty:
        return False
    upper_bound = zone.base_wick_high if zone.base_wick_high > 0 else zone.proximal
    touched = (after["Low"] <= upper_bound) & (after["High"] >= zone.distal)
    return bool(touched.any())


def apply_wick_touch_flag(zones: List[DemandZone], df: pd.DataFrame, cfg: Config) -> List[DemandZone]:
    for z in zones:
        z.wick_touched = evaluate_wick_touch(z, df, cfg)
    return zones


# ── v5.25 FIX (superseded v5.24's distal-based rebasing -- see docstring below) ──
def measure_total_rally(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> Tuple[float, float, int, float]:
    """Returns (total_rally_pct, continued_move_pct, rally_candles, legout_move_pct).

    v5.26 FIX (follow-up bug report, Hinglish): "Legout candle 7 April 26 ki hai, 2.92%, but
    Excel mein 6.28% dikha raha hai." v5.25 set legout_move_pct = zone.displacement_pct, which
    is a BEST-OF-WINDOW figure -- detect_zones()/_measure_legout_arr() scans up to
    legout_lookahead_bars_by_tf candles and picks whichever running-best CLOSE first clears
    min_displacement_pct_by_tf (6.0% for Daily). If the first candle after the base only moves
    2.92% (below the 6% Daily floor), the scanner correctly looks 1-2 candles further to find a
    close that clears 6% -- and that multi-candle figure (6.28%) is what zone.displacement_pct
    held. Right for GATING/scoring (unchanged, still drives zone qualification and score_zone())
    -- wrong for a column literally labelled "Leg-Out Move %", which the user (correctly) expects
    to be the single candle that broke out of the base, not a 2-3 day blend.

    User's exact definitions (Hinglish), now implemented as three DISTINCT numbers:
      - Leg-Out Move %    = proximal -> the SINGLE first candle right after the base. One candle.
      - Total Rally %     = proximal -> peak, running until the first RED candle appears
                             (unchanged from v5.25) -- this window now correctly INCLUDES every
                             candle from the first post-base candle onward (v5.25 accidentally
                             started its search at zone.breakout_date, which can already be 2-3
                             candles into the window when bars_to_best > 1 -- silently dropping
                             the early candles' highs from the peak search entirely).
      - Continuation Move % = Total Rally % - Leg-Out Move % (still a valid, non-negative split).

    zone.displacement_pct itself is NOT touched by this fix -- it keeps gating
    min_displacement_pct_by_tf and feeding score_zone() exactly as before.
    """
    proximal = zone.proximal
    distal   = zone.distal
    if (proximal <= 0 or distal <= 0 or zone.base_end not in df.index
            or zone.breakout_date not in df.index):
        return 0.0, 0.0, 0, 0.0

    base_end_pos = df.index.get_loc(zone.base_end)
    first_candle_pos = base_end_pos + 1
    if first_candle_pos >= len(df):
        return 0.0, 0.0, 0, 0.0
    breakout_pos = df.index.get_loc(zone.breakout_date)

    # v5.26: candles from the first post-base candle through the qualifying breakout bar
    # (inclusive) -- these BUILT the leg-out itself, never a "retest"; v5.25 skipped them
    # in the peak search whenever bars_to_best > 1.
    legout_window = df.iloc[first_candle_pos: breakout_pos + 1]

    after = df[df.index > zone.breakout_date]
    if zone.timeframe in cfg.htf_close_based_freshness_tfs:
        body_hi = after[["Open", "Close"]].max(axis=1)
        body_lo = after[["Open", "Close"]].min(axis=1)
        touched = (body_hi >= zone.distal) & (body_lo <= zone.proximal)
    else:
        touched = (after["Low"] <= zone.proximal) & (after["High"] >= zone.distal)
    touched_arr = touched.to_numpy()
    retest_cutoff = int(touched_arr.argmax()) if touched_arr.any() else len(after)
    post_breakout_window = after.iloc[:retest_cutoff]

    search_space = pd.concat([legout_window, post_breakout_window])
    if search_space.empty:
        return 0.0, 0.0, 0, 0.0

    # v5.26 FIX #1: Leg-Out Move % = the single first candle's own Close, not a best-of-window figure.
    first_close = float(search_space["Close"].iloc[0])
    legout_move_pct = round((first_close - proximal) / proximal * 100.0, 2)

    # Total Rally %: running-best High from the first post-base candle, stop at the first RED candle
    # (unchanged rule from v5.25 -- only the window this runs over is now correct/complete).
    o_arr = search_space["Open"].to_numpy()
    c_arr = search_space["Close"].to_numpy()
    h_arr = search_space["High"].to_numpy()
    running_best = -np.inf
    peak_pos = 0
    for k in range(len(search_space)):
        if h_arr[k] > running_best:
            running_best = h_arr[k]; peak_pos = k
        if k > 0 and c_arr[k] < o_arr[k]:
            break

    peak_val  = float(running_best)
    peak_date = search_space.index[peak_pos]

    total_rally_pct    = round((peak_val - proximal) / proximal * 100.0, 2)
    continued_move_pct = round(max(total_rally_pct - legout_move_pct, 0.0), 2)
    rally_candles       = int(df.index.get_loc(peak_date) - first_candle_pos + 1)

    return total_rally_pct, continued_move_pct, rally_candles, legout_move_pct


def apply_total_rally(zones: List[DemandZone], df: pd.DataFrame, cfg: Config) -> List[DemandZone]:
    for z in zones:
        z.total_rally_pct, z.continued_move_pct, z.rally_candles, z.legout_move_pct = measure_total_rally(z, df, cfg)
    return zones


# ── v5.24: "Strong Move" blue flag (user request) ───────────────────────────
# Daily zone with Total Rally %% > 15, or Weekly zone with Total Rally %% > 25,
# gets flagged so the Excel output can highlight it in blue. Any TF without an
# entry in cfg.strong_move_min_pct_by_tf is never flagged.
def apply_strong_move_flag(zones: List[DemandZone], cfg: Config) -> List[DemandZone]:
    for z in zones:
        threshold = cfg.strong_move_min_pct_by_tf.get(z.timeframe)
        z.is_strong_move = bool(threshold is not None and z.total_rally_pct > threshold)
    return zones


# ── v5.61: weak-zone filter -- minimum Total Rally floor per timeframe ─────────────
RALLY_FLOOR_LOG = []   # (symbol, tf, leg_out %, total_rally %, floor %) for every dropped zone


def apply_rally_floor(zones: List[DemandZone], cfg: Config) -> List[DemandZone]:
    """Drops WEAK zones: Leg-Out Move % AND Total Rally % both below the TF floor.
    Expects apply_total_rally() to have run (needs legout_move_pct / total_rally_pct).
    rally_candles == 0 means 'could not be measured' (data gap) -> kept, never dropped blindly."""
    if not getattr(cfg, "rally_floor_enabled", False):
        return zones
    kept = []
    for z in zones:
        floor = cfg.rally_floor_pct_by_tf.get(z.timeframe)
        if floor is None or getattr(z, "rally_candles", 0) == 0:
            kept.append(z); continue
        best = max(z.legout_move_pct, z.total_rally_pct)
        if best >= floor:
            kept.append(z)
        else:
            RALLY_FLOOR_LOG.append((z.symbol, z.timeframe, round(z.legout_move_pct, 2),
                                    round(z.total_rally_pct, 2), floor))
    return kept


# ======================= NOTEBOOK CELL 33 =======================

def classify_distance(zone: DemandZone, current_price: float, cfg: Config) -> Tuple[Optional[str], float]:
    """
    FIX 1: far_max_pct is now looked up per-TF from cfg.far_max_pct_by_tf.
    D/W = 15%, M = 30%, Q = 40%, H = 50%, Y = 60%.
    """
    if zone.proximal == 0:
        return None, np.nan
    gap_pct = (current_price - zone.proximal) / zone.proximal * 100
    far_max = cfg.far_max_pct_by_tf.get(zone.timeframe, cfg.far_max_pct)

    if gap_pct < cfg.near_min_pct:
        return None, round(gap_pct, 3)
    elif gap_pct <= cfg.near_max_pct:
        label = "NEAR"
    elif gap_pct <= cfg.approaching_max_pct:
        label = "APPROACHING"
    elif gap_pct <= far_max:
        label = "FAR AWAY"
    else:
        return None, round(gap_pct, 3)

    return label, round(gap_pct, 3)

def apply_distance(zones: List[DemandZone], current_price: float, cfg: Config) -> List[DemandZone]:
    """v5.1 FIX: exclusion is now per-TF. D/W keep the old strict behaviour
    (only NEAR/APPROACHING/FAR AWAY zones survive). M/Q/H/Y default to NOT
    excluding on distance -- an old Yearly/Quarterly zone far below today's
    price is still a real zone, not noise, and shouldn't be silently
    dropped. Zones kept purely because of this relaxation get distance_status
    = "OUT OF RANGE" instead of a blank string, so they're still visually
    distinguishable in the Excel output from a true NEAR/APPROACHING/FAR AWAY
    zone (which keeps the coloured Status cell)."""
    out = []
    for z in zones:
        label, gap = classify_distance(z, current_price, cfg)
        # v5.1.1 FIX: legacy flat flag is a master switch. If someone sets
        # cfg.exclude_outside_bands = False (old-style, global), that now
        # disables exclusion everywhere regardless of the per-TF dict --
        # preserves backward compatibility. When the legacy flag is left at
        # its default (True), the per-TF dict governs fine-grained behaviour.
        exclude_this_tf = cfg.exclude_outside_bands and cfg.exclude_outside_bands_by_tf.get(z.timeframe, True)
        if label is None and exclude_this_tf:
            continue
        z.distance_status = label or ("OUT OF RANGE" if not exclude_this_tf else "")
        z.distance_pct    = gap
        out.append(z)
    return out


# ======================= NOTEBOOK CELL 35 =======================

def score_zone(zone: DemandZone, cfg: Config) -> Tuple[float, str]:
    cap = cfg.displacement_cap_pct_by_tf.get(zone.timeframe, 25.0)
    displacement_component = min(zone.displacement_pct / cap, 1.0) * cfg.score_weight_displacement

    quality_base = min(zone.candle_quality, 1.0); bonus_mult = 1.0
    if zone.is_marubozu:  bonus_mult += 0.15
    if zone.is_engulfing: bonus_mult += 0.15
    quality_component = min(quality_base * bonus_mult, 1.0) * cfg.score_weight_candle_quality

    base_span         = max(cfg.max_base_bars - cfg.min_base_bars, 1)
    tightness_ratio   = 1.0 - ((zone.base_bars - cfg.min_base_bars) / base_span)
    tightness_component = max(tightness_ratio, 0.0) * cfg.score_weight_base_tightness

    vacuum_component = (min(zone.profit_vacuum_pct / cap, 1.0) * cfg.score_weight_profit_vacuum) if cap > 0 else 0.0

    subtotal  = min(displacement_component + quality_component + tightness_component + vacuum_component, 100.0)
    htf_bonus = cfg.htf_strength_bonus.get(zone.timeframe, 0.0)

    explosive_bonus = cfg.score_weight_explosive_candle if zone.is_single_candle_explosive else 0.0
    aggregate_bonus = cfg.score_weight_aggregate_legout if zone.is_aggregate_legout else 0.0

    gap_up_bonus    = cfg.gap_up_legout_bonus if zone.is_gap_up_legout else 0.0
    daily_ref_bonus = cfg.score_weight_daily_refined if zone.is_daily_refined else 0.0

    total = min(subtotal + htf_bonus + explosive_bonus + aggregate_bonus + gap_up_bonus + daily_ref_bonus, 100.0)

    breakdown = (f"disp={displacement_component:.1f} qual={quality_component:.1f} "
                 f"tight={tightness_component:.1f} vac={vacuum_component:.1f} "
                 f"htf_bonus={htf_bonus} exp={explosive_bonus} agg={aggregate_bonus} "
                 f"gap={gap_up_bonus} ref={daily_ref_bonus}")
    return round(total, 1), breakdown

def apply_scoring(zones: List[DemandZone], cfg: Config) -> List[DemandZone]:
    for z in zones:
        z.score, z.score_breakdown = score_zone(z, cfg)
    return zones


# ======================= NOTEBOOK CELL 37 =======================

def keep_best_per_symbol(zones: List[DemandZone], cfg: Config) -> List[DemandZone]:
    from collections import defaultdict
    buckets = defaultdict(list)
    for z in zones:
        buckets[z.symbol].append(z)
    out = []
    for sym, zlist in buckets.items():
        zlist.sort(key=lambda z: z.score, reverse=True)
        out.extend(zlist[:cfg.keep_best_n_per_symbol_per_tf])
    return out


# ======================= NOTEBOOK CELL 39 =======================

def find_nested_pairs(all_zones: Dict[str, List[DemandZone]], cfg: Config,
                      prices: Dict[str, float] = None) -> pd.DataFrame:
    # v5.28 FIX (user report): Nested_Zones had no Current Price / Distance %%
    # / freshness visibility at all, so there was no way to tell a tradeable-now
    # pair from one that's already 30%% away or already wick-tested. Also closed
    # the HTF wick-touch loophole (Q/H/Y previously counted as "fresh" even after
    # a wick pierced them) -- both legs of a nested pair must now be genuinely
    # untouched, not just "body-fresh".
    prices = prices or {}
    tf_order = cfg.tf_rank
    rows = []
    symbols = set()
    for tf_zones in all_zones.values():
        for z in tf_zones:
            symbols.add(z.symbol)

    for symbol in symbols:
        sym_zones = {tf: [z for z in zones if z.symbol == symbol]
                     for tf, zones in all_zones.items()}
        cur_price = prices.get(symbol, np.nan)
        for i_idx, tf_lower in enumerate(tf_order):
            for tf_higher in tf_order[i_idx+1:]:
                for lz in sym_zones.get(tf_lower, []):
                    for hz in sym_zones.get(tf_higher, []):
                        # v5.28: virgin-only gate -- both legs must be fresh AND
                        # never wick-touched, or the pair is dropped entirely.
                        if not (lz.fresh and hz.fresh and not lz.wick_touched and not hz.wick_touched):
                            continue
                        inter_top = min(lz.proximal, hz.proximal)
                        inter_bot = max(lz.distal,   hz.distal)
                        intersection = max(0.0, inter_top - inter_bot)
                        smaller = min(lz.proximal - lz.distal, hz.proximal - hz.distal)
                        if smaller <= 0: continue
                        overlap = intersection / smaller * 100
                        if overlap >= cfg.overlap_threshold_pct:
                            rows.append({
                                "Symbol":          symbol,
                                "Current Price":   round(cur_price, 2) if not np.isnan(cur_price) else np.nan,
                                "Lower TF":        tf_lower,
                                "Higher TF":       tf_higher,
                                "Lower Zone Top":  lz.proximal,
                                "Lower Zone Bot":  lz.distal,
                                "Lower Dist %":    lz.distance_pct,
                                "Lower Status":    lz.distance_status,
                                "Higher Zone Top": hz.proximal,
                                "Higher Zone Bot": hz.distal,
                                "Higher Dist %":   hz.distance_pct,
                                "Higher Status":   hz.distance_status,
                                "Overlap %":       round(overlap, 1),
                                "Lower Score":     lz.score,
                                "Higher Score":    hz.score,
                                "Strength Score":  max(lz.score, hz.score),
                            })
    df = pd.DataFrame(rows)
    if not df.empty:
        # v5.28: rank tradeable-now setups first -- closest to current price
        # (Lower Dist %%, since the lower-TF zone is the actual entry trigger),
        # Strength Score only as the tie-break, not the primary sort.
        df = df.sort_values(["Lower Dist %", "Strength Score"],
                            ascending=[True, False]).reset_index(drop=True)
    return df


def find_confluence_zones(all_zones: Dict[str, List[DemandZone]], cfg: Config,
                          prices: Dict[str, float] = None) -> pd.DataFrame:
    # v5.28 FIX: same virgin-only gate + Current Price / Distance %% visibility
    # as find_nested_pairs above -- see that function's comment for rationale.
    prices = prices or {}
    from collections import defaultdict
    symbols = set()
    for zones in all_zones.values():
        for z in zones:
            symbols.add(z.symbol)

    rows = []
    for symbol in symbols:
        sym_all = [z for zones in all_zones.values() for z in zones if z.symbol == symbol]
        if not sym_all: continue
        cur_price = prices.get(symbol, np.nan)
        clusters = []
        for z in sym_all:
            merged = False
            for cl in clusters:
                rep = cl[0]
                inter_top = min(z.proximal, rep.proximal)
                inter_bot = max(z.distal,   rep.distal)
                intersection = max(0.0, inter_top - inter_bot)
                smaller = min(z.proximal - z.distal, rep.proximal - rep.distal)
                if smaller > 0 and intersection / smaller * 100 >= cfg.overlap_threshold_pct:
                    cl.append(z); merged = True; break
            if not merged:
                clusters.append([z])

        for cl in clusters:
            if len(cl) < 2: continue
            # v5.28: drop any cluster containing even one stale or wick-touched
            # zone -- closes the HTF (Q/H/Y) wick-touch loophole here too, so
            # Confluence_Zones only ever surfaces fully virgin clusters.
            if any((not z.fresh) or z.wick_touched for z in cl):
                continue
            tfs = list({z.timeframe for z in cl})
            best_z = max(cl, key=lambda z: z.score)
            tf_bonus = sum(cfg.htf_strength_bonus.get(tf, 0) for tf in tfs)
            confluence_score = min(best_z.score + tf_bonus * 0.5, 100.0)
            rows.append({
                "Symbol":           symbol,
                "Current Price":    round(cur_price, 2) if not np.isnan(cur_price) else np.nan,
                "Timeframes":       "+".join(sorted(tfs, key=lambda t: cfg.tf_rank.index(t))),
                "TF Count":         len(tfs),
                "Zone Top":         best_z.proximal,
                "Zone Bot":         best_z.distal,
                "Dist %":           best_z.distance_pct,
                "Status":           best_z.distance_status,
                "Strength Score":   best_z.score,
                "Confluence Score": round(confluence_score, 1),
            })

    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.sort_values(["Dist %", "Confluence Score"],
                            ascending=[True, False]).reset_index(drop=True)
    return df


# ======================= NOTEBOOK CELL 41 =======================
# ── v5.1: EMA trend context (informational tag) ─────────────────────────────
def compute_trend_context(daily_df: pd.DataFrame, cfg: Config) -> str:
    """Tags the symbol's CURRENT trend regime using daily EMAs. Purely
    informational -- never gates a zone, just gives the trader quick context
    (e.g. don't be surprised a demand zone in a STRONG DOWNTREND keeps
    failing)."""
    if daily_df is None or daily_df.empty:
        return "N/A"
    span_fast, span_slow = cfg.ema_periods[0], cfg.ema_periods[1]
    close = daily_df["Close"].dropna()
    if len(close) < span_slow:
        return "N/A"
    ema_fast = close.ewm(span=span_fast, adjust=False).mean().iloc[-1]
    ema_slow = close.ewm(span=span_slow, adjust=False).mean().iloc[-1]
    last = close.iloc[-1]
    if last > ema_fast > ema_slow:
        return "STRONG UPTREND"
    if last > ema_slow:
        return "UPTREND"
    if last < ema_fast < ema_slow:
        return "STRONG DOWNTREND"
    if last < ema_slow:
        return "DOWNTREND"
    return "SIDEWAYS"


# ── v5.1: Multi-timeframe confluence score boost ────────────────────────────
def _overlap_pct(z1: DemandZone, z2: DemandZone) -> float:
    inter_top = min(z1.proximal, z2.proximal)
    inter_bot = max(z1.distal,   z2.distal)
    intersection = max(0.0, inter_top - inter_bot)
    smaller = min(z1.proximal - z1.distal, z2.proximal - z2.distal)
    if smaller <= 0:
        return 0.0
    return intersection / smaller * 100.0


def apply_confluence_boost(per_tf: Dict[str, List[DemandZone]], cfg: Config) -> Dict[str, List[DemandZone]]:
    """Runs on one symbol's already-final per-TF zone dict. Any zone that
    overlaps (>= overlap_threshold_pct) a zone in a DIFFERENT timeframe gets
    +confluence_score_bonus (capped at 100) and is tagged is_confluence=True
    with the overlapping TF(s) recorded. This surfaces the same signal the
    Nested_Zones / Confluence_Zones report sheets already compute, but as a
    visible bump on the actual zone row in the main per-TF sheets."""
    tf_list = [tf for tf in cfg.tf_rank if per_tf.get(tf)]
    for i, tf_a in enumerate(tf_list):
        for tf_b in tf_list[i + 1:]:
            for za in per_tf[tf_a]:
                for zb in per_tf[tf_b]:
                    if _overlap_pct(za, zb) >= cfg.overlap_threshold_pct:
                        for z, other_tf in ((za, tf_b), (zb, tf_a)):
                            z.is_confluence = True
                            z.score = min(z.score + cfg.confluence_score_bonus, 100.0)
                            tags = set(z.confluence_tfs.split(",")) if z.confluence_tfs else set()
                            tags.discard("")
                            tags.add(other_tf)
                            z.confluence_tfs = ",".join(sorted(tags))
    return per_tf


# ======================= NOTEBOOK CELL 43 =======================

# ── Section 13c: Book-Exact Scoring (Frank Miller) ──────────────────────────

def _real_supply_zone_from_inverted(df: pd.DataFrame, symbol: str, timeframe: str,
                                     cfg: Config) -> List[dict]:
    """Finds SUPPLY zones by mirroring price (negate O/H/L/C, swapping High/Low)
    and re-running the existing demand-zone detector on the mirrored series.
    A rally in mirrored space is a decline in real space, so a 'demand zone'
    found on the mirror is a genuine supply zone once flipped back. This lets
    us find the book's 'next opposing zone' for Risk/Reward without writing a
    second detection engine from scratch."""
    if df is None or df.empty:
        return []
    inv = pd.DataFrame({
        "Open":  -df["Open"],
        "High":  -df["Low"],
        "Low":   -df["High"],
        "Close": -df["Close"],
        "Volume": df["Volume"] if "Volume" in df.columns else 0,
    }, index=df.index)
    try:
        mirrored = detect_zones(inv, symbol, timeframe, cfg)
    except Exception:
        return []
    out = []
    for z in mirrored:
        out.append({
            "proximal": round(-z.proximal, cfg.price_round_decimals),  # near/lower border
            "distal":   round(-z.distal,   cfg.price_round_decimals),  # far/upper border
            "breakout_date": z.breakout_date,
        })
    return out


def count_retests(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> int:
    """Graduated freshness: counts distinct visits to the zone after breakout
    (a run of consecutive touching bars counts as ONE retest, matching how the
    book talks about 'the price tested the zone' as a single event)."""
    after = df[df.index > zone.breakout_date]
    if after.empty:
        return 0
    if zone.timeframe in cfg.htf_close_based_freshness_tfs:
        touch = (after["Close"] <= zone.proximal) & (after["Close"] >= zone.distal)
    else:
        touch = (after["Low"] <= zone.proximal) & (after["High"] >= zone.distal)
    touch = touch.to_numpy()
    retests, prev = 0, False
    for t in touch:
        if t and not prev:
            retests += 1
        prev = t
    return retests


def check_original_zone(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> bool:
    """A zone is 'original' if the candle right before its leg-in is a genuine
    directional candle, not another basing/consolidation candle (which would
    mean this zone is just a reaction sitting inside a prior zone)."""
    idx = df.index
    try:
        legin_pos = idx.get_loc(zone.base_start) - 1
        check_pos = legin_pos - 1
    except KeyError:
        return True
    if check_pos < 0:
        return True
    row = df.iloc[check_pos]
    rng = row["High"] - row["Low"]
    if rng <= 0:
        return True
    body_ratio = abs(row["Close"] - row["Open"]) / rng
    base_ratio_threshold = cfg.base_candle_body_ratio_by_tf.get(
        zone.timeframe, cfg.base_candle_body_ratio_default)
    is_prior_base_candle = body_ratio <= base_ratio_threshold
    return not is_prior_base_candle


def compute_risk_reward(zone: DemandZone, df: pd.DataFrame, cfg: Config,
                        supply_zones: Optional[List[dict]] = None) -> Tuple[float, str]:
    """Reward target = nearest SUPPLY zone above the demand zone (book: 'take-profit
    placed at the next opposing zone'). Falls back to the highest high made since
    breakout (a swing-high proxy) if no supply zone is found above — tagged so you
    can tell the two apart in the output."""
    top = zone.refined_proximal if zone.is_daily_refined else zone.proximal
    bot = zone.refined_distal   if zone.is_daily_refined else zone.distal
    risk = top - bot
    if risk <= 0:
        return 0.0, "n/a"

    if supply_zones is None:
        supply_zones = _real_supply_zone_from_inverted(df, zone.symbol, zone.timeframe, cfg)

    candidates = [sz for sz in supply_zones if sz["proximal"] > top]
    if candidates:
        nearest = min(candidates, key=lambda sz: sz["proximal"])
        reward = nearest["proximal"] - top
        return round(reward / risk, 2), "supply-zone"

    after = df[df.index > zone.breakout_date]
    if not after.empty:
        swing_high = after["High"].max()
        if swing_high > top:
            return round((swing_high - top) / risk, 2), "swing-high (approx)"

    return 0.0, "no target found"


def book_score_zone(zone: DemandZone, df: pd.DataFrame, cfg: Config,
                    supply_zones: Optional[List[dict]] = None) -> dict:
    """Frank Miller's 4 compulsory odd-enhancers, scored exactly as in the book
    (max 2 + 2 + 3 + 3 = 10 points), plus the 'original zone' confidence flag."""
    # 1. Strength of departure (reuses candle_quality/marubozu/explosive already computed)
    if zone.is_single_candle_explosive or zone.is_marubozu or zone.candle_quality >= 0.75:
        strength = 2
    elif zone.candle_quality >= 0.55:
        strength = 1
    else:
        strength = 0

    # 2. Time at the zone
    if zone.base_bars <= 3:
        time_score = 2
    elif zone.base_bars <= 5:
        time_score = 1
    else:
        time_score = 0

    # 3. Freshness (graduated)
    retests = count_retests(zone, df, cfg)
    if retests == 0:
        fresh_score = 3.0
    elif retests == 1:
        fresh_score = 1.5
    else:
        fresh_score = 0.0

    # 4. Risk / Reward to next opposing zone
    rr, rr_source = compute_risk_reward(zone, df, cfg, supply_zones=supply_zones)
    if rr >= 3.0:
        rr_score = 3.0
    elif rr >= 1.5:
        rr_score = 1.5
    else:
        rr_score = 0.0

    total = round(strength + time_score + fresh_score + rr_score, 2)
    original = check_original_zone(zone, df, cfg)

    if total >= 9:
        verdict = "TAKE - trade at market/limit"
    elif total >= 7:
        verdict = "CAUTION - wait for confirmation candle"
    else:
        verdict = "AVOID - low probability"

    return {
        "Book Strength (0-2)":      strength,
        "Book Time-at-Zone (0-2)":  time_score,
        "Book Freshness (0-3)":     fresh_score,
        "Book Retests":             retests,
        "Book R:R":                 rr,
        "Book R:R Source":          rr_source,
        "Book R:R Score (0-3)":     rr_score,
        "Book Total Score (/10)":  total,
        "Book Original Zone":       "Yes" if original else "No",
        "Book Verdict":             verdict,
    }


# ======================= NOTEBOOK CELL 45 =======================
# -- Section 13d: Structural Trend (2-Zone-Break Rule) & Type 1 Setup Score --
# "Broken" = a CANDLE CLOSE beyond the zone's far boundary after it formed (a bare
# wick poke does NOT count -- same spirit as the freshness/wick-touch rules already
# used everywhere else in this notebook).

HIGHER_TF_MAP = {"D": "W", "W": "M", "M": "Q", "Q": "H", "H": "Y", "Y": "Y"}


def _zone_is_broken(top: float, bottom: float, breakout_date: pd.Timestamp,
                    df: pd.DataFrame, direction: str) -> bool:
    """direction='down' -> demand zone, broken if a candle CLOSES below `bottom`.
    direction='up'   -> supply zone, broken if a candle CLOSES above `top`."""
    after = df[df.index > breakout_date]
    if after.empty:
        return False
    if direction == "down":
        return bool((after["Close"] < bottom).any())
    return bool((after["Close"] > top).any())


def compute_structural_trend(tf_df: pd.DataFrame, symbol: str, tf: str, cfg: Config,
                             lookback_zones: int = 6) -> str:
    """Walks the most recent demand + supply zones on this timeframe (newest first),
    and applies the user's rule: whichever side (demand-broken / supply-broken) reaches
    a count of 2 FIRST, scanning backwards from the most recent zone, decides the
    structural trend. If neither side reaches 2 within `lookback_zones`, structure is
    SIDEWAYS."""
    if tf_df is None or tf_df.empty:
        return "N/A"

    demand_raw = detect_zones(tf_df, symbol, tf, cfg)
    supply_raw = _real_supply_zone_from_inverted(tf_df, symbol, tf, cfg)

    events = []
    for z in demand_raw:
        broken = _zone_is_broken(z.proximal, z.distal, z.breakout_date, tf_df, "down")
        events.append((z.breakout_date, "demand", broken))
    for s in supply_raw:
        broken = _zone_is_broken(s["proximal"], s["distal"], s["breakout_date"], tf_df, "up")
        events.append((s["breakout_date"], "supply", broken))

    if not events:
        return "N/A"

    events.sort(key=lambda e: e[0])       # oldest -> newest
    recent = events[-lookback_zones:]
    recent.reverse()                      # newest -> oldest, per user's rule

    demand_broken, supply_broken = 0, 0
    for _, kind, broken in recent:
        if not broken:
            continue
        if kind == "demand":
            demand_broken += 1
        else:
            supply_broken += 1
        if demand_broken >= 2:
            return "DOWNTREND"
        if supply_broken >= 2:
            return "UPTREND"
    return "SIDEWAYS"


def compute_all_structural_trends(multi_tf: Dict[str, pd.DataFrame], symbol: str,
                                  cfg: Config) -> Dict[str, str]:
    """One structural-trend read per timeframe per symbol -- computed once, reused by
    every zone on that TF."""
    trends = {}
    for tf in cfg.timeframes:
        tf_df = multi_tf.get(tf)
        tf_df_scan = tf_df.iloc[:-1] if (tf_df is not None and len(tf_df) > 1) else tf_df
        trends[tf] = compute_structural_trend(tf_df_scan, symbol, tf, cfg)
    return trends


def location_on_curve_score(zone: DemandZone) -> float:
    """'Bade zone ke andar hai toh chances zyada' -- reuses confluence_tfs (already
    computed by apply_confluence_boost). More higher-TF zones this zone nests inside
    = stronger location on the curve."""
    n_tf = len([t for t in zone.confluence_tfs.split(",") if t]) if zone.confluence_tfs else 0
    if n_tf >= 2:
        return 2.0
    if n_tf == 1:
        return 1.0
    return 0.0


def trend_alignment_score(higher_tf_trend: str) -> float:
    """A demand (buy-side) zone's alignment against the ONE-TF-HIGHER structural
    trend, per the user's 2-zone-break definition."""
    if higher_tf_trend == "UPTREND":
        return 3.0
    if higher_tf_trend == "SIDEWAYS":
        return 1.5
    if higher_tf_trend == "DOWNTREND":
        return 0.0
    return 1.0   # N/A / not enough history yet -- neutral, don't punish or reward


def score_type1_setup(zone: DemandZone, structural_trends: Dict[str, str]) -> dict:
    """Freshness + Strength (from the 13c book score) + Location on Curve (nested
    confluence) + Trend (2-zone-break structure, one TF higher) = 0-10 setup score.
    Type 1 = high score AND full/near-full trend alignment (trading WITH the
    higher-timeframe structure). Type 2 = everything else (counter-trend / weaker
    context) -- still a valid zone, just needs extra confirmation before entry."""
    book = getattr(zone, "book", {})
    freshness = book.get("Book Freshness (0-3)", 0.0)
    strength  = book.get("Book Strength (0-2)", 0.0)

    higher_tf    = HIGHER_TF_MAP.get(zone.timeframe, zone.timeframe)
    higher_trend = structural_trends.get(higher_tf, "N/A")

    location = location_on_curve_score(zone)
    trend    = trend_alignment_score(higher_trend)

    total = round(freshness + strength + location + trend, 2)   # max 3+2+2+3 = 10
    trade_type = ("TYPE 1 (With Trend)" if (total >= 8 and trend >= 2.5)
                  else "TYPE 2 (Counter-Trend / Caution)")

    return {
        "Structural Trend (Higher TF)": higher_trend,
        "Location Score (0-2)":         location,
        "Trend Score (0-3)":            trend,
        "Type1 Setup Score (/10)":      total,
        "Trade Type":                   trade_type,
    }


# ======================= NOTEBOOK CELL 47 =======================
# ── Section 13e (v5.16): Cross-Timeframe HTF Influence Engine ───────────────
# User's rule, generalised across every timeframe pair (not just Yearly -> Daily):
#
#   BULLISH: if price has already broken clear of a HIGHER timeframe's demand
#   zone (Weekly gets support from Monthly/Quarterly/Half-Yearly/Yearly, Daily
#   gets support from Weekly all the way up to Yearly, etc.) and that HTF zone
#   is still structurally unbroken, that is real institutional support sitting
#   underneath current price. A LOWER-timeframe demand zone found in that
#   context is more trustworthy even if its own stats are modest -- it earns a
#   score bonus that can be the difference between surviving keep_best_per_symbol
#   or not ("kam powerful zones bhi chalenge").
#
#   BEARISH (mirror case): if price has recently pushed up INTO a HIGHER
#   timeframe SUPPLY zone and been rejected back out of it, that is overhead
#   HTF resistance actively pushing price down. A LOWER-timeframe demand zone
#   sitting under that pressure is more likely to fail, so it gets a score
#   penalty and a visible warning tag -- never a silent/hard deletion, since a
#   possible break is a risk flag ("break ho sakta hai"), not a certainty.
#
# Separately: BREAK OF STRUCTURE (BOS) -- a demand zone whose leg-out candle(s)
# closed above the most recent prior swing high (the high made in the
# `bos_lookback_bars` bars right before the base formed) has done more than
# leave its own base -- it broke the market's prior structure to the upside.
# That is a materially stronger zone and stays powerful regardless of HTF
# context, so it gets its own bonus + "Break of Structure" column.
#
# PERF note: compute_htf_influence_context() re-runs raw zone detection on
# every timeframe once per symbol (same trade-off already accepted by
# compute_all_structural_trends() in Section 13d) -- set
# cfg.enable_htf_influence / cfg.enable_bos_detection = False to skip this
# work entirely on very large universes if needed.

def zone_caused_bos(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> bool:
    """True if price, after this zone's breakout, closed above the highest
    High made in the `bos_lookback_bars` bars immediately before the base
    started -- i.e. the leg-out broke the PRIOR swing-high structure, not
    just its own base."""
    if df is None or df.empty:
        return False
    idx = df.index
    try:
        base_pos = idx.get_loc(zone.base_start)
    except KeyError:
        return False
    if not isinstance(base_pos, (int, np.integer)):
        return False   # duplicate-label index -> get_loc returned a slice/array; skip rather than guess
    start = max(0, base_pos - cfg.bos_lookback_bars)
    if start >= base_pos:
        return False
    prior_window = df.iloc[start:base_pos]
    if prior_window.empty:
        return False
    prior_swing_high = prior_window["High"].max()
    if pd.isna(prior_swing_high):
        return False
    after = df[df.index > zone.breakout_date]
    if after.empty:
        return False
    return bool((after["Close"] > prior_swing_high).any())


def apply_bos_flag(zones: List[DemandZone], df: pd.DataFrame, cfg: Config) -> List[DemandZone]:
    """Sets .is_bos on every zone and adds the BOS score bonus where earned."""
    for z in zones:
        z.is_bos = zone_caused_bos(z, df, cfg)
        if z.is_bos:
            z.score = min(z.score + cfg.score_weight_bos_zone, 100.0)
    return zones


# ── v5.22: Polarity Flip -- old resistance that price broke through, now acting
# as the demand zone's own base. User's chart example: a descending weekly
# resistance got broken, price pulled back, and a fresh daily demand zone formed
# right at that old resistance level ("uski jageh pe daily ka demand bana hai").
# This reuses the SAME prior-swing-high lookback as zone_caused_bos() (13e), but
# checks something different: not whether the LEG-OUT surpassed the old high
# (that's BOS), but whether the ZONE'S OWN BASE is sitting AT that old high --
# i.e. the old ceiling has become the new floor.
def zone_is_polarity_flip(zone: DemandZone, df: pd.DataFrame, cfg: Config) -> bool:
    """True if a significant prior swing high (found in the bos_lookback_bars
    window right before this zone's base started) sits within
    cfg.polarity_flip_tolerance_pct of the zone's own top border (proximal) --
    i.e. this zone's base was built directly on top of an old resistance level."""
    if df is None or df.empty:
        return False
    idx = df.index
    try:
        base_pos = idx.get_loc(zone.base_start)
    except KeyError:
        return False
    if not isinstance(base_pos, (int, np.integer)):
        return False
    start = max(0, base_pos - cfg.bos_lookback_bars)
    if start >= base_pos:
        return False
    prior_window = df.iloc[start:base_pos]
    if prior_window.empty or zone.proximal == 0:
        return False
    # Only look at candles that CLOSED below where this zone's top border sits
    # today -- i.e. genuine "old ceiling" candles, not the breakout leg itself
    # (which may already have printed a High right at/above the zone's own level
    # and would otherwise contaminate the read).
    below = prior_window[prior_window["Close"] < zone.proximal]
    if below.empty:
        return False
    prior_swing_high = below["High"].max()
    if pd.isna(prior_swing_high) or prior_swing_high == 0:
        return False
    gap_pct = abs(zone.proximal - prior_swing_high) / prior_swing_high * 100
    if gap_pct > cfg.polarity_flip_tolerance_pct:
        return False
    # The old high must have actually been cleared (a candle closed above it)
    # before/at this zone's base -- otherwise it's not a "broken" resistance yet.
    return bool((prior_window["Close"] > prior_swing_high).any())


def apply_polarity_flip_flag(zones: List[DemandZone], df: pd.DataFrame, cfg: Config) -> List[DemandZone]:
    """Sets .is_polarity_flip on every zone and adds the polarity-flip score bonus
    where earned. Never a hard filter -- purely a visible "this zone sits on an
    old broken resistance" tag plus a modest score nudge."""
    for z in zones:
        z.is_polarity_flip = zone_is_polarity_flip(z, df, cfg)
        if z.is_polarity_flip:
            z.score = min(z.score + cfg.score_weight_polarity_flip, 100.0)
    return zones


def _zone_provides_demand_support(zone: DemandZone, current_price: float, df: pd.DataFrame) -> bool:
    """A HTF demand zone counts as 'support beneath price' if price has
    already moved above its top border (proximal) AND the zone has never
    since had a candle CLOSE below its bottom border (still unbroken)."""
    if df is None or df.empty or pd.isna(current_price):
        return False
    if current_price < zone.proximal:
        return False
    return not _zone_is_broken(zone.proximal, zone.distal, zone.breakout_date, df, "down")


def _htf_zone_proximity_pct(zone: DemandZone, current_price: float) -> float:
    """Same convention as classify_distance(): gap from the zone's near
    (proximal/top) border, as a %% of that border. Negative/near-zero means
    price is at-or-inside the zone; matches the sign used everywhere else
    in this notebook for 'Distance %%'."""
    if zone.proximal == 0 or pd.isna(current_price):
        return np.nan
    return (current_price - zone.proximal) / zone.proximal * 100


def _supply_zone_gives_pressure(supply: dict, current_price: float, recent_df: pd.DataFrame) -> bool:
    """A HTF supply zone counts as overhead 'pressure' if price touched it
    (wick or body, either border) within the recent lookback window AND
    current price has since settled back below its lower (near) border."""
    if recent_df is None or recent_df.empty or pd.isna(current_price):
        return False
    lo = min(supply["proximal"], supply["distal"])
    hi = max(supply["proximal"], supply["distal"])
    touched = bool(((recent_df["High"] >= lo) & (recent_df["Low"] <= hi)).any())
    return touched and current_price < lo


def compute_htf_influence_context(multi_tf: Optional[Dict[str, pd.DataFrame]], symbol: str,
                                  cfg: Config, current_price: float) -> Dict[str, dict]:
    """Computed ONCE per symbol, BEFORE the per-TF filtering loop (needs to see
    every timeframe's raw zones regardless of processing order). For every
    timeframe, checks every STRICTLY HIGHER timeframe (per cfg.tf_rank) and
    records which of those higher TFs currently give demand_support (bullish)
    and/or supply_pressure (bearish). Returns a safe empty context (never
    raises) for missing data, NaN price, or detection errors on any one TF."""
    tf_rank = cfg.tf_rank
    context = {tf: {"demand_support": [], "supply_pressure": [], "near_demand": []} for tf in tf_rank}
    if not multi_tf or pd.isna(current_price):
        return context

    raw_by_tf = {}
    for tf in tf_rank:
        tf_df = multi_tf.get(tf)
        if tf_df is None or tf_df.empty or len(tf_df) < 2:
            raw_by_tf[tf] = None
            continue
        tf_df_scan = tf_df.iloc[:-1] if len(tf_df) > 1 else tf_df
        try:
            demand = detect_zones(tf_df_scan, symbol, tf, cfg)
        except Exception:
            demand = []
        try:
            supply = _real_supply_zone_from_inverted(tf_df_scan, symbol, tf, cfg)
        except Exception:
            supply = []
        raw_by_tf[tf] = {"df": tf_df, "demand": demand, "supply": supply}

    rank_index = {tf: i for i, tf in enumerate(tf_rank)}
    for tf in tf_rank:
        higher_tfs = [t for t in tf_rank if rank_index[t] > rank_index[tf]]
        for htf in higher_tfs:
            info = raw_by_tf.get(htf)
            if info is None:
                continue
            df_h = info["df"]

            if any(_zone_provides_demand_support(z, current_price, df_h) for z in info["demand"]):
                context[tf]["demand_support"].append(htf)

            recent = df_h.tail(cfg.htf_supply_rejection_lookback_bars)
            if any(_supply_zone_gives_pressure(s, current_price, recent) for s in info["supply"]):
                context[tf]["supply_pressure"].append(htf)

            # v5.20: proximity check -- is current price within cfg.htf_near_zone_pct
            # of ANY higher-TF demand zone (broken or not -- this is a "heads up,
            # you're sitting right on top of a bigger-TF zone" flag, separate from
            # the stricter unbroken-support check above).
            for z in info["demand"]:
                gap = _htf_zone_proximity_pct(z, current_price)
                if not np.isnan(gap) and abs(gap) <= cfg.htf_near_zone_pct:
                    context[tf]["near_demand"].append((htf, round(gap, 2)))
    return context


def apply_htf_influence(zones: List[DemandZone], tf: str, htf_ctx: Dict[str, dict],
                        cfg: Config) -> List[DemandZone]:
    """Applies the per-TF HTF context (already computed once per symbol) to
    this TF's zones -- BEFORE apply_distance/keep_best_per_symbol, so the
    resulting score bump/penalty can actually change which zones survive
    dedup, not just how they look in the output."""
    tf_ctx = htf_ctx.get(tf, {"demand_support": [], "supply_pressure": [], "near_demand": []})
    support_tfs  = tf_ctx.get("demand_support", [])
    pressure_tfs = tf_ctx.get("supply_pressure", [])
    near_list    = tf_ctx.get("near_demand", [])
    support_label  = ",".join(cfg.tf_full_names.get(t, t) for t in support_tfs)
    pressure_label = ",".join(cfg.tf_full_names.get(t, t) for t in pressure_tfs)

    # v5.20: if price sits within cfg.htf_near_zone_pct of more than one
    # higher-TF demand zone, show the CLOSEST one only (smallest |gap|).
    near_label = ""
    if near_list:
        htf_nearest, gap_nearest = min(near_list, key=lambda pair: abs(pair[1]))
        near_label = f"{cfg.tf_full_names.get(htf_nearest, htf_nearest)} ({gap_nearest:+.1f}%)"

    for z in zones:
        z.htf_demand_support   = support_label
        z.htf_supply_pressure  = pressure_label
        z.near_htf_demand_zone = near_label
        if support_tfs:
            z.score = min(z.score + cfg.htf_demand_support_bonus, 100.0)
        if pressure_tfs:
            z.score = max(z.score - cfg.htf_supply_pressure_penalty, 0.0)
    return zones


# ======================= NOTEBOOK CELL 49 =======================
# -- Section 13f (v5.21): Swing-Based Trend (HH/LL) + Combined Final Trend Verdict --

def find_swing_points(df: pd.DataFrame, strength: int = 2):
    """Classic fractal swing detector. A bar is a confirmed swing HIGH if its High is
    the strict max over the `strength` bars on EITHER side of it; a swing LOW mirrors
    this with Low/min. Only fully-formed windows are checked (no look-ahead beyond what
    the caller already passed in). Returns two lists of (timestamp, price), oldest first.
    """
    swing_highs, swing_lows = [], []
    if df is None or df.empty:
        return swing_highs, swing_lows
    highs = df["High"].values
    lows = df["Low"].values
    idx = df.index
    n = len(df)
    for i in range(strength, n - strength):
        window_h = highs[i - strength:i + strength + 1]
        if highs[i] == window_h.max() and (window_h == window_h.max()).sum() == 1:
            swing_highs.append((idx[i], float(highs[i])))
        window_l = lows[i - strength:i + strength + 1]
        if lows[i] == window_l.min() and (window_l == window_l.min()).sum() == 1:
            swing_lows.append((idx[i], float(lows[i])))
    return swing_highs, swing_lows


def compute_swing_trend(df: pd.DataFrame, cfg: Config) -> str:
    """Classic Dow-theory read: compares the last TWO confirmed swing highs and the
    last TWO confirmed swing lows. HH+HL -> UPTREND, LH+LL -> DOWNTREND, anything mixed
    -> SIDEWAYS. Returns \"N/A\" if there isn't enough confirmed swing structure yet
    (never guesses off a single swing)."""
    if df is None or df.empty:
        return "N/A"
    sh, sl = find_swing_points(df, cfg.swing_strength)
    if len(sh) < 2 or len(sl) < 2:
        return "N/A"
    hh = sh[-1][1] > sh[-2][1]
    ll_broken = sh[-1][1] < sh[-2][1]   # lower high
    hl = sl[-1][1] > sl[-2][1]
    ll = sl[-1][1] < sl[-2][1]
    if hh and hl:
        return "UPTREND"
    if ll_broken and ll:
        return "DOWNTREND"
    return "SIDEWAYS"


def compute_all_swing_trends(multi_tf: Dict[str, pd.DataFrame], cfg: Config) -> Dict[str, str]:
    """One swing-trend read per timeframe per symbol -- computed once, reused by every
    zone on that TF (same pattern as compute_all_structural_trends in 13d)."""
    trends = {}
    for tf in cfg.timeframes:
        tf_df = multi_tf.get(tf)
        tf_df_scan = tf_df.iloc[:-1] if (tf_df is not None and len(tf_df) > 1) else tf_df
        trends[tf] = compute_swing_trend(tf_df_scan, cfg)
    return trends


def combine_trend_verdict(structural_trend: str, swing_trend: str) -> str:
    """Merges the zone-break Structural Trend (13d) with the new HH/LL Swing Trend
    (13f), SAME timeframe, into one plain-English label. Disagreement between the two
    methods is flagged as MIXED, never silently resolved one way."""
    s, w = structural_trend, swing_trend
    if s == "N/A" and w == "N/A":
        return "N/A"
    if s == "N/A":
        return w
    if w == "N/A":
        return s
    if s == "UPTREND" and w == "UPTREND":
        return "UPTREND (confirmed)"
    if s == "DOWNTREND" and w == "DOWNTREND":
        return "DOWNTREND (confirmed)"
    if (s == "UPTREND" and w == "DOWNTREND") or (s == "DOWNTREND" and w == "UPTREND"):
        return "MIXED -- CAUTION"
    if "UPTREND" in (s, w):
        return "LEANING UP"
    if "DOWNTREND" in (s, w):
        return "LEANING DOWN"
    return "SIDEWAYS"


# ======================= NOTEBOOK CELL 50 =======================
# ── Section 13g (v5.23): Top-Down 3-Screen Alignment + 52-Week-High Proximity ──
# Directly from the user's GTF "Trading in the Zone" course notes:
#   "Keep Daily + Weekly + Monthly side-by-side, verify trend instantly instead
#    of flipping back and forth" + "Scan for stocks near their 52-week high --
#    these usually already carry strong D/W/M uptrends, making dips into fresh
#    demand zones the highest-probability buy-on-dip setups."

_TOPDOWN_TFS = ("D", "W", "M")
_UP_VERDICTS   = {"UPTREND (confirmed)", "LEANING UP"}
_DOWN_VERDICTS = {"DOWNTREND (confirmed)", "LEANING DOWN"}


def compute_topdown_alignment(own_verdicts: Dict[str, str]) -> str:
    """v5.23: combines each TF's OWN Final Trend Verdict (13f) across Daily,
    Weekly and Monthly into one label. Requires all three to be readable
    (not \"N/A\") and to agree on direction -- \"MIXED\" (or \"INCOMPLETE DATA\"
    if any TF has no verdict yet) otherwise, never a silent guess.
    """
    verdicts = [own_verdicts.get(tf, "N/A") for tf in _TOPDOWN_TFS]
    if any(v == "N/A" for v in verdicts):
        return "INCOMPLETE DATA"
    if all(v in _UP_VERDICTS for v in verdicts):
        return "ALIGNED - UPTREND"
    if all(v in _DOWN_VERDICTS for v in verdicts):
        return "ALIGNED - DOWNTREND"
    return "MIXED"


def _dist_from_rolling_high_calendar(daily_df_scan: pd.DataFrame, current_price: float,
                                     months: int = None, weeks: int = None) -> float:
    """v5.31 FIX (Hinglish bug report): \"3 month high latest walla lena hai... complete 3
    month chaiye (Jan-Feb-Mar), same 6 month (Jan-June), same 52 week high.\" The old
    implementation took the last N *trading-day bars* (63/126/252) as a stand-in for 3M/6M/52W --
    that's only an approximation (NSE holidays, variable month lengths) and doesn't line up with
    the actual calendar window a trader means by \"3-month high.\" This version instead walks back
    an exact calendar span (months= or weeks=) from the latest available daily bar and takes the
    High over every trading day that actually falls inside that real calendar window -- a true
    \"complete 3 months\" / \"complete 6 months\" / \"complete 52 weeks\" high, not a bar-count guess.
    Returns NaN if there isn't enough daily history yet (never guesses off a short window).
    """
    if daily_df_scan is None or daily_df_scan.empty or np.isnan(current_price):
        return float("nan")
    if months is None and weeks is None:
        raise ValueError("_dist_from_rolling_high_calendar: must pass months= or weeks=")
    as_of = daily_df_scan.index.max()
    cutoff = as_of - (pd.DateOffset(months=months) if months is not None else pd.DateOffset(weeks=weeks))
    window = daily_df_scan.loc[daily_df_scan.index > cutoff, "High"]
    if window.empty:
        return float("nan")
    high = float(window.max())
    if high <= 0:
        return float("nan")
    return round((high - current_price) / high * 100.0, 2)


def compute_dist_from_52wk_high(daily_df_scan: pd.DataFrame, current_price: float,
                                cfg: Config) -> float:
    """v5.23, FIXED in v5.31: %% below the High over the trailing 52 CALENDAR weeks (not a
    252-trading-day approximation), computed off the same closed-bar daily data everything else
    in the pipeline detects zones from. Returns NaN if there isn't enough daily history yet
    (never guesses off a short window).
    """
    return _dist_from_rolling_high_calendar(daily_df_scan, current_price,
                                             weeks=cfg.week52_lookback_weeks)


# ── v5.27: Trend-Strength Filter (3M / 6M / 52W High Proximity) ──────────────
# Research question: "should Daily/Weekly Demand Zones get a trend-strength
# filter -- stock making/near a 3-Month High, 6-Month High, and 52-Week High?"
# Implemented as an ADDITIVE SCORE BONUS (never a mandatory gate) -- see the
# v5.27 changelog entry at the top of the notebook for the full reasoning.
# v5.31 FIX: windows switched from trading-day-bar counts to real calendar
# months/weeks -- see _dist_from_rolling_high_calendar() docstring above.


def compute_trend_strength(daily_df_scan: pd.DataFrame, current_price: float,
                           cfg: Config) -> dict:
    """v5.27, FIXED in v5.31: checks whether a stock is trading NEAR its 3-Month, 6-Month and
    52-Week highs -- NOT "above" only. A demand zone typically forms just
    UNDER a swing high (the pullback into the zone is the whole point of the
    trade), so gating on price already being above the high would exclude
    exactly the setups this filter exists to reward. "Near" = distance below
    the rolling high <= that window's near_pct (cfg.trend_strength_windows);
    a stock that has ALREADY made a fresh high (negative distance) also still
    qualifies -- the near_pct check is deliberately not lower-bounded at 0%%.
    v5.31: 3M/6M windows are now real calendar months (e.g. today back to the
    same date 3 months ago -- a genuine "complete 3 months", not a 63-bar
    stand-in) and 52W is a real 52-calendar-week span, matching
    compute_dist_from_52wk_high()'s v5.31 fix above.

    Returns a dict of per-window distances/flags plus a score bonus scaled by
    how many of the 3 windows currently qualify "near" (0/3 .. 3/3), capped at
    cfg.score_weight_trend_strength. Never raises/guesses on missing data --
    NaN distances simply count as "not near" for that window.
    """
    windows = cfg.trend_strength_windows
    dist_3m  = _dist_from_rolling_high_calendar(daily_df_scan, current_price, months=windows["3M"]["months"])
    dist_6m  = _dist_from_rolling_high_calendar(daily_df_scan, current_price, months=windows["6M"]["months"])
    dist_52w = _dist_from_rolling_high_calendar(daily_df_scan, current_price, weeks=windows["52W"]["weeks"])

    near_3m  = bool((not np.isnan(dist_3m))  and dist_3m  <= windows["3M"]["near_pct"])
    near_6m  = bool((not np.isnan(dist_6m))  and dist_6m  <= windows["6M"]["near_pct"])
    near_52w = bool((not np.isnan(dist_52w)) and dist_52w <= windows["52W"]["near_pct"])

    hits = int(near_3m) + int(near_6m) + int(near_52w)
    bonus = round((hits / 3.0) * cfg.score_weight_trend_strength, 1)
    tags = [w for w, hit in zip(["3M", "6M", "52W"], [near_3m, near_6m, near_52w]) if hit]
    label = f"{hits}/3" + (f" ({'+'.join(tags)})" if tags else "")

    return {
        "dist_3m": dist_3m, "dist_6m": dist_6m, "dist_52w": dist_52w,
        "near_3m": near_3m, "near_6m": near_6m, "near_52w": near_52w,
        "windows_hit": hits, "bonus": bonus, "label": label,
    }


# ======================= NOTEBOOK CELL 52 =======================
# ── Section 13h (v5.29): Sam Seiden -- "Odds Enhancers" Score System ────────
# Book-exact, from "5 Years of Sam Seiden -- Supply and Demand Teaching":
# Six Odds Enhancers, each scored on its own 0-N scale, summing to /10:
#   1. Strength of the Move       (max 2) -- how explosively price LEFT the level
#   2. Reward/Risk "Profit Margin"(max 2) -- initial move vs. distance to next opposing
#                                             zone (book wants >= 3:1 for full credit)
#   3. Big Picture                (max 2) -- higher-TF trend direction + no HTF supply overhead
#   4. Retracements / Tests       (max 2) -- first test = highest probability, degrades each time
#   5. Time at the Level          (max 1) -- fewer candles in the base = more imbalance
#   6. Arrival                    (max 1) -- NEW: did price arrive INTO the level with the same
#                                             strong, fast character as a genuine departure, or a
#                                             slow grind? (book: "strong arrival usually means
#                                             strong departure at the level") -- this Odds Enhancer
#                                             did not exist anywhere in the notebook before v5.29.
# Book's own verdict bands: 9-10 -> limit order, 8 -> confirmation entry, <7 -> no trade.
# This is a SEPARATE, additive score system alongside the existing Frank Miller "Book Score"
# (Section 13c) -- the two books use different scoring rules and are kept side by side, not merged.

def compute_arrival_quality(zone: DemandZone, df: pd.DataFrame, cfg: Config, lookback: int = 3) -> int:
    """Odds Enhancer #6 -- Arrival (new in v5.29). Measures the character of the candle(s)
    immediately BEFORE the base (the leg-in into the zone) using the same body-to-range test
    already used elsewhere in this notebook for leg-out strength. A fast, high-body-ratio leg-in
    (price arrived at the level with conviction) scores 1; a slow, gradual drift into the level
    scores 0. Book: 'How did price arrive back to the level ... strong arrival usually means
    strong departure at the level.'"""
    idx = df.index
    try:
        base_pos = idx.get_loc(zone.base_start)
    except KeyError:
        return 0
    start_pos = max(0, base_pos - lookback)
    legin = df.iloc[start_pos:base_pos]
    if legin.empty:
        return 0
    rng = (legin["High"] - legin["Low"]).replace(0, np.nan)
    body_ratio = ((legin["Close"] - legin["Open"]).abs() / rng).dropna()
    if body_ratio.empty:
        return 0
    avg_ratio = float(body_ratio.mean())
    threshold = cfg.min_body_ratio_by_tf.get(zone.timeframe, cfg.min_body_to_range_ratio)
    return 1 if avg_ratio >= threshold else 0


def compute_seiden_big_picture(zone: DemandZone, tf: str, htf_ctx: Dict[str, dict]) -> int:
    """Odds Enhancer #3 -- Big Picture. 2 points if BOTH (a) the own-TF trend read
    (zone.final_trend_verdict, Section 13f, already same-TF as this zone) is an uptrend read
    AND (b) no higher timeframe is currently exerting supply pressure just overhead (Section
    13e's htf_ctx supply_pressure list). 1 point if only one of the two holds, 0 if neither.
    Book: 'Big picture trend up or down... we don't want to short right above a demand level'
    -- mirrored here for the buy side: don't want to buy right below overhead HTF supply."""
    trend_ok = zone.final_trend_verdict in _UP_VERDICTS
    no_overhead_supply = len(htf_ctx.get(tf, {}).get("supply_pressure", [])) == 0
    if trend_ok and no_overhead_supply:
        return 2
    if trend_ok or no_overhead_supply:
        return 1
    return 0


def compute_seiden_score(zone: DemandZone, df: pd.DataFrame, cfg: Config, tf: str,
                         htf_ctx: Dict[str, dict],
                         supply_zones: Optional[List[dict]] = None) -> dict:
    """Sam Seiden's 6-factor Odds Enhancers score, book-exact scale (2+2+2+2+1+1 = 10)."""
    # 1. Strength of the Move (reuses the same candle-quality reading as Section 13c)
    if zone.is_single_candle_explosive or zone.is_marubozu or zone.candle_quality >= 0.75:
        strength = 2
    elif zone.candle_quality >= 0.55:
        strength = 1
    else:
        strength = 0

    # 2. Reward/Risk -- "Profit Margin" -- book wants >= 3:1 for full credit
    rr, rr_source = compute_risk_reward(zone, df, cfg, supply_zones=supply_zones)
    if rr >= 3.0:
        rr_score = 2
    elif rr >= 1.5:
        rr_score = 1
    else:
        rr_score = 0

    # 3. Big Picture
    big_picture = compute_seiden_big_picture(zone, tf, htf_ctx)

    # 4. Retracements / Tests -- first test scores highest, degrades with each retest
    retests = count_retests(zone, df, cfg)
    if retests == 0:
        retest_score = 2
    elif retests == 1:
        retest_score = 1
    else:
        retest_score = 0

    # 5. Time at the Level -- fewer candles in the base = more supply/demand imbalance
    time_score = 1 if zone.base_bars <= 3 else 0

    # 6. Arrival (new in v5.29)
    arrival = compute_arrival_quality(zone, df, cfg)

    total = strength + rr_score + big_picture + retest_score + time_score + arrival

    if total >= 9:
        verdict = "LIMIT ORDER - top probability (9-10)"
    elif total == 8:
        verdict = "CONFIRMATION ENTRY - wait for confirmation (8)"
    elif total == 7:
        verdict = "MARGINAL - borderline, below confirmation bar (7)"
    else:
        verdict = "NO TRADE - low probability (<7)"

    return {
        "Seiden Strength (0-2)":      strength,
        "Seiden R:R":                 rr,
        "Seiden R:R Source":          rr_source,
        "Seiden R:R Score (0-2)":     rr_score,
        "Seiden Big Picture (0-2)":   big_picture,
        "Seiden Retests":             retests,
        "Seiden Retracements (0-2)":  retest_score,
        "Seiden Time-at-Level (0-1)": time_score,
        "Seiden Arrival (0-1)":       arrival,
        "Seiden Total Score (/10)":   total,
        "Seiden Verdict":             verdict,
    }


# ======================= NOTEBOOK CELL 54 =======================
# ═══════════════════════════════════════════════════════════════════════════════
# Section 13i (v5.60): ERC engine -- Extended Range Candle grading (A+ / A single-explosive)
#
# ERC = a bullish leg-out candle with BIG BODY (body/range >= erc_body_pct) AND BIG SIZE
# (body >= erc_size_mult x the average body of the 'erc_avg_lookback' candles before the
# leg-out). Volume is deliberately NOT used (volume filter OFF, same philosophy as v5.11).
#
#   A+  : >= 2 consecutive ERC right after the base  +  structure break
#         (leg-out closes above the highest High of the 'erc_structure_lookback_bars' bars before the base)
#   A (Single Explosive ERC) : only 1 ERC, but body >= 75% AND single-candle move
#         Daily >= 15% / Weekly >= 20% / Monthly >= 30%  (kept as a SEPARATE grade, never mixed into A+)
#   B   : 2 ERC but NO structure break (often a trap) -> stays in the per-TF sheet, NOT in BEST_OF_BEST
#   HTF relaxed base (used only as the HIGHER-timeframe leg of a nested pair):
#         A+  OR  1 strong ERC (body >= 65%, size >= 1.8x)
# ═══════════════════════════════════════════════════════════════════════════════
GRADE_A_PLUS = "A+"
GRADE_A_SINGLE = "A (Single Explosive ERC)"
GRADE_B = "B (2 ERC, no structure break)"
GRADE_A_GAP = "A (Gap-Up ERC)"          # v5.62


def compute_erc_profile(zone, df, cfg) -> dict:
    """Measures the ERC run that starts on the first candle after the zone's base.
    Works on the zone's OWN timeframe data (never borrows another timeframe's candles)."""
    out = {"count": 0, "leg_pct": 0.0, "structure_break": False, "first_body_pct": 0.0,
           "first_size_x": 0.0, "single_explosive": False, "htf_strong": False, "avg_body": 0.0,
           "gap_pct": 0.0, "gap_up": False, "gap_type": "-", "gap_unfilled": False,
           "first_is_erc": False, "gap_erc": False}
    if df is None or df.empty:
        return out
    idx = df.index
    try:
        be = int(idx.get_indexer([zone.base_end])[0])
        bs = int(idx.get_indexer([zone.base_start])[0])
    except Exception:
        return out
    if be < 0 or bs < 0:
        return out
    first = be + 1
    n = len(df)
    if first >= n:
        return out

    o = df["Open"].to_numpy(float); h = df["High"].to_numpy(float)
    l = df["Low"].to_numpy(float);  c = df["Close"].to_numpy(float)
    body = np.abs(c - o); rng = h - l

    L = max(int(cfg.erc_avg_lookback), 1)
    ref = body[max(0, first - L):first]
    ref = ref[np.isfinite(ref)]
    if ref.size == 0:
        return out
    avg_body = float(ref.mean())
    out["avg_body"] = avg_body
    if avg_body <= 0:
        return out

    body_pct_min = cfg.erc_body_pct / 100.0

    def _is_erc(k: int, body_min: float, size_min: float) -> bool:
        if not (c[k] > o[k]) or rng[k] <= 0:
            return False
        return (body[k] / rng[k] >= body_min) and (body[k] >= size_min * avg_body)

    run = 0
    k = first
    while k < n and run < int(cfg.erc_max_run) and _is_erc(k, body_pct_min, cfg.erc_size_mult):
        run += 1
        k += 1
    out["count"] = run
    if run > 0 and o[first] > 0:
        out["leg_pct"] = float((c[first + run - 1] - o[first]) / o[first] * 100.0)

    if rng[first] > 0:
        out["first_body_pct"] = float(body[first] / rng[first] * 100.0)
    out["first_size_x"] = float(body[first] / avg_body)

    # structure break: close of the ERC run (or the first 2 candles if no ERC) above the prior swing high
    lb = max(int(cfg.erc_structure_lookback_bars), 1)
    lo2 = max(0, bs - lb)
    if bs > lo2:
        prior_high = float(np.nanmax(h[lo2:bs]))     # window ends with the leg-in candle (bs-1)
        run_end = first + max(run, 1)
        out["structure_break"] = bool(np.nanmax(c[first:min(run_end, n)]) > prior_high)

    # v5.62: GAP-UP on the FIRST candle after the base (price action only -- no FVG, no volume)
    bh = float(getattr(zone, "base_wick_high", 0.0) or 0.0)
    if bh <= 0:
        bh = float(zone.proximal)
    if bh > 0:
        gpct = float((o[first] - bh) / bh * 100.0)
        out["gap_pct"] = gpct
        out["gap_up"] = bool(gpct >= float(getattr(cfg, "gap_min_pct", 0.5)))
        if out["gap_up"]:
            out["gap_type"] = "Full Gap" if l[first] > bh else "Open Gap"
            later = l[first + 1:] if first + 1 < n else np.array([])
            out["gap_unfilled"] = bool(later.size == 0 or np.nanmin(later) > bh)
    out["first_is_erc"] = bool(_is_erc(first, body_pct_min, cfg.erc_size_mult))
    need_sb = bool(getattr(cfg, "gap_grade_require_structure_break", False))
    first_sb = False
    if bs > lo2:
        first_sb = bool(c[first] > float(np.nanmax(h[lo2:bs])))
    out["gap_erc"] = bool(out["gap_up"] and out["first_is_erc"] and (first_sb or not need_sb))

    # single explosive ERC
    tf = zone.timeframe
    if run >= 1 and o[first] > 0:
        own_move = float((c[first] - o[first]) / o[first] * 100.0)
        thr = cfg.erc_single_move_pct_by_tf.get(tf)
        if (thr is not None and out["first_body_pct"] >= cfg.erc_single_body_pct and own_move >= thr):
            out["single_explosive"] = True

    # HTF relaxed base: ONE strong ERC
    if (c[first] > o[first] and out["first_body_pct"] >= cfg.erc_htf_body_pct
            and out["first_size_x"] >= cfg.erc_htf_size_mult):
        out["htf_strong"] = True
    return out


def erc_grade_from_profile(p: dict, cfg) -> str:
    if p["count"] >= cfg.erc_min_consecutive and p["structure_break"]:
        return GRADE_A_PLUS
    if p.get("gap_erc"):
        return GRADE_A_GAP
    if p["single_explosive"]:
        return GRADE_A_SINGLE
    if p["count"] >= cfg.erc_min_consecutive:
        return GRADE_B
    return ""


def apply_erc_grading(zones, df, cfg):
    """Stamps every zone with: erc_profile, erc_grade, htf_base_ok, erc (dict of Excel columns)."""
    for z in zones:
        p = compute_erc_profile(z, df, cfg)
        g = erc_grade_from_profile(p, cfg)
        z.erc_profile = p
        z.erc_grade = g
        z.htf_base_ok = bool(g in (GRADE_A_PLUS, GRADE_A_GAP) or
                             (z.timeframe in cfg.erc_htf_relaxed_tfs and p["htf_strong"]))
        z.erc = {
            "ERC Grade": g if g else "-",
            "ERC Count": p["count"],
            "ERC Leg-Out Strength %": round(p["leg_pct"], 2),
            "ERC Structure Break": "Yes" if p["structure_break"] else "No",
            "ERC First-Candle Body %": round(p["first_body_pct"], 1),
            "ERC First-Candle Size (x)": round(p["first_size_x"], 2),
            "HTF 1-ERC Base OK": "Yes" if z.htf_base_ok else "No",
            "Gap-Up First Candle": "Yes" if p["gap_up"] else "No",
            "Gap-Up %": round(p["gap_pct"], 2) if p["gap_up"] else "",
            "Gap Type": p["gap_type"],
            "Gap Unfilled": ("Yes" if p["gap_unfilled"] else "No") if p["gap_up"] else "",
        }
    return zones


def apply_erc_score_bonus(zones, cfg):
    """Small additive nudge so graded zones win the keep-best-N dedup; never creates a zone."""
    for z in zones:
        g = getattr(z, "erc_grade", "")
        bonus = (cfg.erc_score_bonus_a_plus if g == GRADE_A_PLUS
                 else cfg.erc_score_bonus_gap if g == GRADE_A_GAP
                 else cfg.erc_score_bonus_single if g == GRADE_A_SINGLE else 0.0)
        if bonus:
            z.score = round(min(z.score + bonus, 100.0), 1)
    return zones


def erc_strict_filter(zones, cfg):
    """Optional (cfg.erc_strict_mode=True): keep only A+ / single-explosive / HTF-relaxed-base zones."""
    return [z for z in zones
            if getattr(z, "erc_grade", "") in (GRADE_A_PLUS, GRADE_A_GAP, GRADE_A_SINGLE) or getattr(z, "htf_base_ok", False)]


print("Section 13i loaded: compute_erc_profile(), apply_erc_grading(), apply_erc_score_bonus().")


# ======================= NOTEBOOK CELL 56 =======================
# DIAG-1: per-stage zone counters, accumulated globally so we can print a
# funnel summary after the full run (see Section 16).
FUNNEL_COUNTS: Dict[str, Dict[str, int]] = {}

# v5.27: per-symbol Trend-Strength scan results (3M/6M/52W High proximity),
# accumulated globally exactly like FUNNEL_COUNTS -- ONE row per symbol,
# independent of whether that symbol ended up with any final demand zone.
# Feeds the new Trend_Strength_Scan sheet (Section 15).
TREND_STRENGTH_BY_SYMBOL: Dict[str, dict] = {}


def _bump_funnel(tf: str, stage: str, n: int):
    d = FUNNEL_COUNTS.setdefault(tf, {})
    d[stage] = d.get(stage, 0) + n


def run_symbol_pipeline(symbol: str,
                        multi_tf: Dict[str, pd.DataFrame],
                        cfg: Config,
                        verbose: bool = False) -> Tuple[float, Dict[str, List[DemandZone]]]:
    """Full pipeline for a single symbol across all TFs.

    DIAG-1: tracks how many zones survive each filter stage (raw -> width ->
    fresh -> htf-refined -> distance -> final) so it's visible *why* a symbol
    ends up with zero zones, instead of only seeing the final empty list.
    Set verbose=True (or CFG-level toggle in Section 16) to print a per-symbol
    breakdown; counts are always accumulated into FUNNEL_COUNTS regardless.
    """
    daily_df = multi_tf.get("D")
    if daily_df is None or daily_df.empty:
        return np.nan, {tf: [] for tf in cfg.timeframes}

    # Drop incomplete (current) bar
    daily_df_scan = daily_df.iloc[:-1] if len(daily_df) > 1 else daily_df

    current_price = float(daily_df["Close"].dropna().iloc[-1]) if not daily_df["Close"].dropna().empty else np.nan

    # v5.16: HTF influence context -- computed ONCE per symbol, up front,
    # so every TF (even Daily, processed first) can see what ALL higher
    # timeframes are doing (Yearly zones are detected last in cfg.timeframes
    # order, so this cannot be computed lazily inside the per-TF loop below).
    htf_ctx = (compute_htf_influence_context(multi_tf, symbol, cfg, current_price)
               if cfg.enable_htf_influence else
               {tf: {"demand_support": [], "supply_pressure": []} for tf in cfg.timeframes})

    per_tf: Dict[str, List[DemandZone]] = {}
    supply_zones_by_tf: Dict[str, list] = {}   # v5.29: cached for Seiden score reuse below
    for tf in cfg.timeframes:
        tf_df = multi_tf.get(tf)
        if tf_df is None or tf_df.empty:
            per_tf[tf] = []
            continue

        # v5.15 FIX: tf_df_scan (last bar dropped) is ONLY for DETECTION -- we
        # don't want a still-forming candle qualifying as a leg-in/leg-out/base.
        # But freshness / wick-touch / total-rally are RETEST checks, not
        # detection -- they ask "has price already come back into this zone?"
        # Dropping the latest bar there was a bug: if the newest candle (even
        # a fully-closed weekly bar, e.g. checked over the weekend) wicked or
        # closed into the zone, that bar was invisible to the check and the
        # zone kept showing Fresh=Yes / Wick Touched=No when the chart clearly
        # shows a touch. Fix: detection uses tf_df_scan, but freshness/
        # wick-touch/rally use the FULL tf_df (latest bar included).
        tf_df_scan = tf_df.iloc[:-1] if len(tf_df) > 1 else tf_df

        z_raw      = detect_zones(tf_df_scan, symbol, tf, cfg)
        z_width    = apply_width_filter(z_raw, cfg)
        z_fresh    = apply_freshness(z_width, tf_df, cfg, drop_stale=cfg.only_fresh_zones)
        z_fresh    = apply_wick_touch_flag(z_fresh, tf_df, cfg)   # v5.15: check full data incl. latest candle
        z_refined  = apply_htf_daily_refinement(z_fresh, daily_df_scan, cfg)
        z_refined  = apply_erc_grading(z_refined, tf_df, cfg)       # v5.60: ERC grade (A+ / A single / B) on the zone's own TF
        if cfg.erc_strict_mode:
            z_refined = erc_strict_filter(z_refined, cfg)
        z_scored   = apply_scoring(z_refined, cfg)
        z_scored   = apply_erc_score_bonus(z_scored, cfg)           # v5.60
        # v5.16: cross-TF HTF influence (score bonus/penalty) + Break of
        # Structure (score bonus) -- applied BEFORE apply_distance/keep_best
        # so the adjusted score can actually change which zones survive dedup,
        # not just how they look afterwards.
        if cfg.enable_htf_influence:
            z_scored = apply_htf_influence(z_scored, tf, htf_ctx, cfg)
        if cfg.enable_bos_detection:
            z_scored = apply_bos_flag(z_scored, tf_df, cfg)
        if cfg.enable_polarity_flip_detection:
            z_scored = apply_polarity_flip_flag(z_scored, tf_df, cfg)
        z_distance = apply_distance(z_scored, current_price, cfg)
        if cfg.rally_floor_enabled:                                   # v5.61: weak-zone filter BEFORE keep-best
            _n_before_floor = len(z_distance)
            z_distance = apply_total_rally(z_distance, tf_df, cfg)
            z_distance = apply_rally_floor(z_distance, cfg)
            _bump_funnel(tf, "rally_floor_dropped", _n_before_floor - len(z_distance))
        z_final    = keep_best_per_symbol(z_distance, cfg)
        z_final    = apply_total_rally(z_final, tf_df, cfg)          # v5.15: full data, so a genuine retest on the latest candle correctly ends the rally leg
        z_final    = apply_strong_move_flag(z_final, cfg)               # v5.24: Daily >15% / Weekly >25% Total Rally % blue flag

        trend_ctx = compute_trend_context(daily_df_scan, cfg)      # v5.1
        # PERF FIX: only run the (expensive) supply-zone inversion scan when
        # this TF actually survived to z_final. With large universes (1000s
        # of symbols x 6 TFs) running it unconditionally was the single
        # biggest slowdown -- most symbol/TF combos have zero final zones.
        for z in z_final:
            z.trend_context = trend_ctx
        if z_final:
            supply_zones_tf = _real_supply_zone_from_inverted(tf_df_scan, symbol, tf, cfg)  # book scoring
            supply_zones_by_tf[tf] = supply_zones_tf   # v5.29: reused below for Seiden score
            for z in z_final:
                z.book = book_score_zone(z, tf_df_scan, cfg, supply_zones=supply_zones_tf)  # book scoring

        _bump_funnel(tf, "raw",      len(z_raw))
        _bump_funnel(tf, "width",    len(z_width))
        _bump_funnel(tf, "fresh",    len(z_fresh))
        _bump_funnel(tf, "refined",  len(z_refined))
        _bump_funnel(tf, "distance", len(z_distance))
        _bump_funnel(tf, "final",    len(z_final))

        if verbose:
            print(f"  {symbol:15s} {tf:2s} | raw={len(z_raw):3d} width={len(z_width):3d} "
                  f"fresh={len(z_fresh):3d} refined={len(z_refined):3d} "
                  f"distance={len(z_distance):3d} final={len(z_final):3d}")

        per_tf[tf] = z_final

    per_tf = apply_confluence_boost(per_tf, cfg)   # v5.1: cross-TF confluence bonus

    # v5.14: Structural Trend (2-zone-break rule, one-TF-higher) + Type 1/Type 2 score
    structural_trends = compute_all_structural_trends(multi_tf, symbol, cfg)

    # v5.21: HH/HL vs LH/LL swing trend (same TF as each zone), combined with the
    # existing zone-break structural trend into one plain-English verdict.
    swing_trends = compute_all_swing_trends(multi_tf, cfg)

    own_structural_all: Dict[str, str] = {tf: structural_trends.get(tf, "N/A") for tf in cfg.timeframes}
    own_swing_all: Dict[str, str] = {tf: swing_trends.get(tf, "N/A") for tf in cfg.timeframes}
    own_verdicts: Dict[str, str] = {
        tf: combine_trend_verdict(own_structural_all[tf], own_swing_all[tf]) for tf in cfg.timeframes
    }

    # v5.23: "3-screen" top-down alignment -- Daily + Weekly + Monthly must ALL
    # independently confirm the same direction (course rule: never trade off just
    # one screen -- always check all three together).
    topdown_label = compute_topdown_alignment(own_verdicts)

    # v5.23: 52-week-high proximity, from the finest-grained (daily) data --
    # "buy on dips" course rule: prioritize stocks near their 52W high.
    dist_52wk = compute_dist_from_52wk_high(daily_df_scan, current_price, cfg)
    near_52wk = bool((not np.isnan(dist_52wk)) and (0 <= dist_52wk <= cfg.near_52wk_high_pct))

    # v5.27: Trend-Strength Filter (3M/6M/52W High proximity) -- computed ONCE
    # per symbol here (same place/pattern as the v5.23 52W-high block above),
    # then (a) logged into TREND_STRENGTH_BY_SYMBOL for the new per-symbol
    # scan sheet regardless of whether any zone survived, and (b) applied as
    # an additive Strength Score bonus on each zone, restricted to
    # cfg.trend_strength_tfs (default Daily/Weekly only).
    trend_strength = compute_trend_strength(daily_df_scan, current_price, cfg)
    TREND_STRENGTH_BY_SYMBOL[symbol] = {
        "Stock Name":               symbol,
        "Current Price":            round(current_price, 2) if not np.isnan(current_price) else np.nan,
        "Dist from 3M High (%)":    trend_strength["dist_3m"],
        "Near 3M High":             "Yes" if trend_strength["near_3m"] else "No",
        "Dist from 6M High (%)":    trend_strength["dist_6m"],
        "Near 6M High":             "Yes" if trend_strength["near_6m"] else "No",
        "Dist from 52W High (%)":   trend_strength["dist_52w"],
        "Near 52W High":            "Yes" if trend_strength["near_52w"] else "No",
        "Windows Hit (0-3)":        trend_strength["windows_hit"],
        "Trend Strength Label":     trend_strength["label"],
        "Trend Strength Bonus (pts)": trend_strength["bonus"],
    }

    for tf in cfg.timeframes:
        # v5.29: Seiden score needs this TF's own (last-bar-dropped) detection data,
        # same convention as the book-scoring block above.
        _tf_df_full = multi_tf.get(tf)
        _tf_df_scan_seiden = (_tf_df_full.iloc[:-1] if (_tf_df_full is not None and len(_tf_df_full) > 1)
                              else _tf_df_full)
        for z in per_tf.get(tf, []):
            z.type1 = score_type1_setup(z, structural_trends)
            z.swing_trend = own_swing_all[tf]
            z.final_trend_verdict = own_verdicts[tf]
            z.topdown_alignment = topdown_label
            z.dist_from_52wk_high_pct = dist_52wk
            z.near_52wk_high = near_52wk
            # v5.29: Sam Seiden "Odds Enhancers" score -- needs final_trend_verdict/topdown_label
            # (set just above) and htf_ctx (computed up front), so it belongs in this second pass,
            # not the earlier per-TF detection loop.
            if _tf_df_scan_seiden is not None and not _tf_df_scan_seiden.empty:
                z.seiden = compute_seiden_score(z, _tf_df_scan_seiden, cfg, tf, htf_ctx,
                                                supply_zones=supply_zones_by_tf.get(tf))
            else:
                z.seiden = {}
            # v5.27: Trend-Strength -- distances/label always recorded for
            # visibility, but the Strength Score BONUS only applies on the
            # configured timeframes (default D/W) so HTF zones are unaffected.
            z.dist_from_3m_high_pct = trend_strength["dist_3m"]
            z.dist_from_6m_high_pct = trend_strength["dist_6m"]
            z.near_3m_high = trend_strength["near_3m"]
            z.near_6m_high = trend_strength["near_6m"]
            z.trend_strength_windows_hit = trend_strength["windows_hit"]
            z.trend_strength_label = trend_strength["label"]
            if tf in cfg.trend_strength_tfs:
                z.trend_strength_bonus = trend_strength["bonus"]
                z.score = round(min(z.score + z.trend_strength_bonus, 100.0), 1)
            else:
                z.trend_strength_bonus = 0.0

    return current_price, per_tf


def run_full_pipeline(multi_tf_data: Dict[str, Dict[str, pd.DataFrame]],
                      cfg: Config,
                      verbose: bool = False) -> Tuple[Dict[str, float], Dict[str, Dict[str, List[DemandZone]]]]:
    global FUNNEL_COUNTS, TREND_STRENGTH_BY_SYMBOL
    FUNNEL_COUNTS = {}
    TREND_STRENGTH_BY_SYMBOL = {}

    prices: Dict[str, float] = {}
    all_per_tf: Dict[str, Dict[str, List[DemandZone]]] = {}

    total = len(multi_tf_data)
    import time as _time
    _t0 = _time.time()
    for i, (symbol, multi_tf) in enumerate(multi_tf_data.items(), start=1):
        logger.info(f"[{i}/{total}] Processing {symbol} …")
        price, per_tf = run_symbol_pipeline(symbol, multi_tf, cfg, verbose=verbose)
        prices[symbol]     = price
        all_per_tf[symbol] = per_tf
        # PERF: visible progress heartbeat every 50 symbols (or every symbol if
        # universe is small) -- large universes otherwise print nothing for a
        # long time and look frozen even when they're working fine.
        if i % 50 == 0 or i == total:
            elapsed = _time.time() - _t0
            rate = i / elapsed if elapsed > 0 else 0
            eta_min = (total - i) / rate / 60 if rate > 0 else float("nan")
            print(f"  ... {i}/{total} symbols done  "
                  f"({elapsed/60:.1f} min elapsed, ~{eta_min:.1f} min remaining)")

    return prices, all_per_tf


def print_funnel_summary(cfg: Config):
    """DIAG-1: prints the aggregate filter funnel across all symbols, per timeframe.
    This is the fastest way to see *where* zones are getting dropped —
    e.g. if 'fresh' collapses to near-0 for D/W, freshness is the bottleneck;
    if 'distance' collapses, exclude_outside_bands is the bottleneck."""
    print("\n" + "=" * 78)
    print("FILTER FUNNEL — zone count surviving each stage, per timeframe")
    print("=" * 78)
    stages = ["raw", "width", "fresh", "refined", "distance", "final"]
    header = f"{'TF':<4}" + "".join(f"{s:>10}" for s in stages)
    print(header)
    print("-" * len(header))
    for tf in cfg.timeframes:
        d = FUNNEL_COUNTS.get(tf, {})
        row = f"{tf:<4}" + "".join(f"{d.get(s, 0):>10}" for s in stages)
        print(row)
    print("=" * 78)
    print("Tip: a big drop between 'width' -> 'fresh' means freshness rules are killing")
    print("zones (common on D/W/M with strict wick-based freshness over long history).")
    print("A big drop between 'refined' -> 'distance' means exclude_outside_bands is")
    print("removing zones whose current gap%% from price falls outside NEAR/APPROACHING/FAR.")

# ======================= NOTEBOOK CELL 58 =======================
# ── Section 14b (v5.19): Priority Watchlist Engine ──────────────────────────────────

def compute_atr_pct(df: pd.DataFrame, at_date: pd.Timestamp, period: int = 14) -> float:
    """ATR (Average True Range) as a %% of price, using the `period` daily
    candles ending at-or-before `at_date`. Called with zone.base_start (the
    day the setup started forming) -- NOT breakout_date -- so this reflects
    the stock's NORMAL volatility going into the setup, uninflated by the
    qualifying leg-out move (which is a large, brief move by definition)."""
    if df is None or df.empty:
        return np.nan
    window = df[df.index <= at_date].tail(period + 1)
    if len(window) < 2:
        return np.nan
    high, low, close = window["High"], window["Low"], window["Close"]
    prev_close = close.shift(1)
    tr = pd.concat([
        high - low,
        (high - prev_close).abs(),
        (low - prev_close).abs(),
    ], axis=1).max(axis=1).dropna()
    if tr.empty:
        return np.nan
    atr = tr.tail(period).mean()
    last_close = window["Close"].iloc[-1]
    if last_close <= 0:
        return np.nan
    return round(float(atr / last_close * 100.0), 2)


def rally_continuation_qualifies(zone: DemandZone, cfg: Config) -> bool:
    """v5.19.2: 'Rally Continuation' check (replaces the old volume-based
    check). Qualifies if ANY ONE of these holds:
      - total_rally_pct >= cfg.priority_rally_min_pct  (base -> actual peak,
        so a move that kept running well past the leg-out bar counts)
      - is_marubozu or is_single_candle_explosive       (big, strong candles)
      - is_gap_up_legout                                (clean gap away from base)
    """
    return bool(
        (zone.total_rally_pct >= cfg.priority_rally_min_pct) or
        zone.is_marubozu or
        zone.is_single_candle_explosive or
        zone.is_gap_up_legout
    )


def compute_priority_score(zone: DemandZone, daily_df: pd.DataFrame, cfg: Config) -> dict:
    """v5.19: user-specified 100-point 'daily monitoring' quality score --
    deliberately separate from Strength Score / Book Score. Points:
        Wick Untouched         +30
        Fresh Zone             +20
        Leg-out > 5%%           +20
        Rally Continuation     +15   (long rally OR big candles OR gap-up)
        Base 1-3 candles       +10
        ATR Risk < 5%%          +5
        ------------------------
        Max                    100

    v5.23 additions (kept OUTSIDE the 100-point base so old scores/tests are
    unaffected when these fields are unset -- a default DemandZone() has
    topdown_alignment="" and final_trend_verdict="", both no-ops below):
        Top-Down (D/W/M) Bonus  +10   only if ALIGNED - UPTREND on all 3 screens
        Own-TF Downtrend Gate   caps the WHOLE total at cfg.trend_gate_downtrend_score_cap
                                 if this zone's own-timeframe Final Trend Verdict is a
                                 confirmed DOWNTREND and it did NOT itself cause a BOS.
    """
    atr_pct = compute_atr_pct(daily_df, zone.base_start, cfg.priority_atr_period)

    wick_pts  = cfg.priority_pts_wick_untouched if not zone.wick_touched else 0.0
    fresh_pts = cfg.priority_pts_fresh if zone.fresh else 0.0
    legout_pts = cfg.priority_pts_legout if zone.displacement_pct > cfg.priority_legout_min_pct else 0.0
    rally_pts = cfg.priority_pts_rally_continuation if rally_continuation_qualifies(zone, cfg) else 0.0
    base_pts  = cfg.priority_pts_tight_base if zone.base_bars <= cfg.priority_tight_base_max_bars else 0.0
    atr_pts   = (cfg.priority_pts_low_atr
                 if (not np.isnan(atr_pct) and atr_pct < cfg.priority_low_atr_pct) else 0.0)
    # v5.23: Top-Down 3-screen bonus (Daily+Weekly+Monthly all agree bullish).
    topdown_pts = cfg.priority_pts_topdown_bonus if zone.topdown_alignment == "ALIGNED - UPTREND" else 0.0

    total = round(wick_pts + fresh_pts + legout_pts + rally_pts + base_pts + atr_pts + topdown_pts, 1)

    # v5.23: Own-TF Trend Gate -- direct fix for the two live losing trades
    # (INOXWIND, ASIANTILES weekly demand zones) that started this thread: a
    # demand zone sitting inside its OWN confirmed downtrend previously scored
    # exactly as high as a with-trend zone. A zone that itself caused a Break
    # of Structure is exempt -- BOS is direct proof it already overpowered
    # that downtrend.
    trend_capped = False
    if (cfg.enable_trend_gate
            and zone.final_trend_verdict == "DOWNTREND (confirmed)"
            and not zone.is_bos
            and total > cfg.trend_gate_downtrend_score_cap):
        total = cfg.trend_gate_downtrend_score_cap
        trend_capped = True

    breakdown = (f"wick={wick_pts:.0f} fresh={fresh_pts:.0f} legout={legout_pts:.0f} "
                 f"rally={rally_pts:.0f} base={base_pts:.0f} atr={atr_pts:.0f} topdown={topdown_pts:.0f}")
    if trend_capped:
        breakdown += " [CAPPED: own-TF confirmed downtrend]"

    return {
        "ATR Risk %":             atr_pct,
        "Rally Continuation %":   round(zone.total_rally_pct, 2),
        "Priority Score":         total,
        "Priority Breakdown":     breakdown,
        "Trend Gate Capped":      "Yes" if trend_capped else "No",
    }


def compute_priority_stars(zone: DemandZone) -> str:
    """v5.19: user-specified star rating (Level 4). Fresh + Wick Untouched
    are hard gates for 4-5 stars -- an old or already-touched zone can never
    be top priority no matter how close price is. Distance from CMP then
    decides 5 vs 4. A fresh-but-touched-or-5-10%%-away zone caps at 3, a
    stale (non-fresh) zone at 2, everything else is 1 (ignore)."""
    virgin = zone.fresh and not zone.wick_touched
    d = abs(zone.distance_pct)
    if virgin and d <= 3:
        return "⭐⭐⭐⭐⭐"
    if virgin and d <= 5:
        return "⭐⭐⭐⭐"
    if zone.fresh and d <= 10:
        return "⭐⭐⭐"
    if not zone.fresh:
        return "⭐⭐"
    return "⭐"


def apply_priority_scoring(all_per_tf: Dict[str, Dict[str, List[DemandZone]]],
                           multi_tf_data: Dict[str, Dict[str, pd.DataFrame]],
                           cfg: Config) -> Dict[str, Dict[str, List[DemandZone]]]:
    """Attaches z.priority = {...} to every final zone, using each symbol's
    OWN daily dataframe for ATR context regardless of the zone's own
    timeframe (a Weekly zone's ATR is still checked against daily data,
    since that's the finest-grained data actually available)."""
    for symbol, per_tf in all_per_tf.items():
        daily_df = multi_tf_data.get(symbol, {}).get("D")
        for tf, zones in per_tf.items():
            for z in zones:
                z.priority = compute_priority_score(z, daily_df, cfg)
                z.priority["Priority Stars"] = compute_priority_stars(z)
    return all_per_tf


def build_final_watchlist(all_per_tf: Dict[str, Dict[str, List[DemandZone]]],
                          prices: Dict[str, float],
                          cfg: Config) -> pd.DataFrame:
    """Level 3 (Final Watchlist): flattens every zone across every symbol/TF,
    keeps only zones at/above cfg.priority_watchlist_min_score, ranks by
    Priority Score then Distance %% (closest first), keeps only the BEST zone
    per symbol, and caps at cfg.priority_watchlist_max_rows. Run AFTER
    apply_priority_scoring() has attached z.priority to every zone."""
    cols = ["Stock Name", "Timeframe", "Priority Stars", "Priority Score", "Priority Breakdown",
            "Current Price", "Zone Top", "Zone Bottom", "Distance %", "Status",
            "Wick Touched", "ATR Risk %", "Rally Continuation %", "Leg-Out Move %",
            "Base Bars", "Strength Score", "Strong Move (Blue Flag)",
            "Trend Strength (Windows Hit)", "Trend Strength Bonus"]   # v5.27
    rows = []
    for symbol, per_tf in all_per_tf.items():
        price = prices.get(symbol, np.nan)
        for tf, zones in per_tf.items():
            for z in zones:
                pr = getattr(z, "priority", {})
                if pr.get("Priority Score", 0) < cfg.priority_watchlist_min_score:
                    continue
                row = z.as_row(price)
                row.update(pr)
                row["Timeframe"] = cfg.tf_sheet_names.get(tf, tf)
                rows.append(row)
    if not rows:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(rows)
    df = df.sort_values(["Priority Score", "Distance %"], ascending=[False, True])
    df = df.drop_duplicates(subset=["Stock Name"], keep="first")  # best zone per symbol only
    df = df.head(cfg.priority_watchlist_max_rows).reset_index(drop=True)
    return df[[c for c in cols if c in df.columns]]


# ======================= NOTEBOOK CELL 60 =======================

COLOR_MAP = {
    "NEAR":        "FF92D050",   # green
    "APPROACHING": "FFFFFF00",   # yellow
    "FAR AWAY":    "FFFF7700",   # orange
}
HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")
HEADER_FONT = Font(color="FFFFFFFF", bold=True)

# v5.13 FIX (user report): a solid black fill was OVERRIDING the NEAR/
# APPROACHING/FAR AWAY status color entirely -- you could no longer tell a
# virgin zone's distance status at a glance. Status color must always win;
# "fully virgin" (fresh AND wick never touched) is now layered ON TOP of it
# as bold black text + a thick black box border, so both signals are visible
# at once instead of one hiding the other.
WICK_VIRGIN_FONT = Font(color="FF000000", bold=True)
WICK_VIRGIN_BORDER = Border(
    left=Side(style="thick", color="FF000000"), right=Side(style="thick", color="FF000000"),
    top=Side(style="thick", color="FF000000"),  bottom=Side(style="thick", color="FF000000"),
)

# v5.24: "Strong Move" blue flag (user request) -- Daily Total Rally % > 15,
# Weekly Total Rally % > 25. Layered on top of the Status fill the same way
# WICK_VIRGIN is: never replaces the NEAR/APPROACHING/FAR AWAY color, applied
# to font only so it can coexist with (and is visually distinct from) the
# black wick-virgin border.
STRONG_MOVE_FONT = Font(color="FF0070C0", bold=True)   # blue

# v5.27: Trend-Strength Scan sheet -- 3/3 windows hit = green, 2/3 = amber,
# same visual convention as COLOR_MAP (NEAR/APPROACHING/FAR AWAY) elsewhere.
TREND_STRENGTH_COLOR_MAP = {
    3: "FF92D050",   # green -- near 3M + 6M + 52W High
    2: "FFFFFF00",   # amber -- 2 of 3
}


def _apply_trend_strength_colors(ws, hits_col_idx: int):
    for row in ws.iter_rows(min_row=2):
        cell = row[hits_col_idx - 1]
        try:
            hits = int(cell.value)
        except (TypeError, ValueError):
            continue
        fill_hex = TREND_STRENGTH_COLOR_MAP.get(hits)
        if fill_hex:
            for c in row:
                c.fill = PatternFill("solid", fgColor=fill_hex)


def _write_sheet(ws, df: pd.DataFrame):
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if r_idx == 1:
                cell.fill = HEADER_FILL; cell.font = HEADER_FONT
                cell.alignment = Alignment(horizontal="center")
    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)


def _apply_status_colors(ws, status_col_idx: int, wick_col_idx: int = None, strong_move_col_idx: int = None):
    for row in ws.iter_rows(min_row=2):
        status_cell = row[status_col_idx - 1]
        fill_hex = COLOR_MAP.get(str(status_cell.value or "").strip())
        if fill_hex:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=fill_hex)
        # v5.13 FIX: status color (green/yellow/orange) always stays -- fully
        # virgin zones (fresh AND wick never touched) are layered ON TOP with
        # bold black text + a thick black border, never by replacing the fill.
        if wick_col_idx is not None:
            wick_cell = row[wick_col_idx - 1]
            if str(wick_cell.value or "").strip() == "No":
                for cell in row:
                    cell.font = WICK_VIRGIN_FONT
                    cell.border = WICK_VIRGIN_BORDER
        # v5.24: Strong Move (Daily >15% / Weekly >25% Total Rally %) -- blue,
        # bold font layered on top of everything else. Applied AFTER the
        # wick-virgin block above so a stock that is both virgin AND a strong
        # mover shows the blue text (strong-move takes visual priority over
        # the plain black virgin font, while the thick border -- if any --
        # from the virgin check is left in place).
        if strong_move_col_idx is not None:
            sm_cell = row[strong_move_col_idx - 1]
            if str(sm_cell.value or "").strip() == "Yes":
                for cell in row:
                    cell.font = STRONG_MOVE_FONT


def build_output_workbook(prices: Dict[str, float],
                          all_per_tf: Dict[str, Dict[str, List[DemandZone]]],
                          cfg: Config) -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)

    # v5.19: Watchlist sheet FIRST (opens by default) -- Level 3/4 of the
    # Priority Watchlist Engine: only Score >= cfg.priority_watchlist_min_score,
    # one best zone per symbol, capped at cfg.priority_watchlist_max_rows.
    # Requires apply_priority_scoring() to have run already (Section 16).
    ws_watch = wb.create_sheet(title="Watchlist")
    df_watch = build_final_watchlist(all_per_tf, prices, cfg)
    _write_sheet(ws_watch, df_watch)
    if "Status" in df_watch.columns:
        w_status_idx = list(df_watch.columns).index("Status") + 1
        w_wick_idx = list(df_watch.columns).index("Wick Touched") + 1 if "Wick Touched" in df_watch.columns else None
        w_sm_idx = list(df_watch.columns).index("Strong Move (Blue Flag)") + 1 if "Strong Move (Blue Flag)" in df_watch.columns else None
        _apply_status_colors(ws_watch, w_status_idx, w_wick_idx, w_sm_idx)

    # v5.23: Top-Down Buy-on-Dip sheet -- course rule: 3-screen (D/W/M) trend
    # alignment + near 52-week-high + still a genuinely fresh demand zone. A
    # SEPARATE, stricter view from the general Watchlist -- every row here has
    # already passed the harder Top-Down + 52W-high bar on top of everything else.
    ws_topdown = wb.create_sheet(title="TopDown_BuyOnDip")
    topdown_rows = []
    for symbol, per_tf in all_per_tf.items():
        price = prices.get(symbol, np.nan)
        for tf, zones in per_tf.items():
            # v5.24 FIX (user request): only Daily/Weekly demand zones belong in the
            # 52-Week-High "Buy on Dip" scan -- Quarterly (and other HTF) zones were
            # showing up here before. cfg.near_52wk_high_tfs = ["D", "W"].
            if tf not in cfg.near_52wk_high_tfs:
                continue
            for z in zones:
                if z.topdown_alignment != "ALIGNED - UPTREND":
                    continue
                if not z.near_52wk_high:
                    continue
                if not z.fresh:
                    continue
                row = z.as_row(price)
                row.update(getattr(z, "priority", {}))
                row["Timeframe"] = cfg.tf_sheet_names.get(tf, tf)
                topdown_rows.append(row)
    td_cols = ["Stock Name", "Timeframe", "Top-Down Alignment (D/W/M)", "Dist from 52W High (%)",
               "Priority Stars", "Priority Score", "Current Price", "Zone Top", "Zone Bottom",
               "Distance %", "Status", "Wick Touched", "Final Trend Verdict",
               "Strong Move (Blue Flag)",
               "Trend Strength (Windows Hit)", "Dist from 3M High (%)", "Dist from 6M High (%)",
               "Trend Strength Bonus"]   # v5.27
    if topdown_rows:
        df_topdown = pd.DataFrame(topdown_rows)
        df_topdown = df_topdown.sort_values(["Priority Score", "Distance %"], ascending=[False, True])
        df_topdown = df_topdown[[c for c in td_cols if c in df_topdown.columns]]
    else:
        df_topdown = pd.DataFrame(columns=td_cols)
    _write_sheet(ws_topdown, df_topdown)
    if "Status" in df_topdown.columns:
        td_status_idx = list(df_topdown.columns).index("Status") + 1
        td_wick_idx = list(df_topdown.columns).index("Wick Touched") + 1 if "Wick Touched" in df_topdown.columns else None
        td_sm_idx = list(df_topdown.columns).index("Strong Move (Blue Flag)") + 1 if "Strong Move (Blue Flag)" in df_topdown.columns else None
        _apply_status_colors(ws_topdown, td_status_idx, td_wick_idx, td_sm_idx)

    # v5.27: Trend-Strength Scan sheet -- ONE ROW PER SYMBOL (not per zone),
    # from TREND_STRENGTH_BY_SYMBOL (populated in run_symbol_pipeline regardless
    # of whether that symbol produced any final demand zone). Direct answer to
    # "should this filter gate zone SELECTION" -- lets you see which stocks are
    # structurally strong right now, independent of any specific zone.
    #
    # v5.30 (user request, Hinglish: "Trend strength Sheet mein demand zone
    # chahiye fresh") -- this sheet previously showed ONLY trend metrics, no
    # zone info at all, which read as "fresh zones missing." Added the best
    # (highest Strength Score) fresh Daily-or-Weekly demand zone per symbol,
    # sourced from all_per_tf (already fresh-only when cfg.only_fresh_zones,
    # the default). Symbols with no qualifying D/W zone show blank zone
    # columns -- still get a trend-strength row either way.
    BEST_DW_ZONE_BY_SYMBOL: Dict[str, dict] = {}
    for symbol, per_tf in all_per_tf.items():
        candidates = []
        for tf in ("D", "W"):
            for z in per_tf.get(tf, []):
                if getattr(z, "fresh", True):
                    candidates.append((tf, z))
        if not candidates:
            continue
        best_tf, best_z = max(candidates, key=lambda tz: tz[1].score)
        BEST_DW_ZONE_BY_SYMBOL[symbol] = {
            "Fresh Zone TF":         cfg.tf_sheet_names.get(best_tf, best_tf),
            "Fresh Zone Top":        best_z.proximal,
            "Fresh Zone Bottom":     best_z.distal,
            "Fresh Zone Distance %": best_z.distance_pct,
            "Fresh Zone Status":     best_z.distance_status,
            "Fresh Zone Wick Touched": "Yes" if best_z.wick_touched else "No",
            "Fresh Zone Strength Score": best_z.score,
        }

    ws_trend = wb.create_sheet(title="Trend_Strength_Scan")
    ts_cols = ["Stock Name", "Current Price", "Windows Hit (0-3)", "Trend Strength Label",
               "Dist from 3M High (%)", "Near 3M High", "Dist from 6M High (%)", "Near 6M High",
               "Dist from 52W High (%)", "Near 52W High", "Trend Strength Bonus (pts)",
               "Fresh Zone TF", "Fresh Zone Top", "Fresh Zone Bottom", "Fresh Zone Distance %",
               "Fresh Zone Status", "Fresh Zone Wick Touched", "Fresh Zone Strength Score"]
    if TREND_STRENGTH_BY_SYMBOL:
        df_trend = pd.DataFrame(list(TREND_STRENGTH_BY_SYMBOL.values()))
        df_trend["Stock Name"] = df_trend["Stock Name"].astype(str)
        df_zone = pd.DataFrame(
            [{"Stock Name": sym, **info} for sym, info in BEST_DW_ZONE_BY_SYMBOL.items()]
        )
        if not df_zone.empty:
            df_trend = df_trend.merge(df_zone, on="Stock Name", how="left")
        df_trend = df_trend.sort_values(
            ["Windows Hit (0-3)", "Dist from 52W High (%)"], ascending=[False, True]
        ).reset_index(drop=True)
        df_trend = df_trend[[c for c in ts_cols if c in df_trend.columns]]
    else:
        df_trend = pd.DataFrame(columns=ts_cols)
    _write_sheet(ws_trend, df_trend)
    if "Windows Hit (0-3)" in df_trend.columns:
        hits_idx = list(df_trend.columns).index("Windows Hit (0-3)") + 1
        _apply_trend_strength_colors(ws_trend, hits_idx)
    if "Fresh Zone Status" in df_trend.columns:
        _apply_status_colors(ws_trend, list(df_trend.columns).index("Fresh Zone Status") + 1)

    # v5.30 (user request, Hinglish: "Seiden alag se banao") -- dedicated
    # Seiden_Scan sheet. v5.29 only added Seiden Odds-Enhancers columns to the
    # six per-TF sheets; Watchlist/TopDown_BuyOnDip never got them, which read
    # as "Seiden ka koi sheet nahi aa raha." Rather than bolt Seiden onto those
    # two (different sort/filter logic, different purpose), this pulls every
    # zone across all six timeframes that has a Seiden score, one row per
    # zone, sorted by Seiden Total Score (/10) descending -- its own
    # standalone view, additive only, nothing else changed.
    ws_seiden = wb.create_sheet(title="Seiden_Scan")
    seiden_cols = ["Stock Name", "Timeframe", "Current Price", "Zone Top", "Zone Bottom",
                   "Distance %", "Status", "Wick Touched",
                   "Seiden Strength (0-2)", "Seiden R:R", "Seiden R:R Source",
                   "Seiden R:R Score (0-2)", "Seiden Big Picture (0-2)", "Seiden Retests",
                   "Seiden Retracements (0-2)", "Seiden Time-at-Level (0-1)",
                   "Seiden Arrival (0-1)", "Seiden Total Score (/10)", "Seiden Verdict"]
    seiden_rows = []
    for symbol, per_tf in all_per_tf.items():
        price = prices.get(symbol, np.nan)
        for tf, zones in per_tf.items():
            for z in zones:
                seiden_data = getattr(z, "seiden", {})
                if not seiden_data or "Seiden Total Score (/10)" not in seiden_data:
                    continue
                row = z.as_row(price)
                row["Timeframe"] = cfg.tf_sheet_names.get(tf, tf)
                row.update(seiden_data)
                seiden_rows.append(row)
    if seiden_rows:
        df_seiden = pd.DataFrame(seiden_rows)
        df_seiden = df_seiden.sort_values("Seiden Total Score (/10)", ascending=False).reset_index(drop=True)
        df_seiden = df_seiden[[c for c in seiden_cols if c in df_seiden.columns]]
    else:
        df_seiden = pd.DataFrame(columns=seiden_cols)
    _write_sheet(ws_seiden, df_seiden)
    if "Status" in df_seiden.columns:
        _apply_status_colors(ws_seiden, list(df_seiden.columns).index("Status") + 1,
                             list(df_seiden.columns).index("Wick Touched") + 1 if "Wick Touched" in df_seiden.columns else None)

    # Per-TF sheets
    for tf in cfg.timeframes:
        sheet_name = cfg.tf_sheet_names.get(tf, tf)
        ws = wb.create_sheet(title=sheet_name)
        rows = []
        for symbol, per_tf in all_per_tf.items():
            price = prices.get(symbol, np.nan)
            for z in per_tf.get(tf, []):
                row = z.as_row(price)
                row.update(getattr(z, "book", {}))    # book scoring: adds Book_* columns
                row.update(getattr(z, "type1", {}))   # v5.14: structural trend + Type1/Type2 score
                row.update(getattr(z, "priority", {}))  # v5.19: Priority Score/Stars/ATR/Rally
                row.update(getattr(z, "seiden", {}))  # v5.29: Sam Seiden Odds Enhancers Score
                row.update(getattr(z, "erc", {}))     # v5.60: ERC Grade / Count / Leg-Out Strength / Structure Break
                rows.append(row)
        if rows:
            df = pd.DataFrame(rows)
            # v5.1.1: nearest-to-price first (what the trader actually wants
            # to act on), Strength Score only as the tie-breaker within the
            # same distance band. Distance % is stored as an absolute gap, so
            # ascending sort = closest zones on top.
            df = df.sort_values(["Distance %", "Strength Score"], ascending=[True, False])
        else:
            df = pd.DataFrame(columns=["Stock Name","Current Price","Zone Bottom","Zone Top",
                                       "Distance %","Status","Wick Touched","Explosive Candle","Aggregate Leg-Out",
                                       "Gap-Up Leg-Out","Refined Zone",
                                       "Refined Zone Bottom (Daily)","Refined Zone Top (Daily)","Base Bars",
                                       "Leg-Out Move %","Continuation Move %","Total Rally %","Rally Candles",
                                       "Trend Context","Confluence","Confluence TFs","HTF Demand Support","HTF Supply Pressure","Near Higher TF Demand Zone (<=3%)","Break of Structure","Polarity Flip (Old Resistance)","Strength Score",
                                       "Book Strength (0-2)","Book Time-at-Zone (0-2)","Book Freshness (0-3)",
                                       "Book Retests","Book R:R","Book R:R Source","Book R:R Score (0-3)",
                                       "Book Total Score (/10)","Book Original Zone","Book Verdict",
                                       "Structural Trend (Higher TF)","Swing Trend (HH/LL)","Final Trend Verdict","Location Score (0-2)","Trend Score (0-3)",
                                       "Type1 Setup Score (/10)","Trade Type",
                                       "Priority Score","Priority Stars","Priority Breakdown",
                                       "ATR Risk %","Rally Continuation %","Strong Move (Blue Flag)",
                                       "Dist from 3M High (%)","Near 3M High","Dist from 6M High (%)",
                                       "Near 6M High","Trend Strength (Windows Hit)","Trend Strength Bonus",
                                       "Seiden Strength (0-2)","Seiden R:R","Seiden R:R Source","Seiden R:R Score (0-2)",
                                       "Seiden Big Picture (0-2)","Seiden Retests","Seiden Retracements (0-2)",
                                       "Seiden Time-at-Level (0-1)","Seiden Arrival (0-1)",
                                       "Seiden Total Score (/10)","Seiden Verdict"])
        _write_sheet(ws, df)
        if "Status" in df.columns:
            status_idx = list(df.columns).index("Status") + 1
            wick_idx = list(df.columns).index("Wick Touched") + 1 if "Wick Touched" in df.columns else None
            sm_idx = list(df.columns).index("Strong Move (Blue Flag)") + 1 if "Strong Move (Blue Flag)" in df.columns else None
            _apply_status_colors(ws, status_idx, wick_idx, sm_idx)

    # Nested_Zones sheet
    all_zones_flat: Dict[str, List[DemandZone]] = {tf: [] for tf in cfg.timeframes}
    for symbol, per_tf in all_per_tf.items():
        for tf, zones in per_tf.items():
            all_zones_flat[tf].extend(zones)

    ws_nested = wb.create_sheet(title="Nested_Zones")
    df_nested = find_nested_pairs(all_zones_flat, cfg, prices)
    _write_sheet(ws_nested, df_nested if not df_nested.empty else
                 pd.DataFrame(columns=["Symbol","Current Price","Lower TF","Higher TF","Lower Zone Top",
                                       "Lower Zone Bot","Lower Dist %","Lower Status","Higher Zone Top",
                                       "Higher Zone Bot","Higher Dist %","Higher Status","Overlap %",
                                       "Lower Score","Higher Score","Strength Score"]))
    if not df_nested.empty and "Lower Status" in df_nested.columns:
        # v5.28: reuse the existing NEAR/APPROACHING/FAR AWAY colour convention
        # here too, keyed off the lower-TF (entry-trigger) zone's status.
        _apply_status_colors(ws_nested, list(df_nested.columns).index("Lower Status") + 1)

    # Confluence_Zones sheet
    ws_conf = wb.create_sheet(title="Confluence_Zones")
    df_conf = find_confluence_zones(all_zones_flat, cfg, prices)
    _write_sheet(ws_conf, df_conf if not df_conf.empty else
                 pd.DataFrame(columns=["Symbol","Current Price","Timeframes","TF Count","Zone Top","Zone Bot",
                                       "Dist %","Status","Strength Score","Confluence Score"]))
    if not df_conf.empty and "Status" in df_conf.columns:
        _apply_status_colors(ws_conf, list(df_conf.columns).index("Status") + 1)

    return wb


def save_workbook(wb: Workbook, path: str):
    wb.save(path)
    logger.info(f"Workbook saved to '{path}'.")

# ======================= NOTEBOOK CELL 62 =======================
if daily_data:
    PRICES, ALL_PER_TF = run_full_pipeline(multi_tf_data, CFG, verbose=False)
    ALL_PER_TF = apply_priority_scoring(ALL_PER_TF, multi_tf_data, CFG)   # v5.19
    wb = build_output_workbook(PRICES, ALL_PER_TF, CFG)
    add_data_check_sheet(wb, globals().get('DATA_CHECK'))   # v5.59
    save_workbook(wb, CFG.output_path)
    print(f"💾 Output file: {os.path.abspath(CFG.output_path)}  |  {market_status_line()}")

    # Summary
    for tf in CFG.timeframes:
        count = sum(len(v.get(tf, [])) for v in ALL_PER_TF.values())
        print(f"  [{tf}] {count} zone(s) written to {CFG.tf_sheet_names[tf]}")
    print(f"\n✅ Done — output saved to: {CFG.output_path}")

    # v5.19: Priority Watchlist -- the "5-10 stocks to actually check today" list.
    WATCHLIST = build_final_watchlist(ALL_PER_TF, PRICES, CFG)
    print(f"\n⭐ PRIORITY WATCHLIST — {len(WATCHLIST)} zone(s) with Score >= "
          f"{CFG.priority_watchlist_min_score} (top {CFG.priority_watchlist_max_rows}, "
          f"one best zone/symbol, also saved as the 'Watchlist' sheet):")
    if not WATCHLIST.empty:
        print(WATCHLIST[["Stock Name","Timeframe","Priority Stars","Priority Score",
                         "Distance %","Status","Current Price"]].to_string(index=False))
    else:
        print("  (none — lower CFG.priority_watchlist_min_score to widen the list)")

    # DIAG-1: show exactly where zones got dropped at each filter stage.
    print_funnel_summary(CFG)

    # v5.61: weak zones removed by the per-TF Total Rally floor
    print(f"\n🧹 Rally floor (weak-zone filter): {len(RALLY_FLOOR_LOG)} zone(s) dropped")
    for _s, _tf, _lg, _tr, _fl in RALLY_FLOOR_LOG[:25]:
        print(f"  {_s:15s} {_tf}  Leg-Out {_lg:6.2f}%  Total {_tr:6.2f}%  < floor {_fl:.0f}%")
else:
    print("No data loaded — re-run the fetch cell first.")


# ======================= NOTEBOOK CELL 64 =======================
# ═══════════════════════════════════════════════════════════════════════════════
# Section 28 (v5.35): SUPPLY ZONE SCANNER — Full Mirror of Demand Zone Logic
# ═══════════════════════════════════════════════════════════════════════════════
#
# REQUIREMENT:
#   - Supply zones detected via the SAME logic as demand zones (mirror/inverted)
#   - Demand zone code (Sections 1-27 above) — ZERO changes
#   - Supply zone freshness is STRICTER: a WICK touch invalidates too
#     (Demand Zone: only a BODY touch invalidates -- a wick poke is flagged
#      but the zone stays "fresh"; see Section 9 evaluate_freshness()).
#     Supply Zone: BODY touch OR WICK touch -- ANY touch -- makes it stale.
#     "Only Fresh Zone" here means absolutely NO touch whatsoever, ever.
#   - Only fresh zones appear in the final output (no toggle to keep stale ones)
# ═══════════════════════════════════════════════════════════════════════════════

from dataclasses import dataclass, field
from typing import Optional, List, Dict, Tuple
import numpy as np
import pandas as pd


# ─────────────────────────────────────────────────────────────────────────────
# 1. SUPPLY ZONE DATA STRUCTURE
# ─────────────────────────────────────────────────────────────────────────────
@dataclass
class SupplyZone:
    symbol: str
    timeframe: str
    zone_type: str                     # "RBD" (Rally-Base-Drop) or "DBD" (Drop-Base-Drop)
    proximal: float                    # BOTTOM of supply zone (near boundary -- price rallies up to test here)
    distal: float                      # TOP of supply zone (far boundary)
    base_start: pd.Timestamp
    base_end: pd.Timestamp
    breakout_date: pd.Timestamp
    base_bars: int
    displacement_pct: float = 0.0
    candle_quality: float = 0.0
    is_marubozu: bool = False
    is_engulfing: bool = False
    is_single_candle_explosive: bool = False
    is_aggregate_legout: bool = False
    is_gap_down_legout: bool = False
    profit_vacuum_pct: float = 0.0
    score: float = 0.0
    score_breakdown: str = ""
    fresh: bool = True                 # ONLY fresh (zero-touch) zones survive
    distance_status: str = ""
    distance_pct: float = 0.0
    trend_context: str = ""
    swing_trend: str = ""
    final_trend_verdict: str = ""
    total_rally_pct: float = 0.0        # v5.37: mirror of Demand's total_rally_pct -- here it's the
                                         # full sell-off size, base -> actual trough (magnitude, positive)
    continued_move_pct: float = 0.0     # v5.37: total_rally_pct minus the qualifying leg-out move
    rally_candles: int = 0              # v5.37: candle count from breakdown to the sell-off trough
    legout_move_pct: float = 0.0        # v5.37: Leg-Out Move %% -- the single first candle after the base
    is_confluence: bool = False          # v5.40: overlaps a same-symbol supply zone in a DIFFERENT timeframe
    confluence_tfs: str = ""              # v5.40: which other TF(s) it overlaps with

    def as_row(self, current_price: float) -> dict:
        return {
            "Stock Name":     self.symbol,
            "Timeframe":      self.timeframe,
            "Current Price":  round(current_price, 2) if not np.isnan(current_price) else np.nan,
            "Zone Bottom":    self.proximal,        # supply zone bottom = proximal (near price)
            "Zone Top":       self.distal,          # supply zone top = distal (far from price)
            "Distance %":     self.distance_pct,
            "Status":         self.distance_status,
            "Zone Type":      self.zone_type,
            "Explosive Candle": "Yes" if self.is_single_candle_explosive else "No",
            "Aggregate Leg-Out": "Yes" if self.is_aggregate_legout else "No",
            "Gap-Down Leg-Out": "Yes" if self.is_gap_down_legout else "No",
            "Base Bars":      self.base_bars,
            "Leg-Out Move %":      round(self.legout_move_pct, 2),
            "Continuation Move %": round(self.continued_move_pct, 2),
            "Total Rally %":       round(self.total_rally_pct, 2),
            "Rally Candles":       self.rally_candles,
            "Displacement %": round(self.displacement_pct, 2),
            "Strength Score": self.score,
            "Trend Context":  self.trend_context,
            "Swing Trend (HH/LL)": self.swing_trend if self.swing_trend else "N/A",
            "Final Trend Verdict": self.final_trend_verdict if self.final_trend_verdict else "N/A",
            "Confluence":     "Yes" if self.is_confluence else "No",
            "Confluence TFs": self.confluence_tfs if self.confluence_tfs else "N/A",
        }


# ─────────────────────────────────────────────────────────────────────────────
# 1b. SUPPLY CONFLUENCE BOOST (v5.40) -- mirror of Demand's apply_confluence_boost
#     (Section 13b). NOTE the orientation flip vs. Demand: for a SupplyZone,
#     `proximal` is the BOTTOM (near price) and `distal` is the TOP (far from
#     price) -- the reverse of DemandZone, where `proximal` is the top/near
#     boundary. So overlap here is computed as
#         inter_top = min(z1.distal, z2.distal)     (tops)
#         inter_bot = max(z1.proximal, z2.proximal) (bottoms)
#     i.e. the mirror image of _overlap_pct() in Section 13b -- reusing that
#     function unmodified on SupplyZone objects would silently return 0%%
#     overlap (or worse, a nonsensical negative-width "intersection") because
#     it assumes the DemandZone proximal-is-top convention.
# ─────────────────────────────────────────────────────────────────────────────
def _overlap_pct_supply(z1: "SupplyZone", z2: "SupplyZone") -> float:
    inter_top = min(z1.distal,   z2.distal)
    inter_bot = max(z1.proximal, z2.proximal)
    intersection = max(0.0, inter_top - inter_bot)
    smaller = min(z1.distal - z1.proximal, z2.distal - z2.proximal)
    if smaller <= 0:
        return 0.0
    return intersection / smaller * 100.0


def apply_supply_confluence_boost(per_tf: Dict[str, List["SupplyZone"]], cfg: "Config") -> Dict[str, List["SupplyZone"]]:
    """Runs on one symbol's already-final per-TF supply zone dict. Any zone
    that overlaps (>= overlap_threshold_pct) a zone in a DIFFERENT timeframe
    gets +confluence_score_bonus (capped at 100) and is tagged
    is_confluence=True with the overlapping TF(s) recorded. Same reasoning
    and same cfg knobs as Demand's apply_confluence_boost (Section 13b) --
    surfaces the same signal the Nested_Supply_Zones / Confluence_Supply_Zones
    report sheets compute, but as a visible bump on the actual zone row in
    the per-TF Supply_<TF> sheets."""
    tf_list = [tf for tf in cfg.tf_rank if per_tf.get(tf)]
    for i, tf_a in enumerate(tf_list):
        for tf_b in tf_list[i + 1:]:
            for za in per_tf[tf_a]:
                for zb in per_tf[tf_b]:
                    if _overlap_pct_supply(za, zb) >= cfg.overlap_threshold_pct:
                        for z, other_tf in ((za, tf_b), (zb, tf_a)):
                            z.is_confluence = True
                            z.score = min(z.score + cfg.confluence_score_bonus, 100.0)
                            tags = set(z.confluence_tfs.split(",")) if z.confluence_tfs else set()
                            tags.discard("")
                            tags.add(other_tf)
                            z.confluence_tfs = ",".join(sorted(tags))
    return per_tf


# ─────────────────────────────────────────────────────────────────────────────
# 2. SUPPLY ZONE DETECTION (Mirror Logic via RECIPROCAL price inversion)
#
#    IMPORTANT FIX vs. the originally-drafted approach: simply NEGATING OHLC
#    (Open'=-Open etc.) does NOT work as a mirror for this detector. detect_zones()
#    gates almost everything on PERCENTAGE moves relative to `proximal`
#    (min_displacement_pct, single_candle_explosive_pct, profit-vacuum, width%,
#    distance%, ...). Algebraically, (mirror_close - mirror_proximal) / mirror_proximal
#    with mirror_x = -real_x simplifies to the exact SAME signed percentage as the
#    real data (the two sign flips cancel) -- so a real DOWN move still computes as
#    a NEGATIVE percentage on the negated series and never clears the (positive-only)
#    breakout threshold. Verified empirically: on an engineered clean down-move,
#    negation-mirroring returned 0 raw zones every time.
#
#    FIX: mirror via RECIPROCAL price (mirror_price = K / real_price, K = a positive
#    scaling constant) instead of negation. Reciprocal is still strictly order-
#    reversing (so leg-in bullish/bearish classification and gap-up/gap-down still
#    flip correctly, exactly as intended), but because mirror prices stay POSITIVE,
#    percentage-of-price calculations behave correctly and a real down-move now
#    clears the detector's positive-breakout gate. K is chosen per-symbol/per-TF as
#    the square of the median close, purely so mirrored values land in a similar
#    numeric range as the real prices (keeps price_round_decimals rounding sane) --
#    K's exact value doesn't affect which zones get detected, only their round-trip
#    numeric precision.
# ─────────────────────────────────────────────────────────────────────────────
def detect_supply_zones(df: pd.DataFrame, symbol: str, timeframe: str, cfg: Config) -> List[SupplyZone]:
    """
    Supply zone detection via RECIPROCAL price inversion (mirror):
    - mirror_price = K / real_price (K > 0), swap High/Low (reciprocal reverses order)
    - Run the EXISTING demand-zone detector (detect_zones, Section 7) on the
      mirrored data -- no separate detection engine, zero duplicated logic
    - Convert the mirrored "demand zones" back into real supply zones (K / mirror_x)

    A rally in mirrored (reciprocal) space corresponds to a decline in real
    space, so a "demand zone" found on the mirror is a genuine supply zone
    once flipped back -- and because reciprocal keeps prices positive, the
    detector's percentage-based gates work correctly (unlike simple negation).
    """
    if df is None or df.empty or len(df) < 2:
        return []

    close_med = float(df["Close"].dropna().median()) if not df["Close"].dropna().empty else 0.0
    if close_med <= 0:
        return []
    K = close_med ** 2   # keeps mirrored magnitudes in roughly the same numeric range as real prices

    eps = 1e-9
    inv = pd.DataFrame({
        "Open":  K / df["Open"].clip(lower=eps),
        "High":  K / df["Low"].clip(lower=eps),     # swap High/Low: reciprocal reverses ordering
        "Low":   K / df["High"].clip(lower=eps),
        "Close": K / df["Close"].clip(lower=eps),
        "Volume": df["Volume"] if "Volume" in df.columns else 0,
    }, index=df.index)

    try:
        mirrored_zones = detect_zones(inv, symbol, timeframe, cfg)
    except Exception:
        return []

    supply_zones: List[SupplyZone] = []
    for mz in mirrored_zones:
        if mz.proximal <= 0 or mz.distal <= 0:
            continue
        # mirror-bearish leg-in (mz.zone_type == "DBR") == real-bullish leg-in
        # -> real Rally-Base-Drop ("RBD"); mirror-bullish ("RBR") == real-bearish
        # leg-in -> real Drop-Base-Drop ("DBD"). (Reciprocal is order-reversing,
        # same as negation would have been, so this mapping is unaffected by the fix.)
        real_proximal = round(K / mz.proximal, cfg.price_round_decimals)   # bottom of supply (near price)
        real_distal   = round(K / mz.distal,   cfg.price_round_decimals)  # top of supply (far from price)
        if real_proximal <= 0 or real_distal <= 0 or real_proximal >= real_distal:
            continue
        sz = SupplyZone(
            symbol=symbol,
            timeframe=timeframe,
            zone_type="RBD" if mz.zone_type == "DBR" else "DBD",
            proximal=real_proximal,
            distal=real_distal,
            base_start=mz.base_start,
            base_end=mz.base_end,
            breakout_date=mz.breakout_date,
            base_bars=mz.base_bars,
            displacement_pct=mz.displacement_pct,
            candle_quality=mz.candle_quality,
            is_marubozu=mz.is_marubozu,
            is_engulfing=mz.is_engulfing,
            is_single_candle_explosive=mz.is_single_candle_explosive,
            is_aggregate_legout=mz.is_aggregate_legout,
            is_gap_down_legout=mz.is_gap_up_legout,   # gap-up in mirror == gap-down in real
            profit_vacuum_pct=mz.profit_vacuum_pct,
        )
        supply_zones.append(sz)

    return supply_zones


# ─────────────────────────────────────────────────────────────────────────────
# 3. SUPPLY ZONE FRESHNESS — STRICTER THAN DEMAND
#    (Wick touch ALSO invalidates, unlike Demand Zone's body-only rule)
# ─────────────────────────────────────────────────────────────────────────────
def evaluate_supply_freshness(zone: SupplyZone, df: pd.DataFrame, cfg: Config) -> bool:
    """
    SUPPLY ZONE FRESHNESS RULE (stricter than Demand Zone's evaluate_freshness,
    Section 9):

      Demand Zone : only a BODY touch invalidates -- a wick-only poke is
                    flagged (wick_touched=True) but the zone stays fresh.
      Supply Zone : ANY touch -- body OR wick -- invalidates. "Fresh" here
                    means absolutely untouched, full stop.

    Zone band: [proximal (bottom), distal (top)]. Price rallies UP into a
    supply zone, so a candle "touches" it whenever its wick range overlaps
    the band at all -- the same interval-overlap test Section 9 uses, just
    against full High/Low instead of the candle body.
    """
    after = df[df.index > zone.breakout_date]
    if after.empty:
        return True  # no candles after breakout yet -- still fresh

    touched = (
        (after["High"] >= zone.proximal) &   # candle's wick reached up into the zone
        (after["Low"] <= zone.distal)        # ... without flying clean over the top
    ).any()

    return not touched


def apply_supply_freshness(zones: List[SupplyZone], df: pd.DataFrame, cfg: Config) -> List[SupplyZone]:
    """Apply freshness filter. ONLY fresh (zero-touch) supply zones survive --
    no drop_stale toggle, per the "only fresh zone" requirement."""
    out = []
    for z in zones:
        z.fresh = evaluate_supply_freshness(z, df, cfg)
        if z.fresh:
            out.append(z)
    return out


# ─────────────────────────────────────────────────────────────────────────────
# 3b. SUPPLY ZONE RALLY METRICS (v5.37 -- mirror of Demand's measure_total_rally,
#     Section 18/Sect.29-code above). User request (Hinglish): "Hame bilkul same
#     demand zone jaisa chaiye" -- Leg-Out Move %, Continuation Move %,
#     Total Rally %, Rally Candles, same 4 columns, same definitions --
#     just measuring a DECLINE instead of a rally:
#       - Leg-Out Move %     = proximal -> the SINGLE first candle right after
#                               the base (one candle), as a %% DROP below proximal.
#       - Total Rally %      = proximal -> trough, running-worst Low from the
#                               first post-base candle, stops at the first GREEN
#                               candle (mirror of Demand's "stops at first RED").
#       - Continuation Move % = Total Rally % - Leg-Out Move % (non-negative).
#       - Rally Candles       = candle count from breakdown to the trough.
#     All 4 values are reported as POSITIVE magnitudes (matching the existing
#     Displacement %% convention on this sheet), not negative numbers.
#
#     NOTE on "wick touch out": Demand Zone keeps a wick-poked zone (flags
#     wick_touched=True but stays fresh) -- Supply Zone does NOT have that
#     loophole. evaluate_supply_freshness() above already discards a zone the
#     moment ANY candle's High/Low overlaps it at all, wick or body. So every
#     zone that reaches this point, and every row in the final sheet, is
#     already 100%% wick-virgin -- there is no separate "wick touch" filter to
#     add for Supply, it's built into the freshness rule itself.
# ─────────────────────────────────────────────────────────────────────────────
def measure_total_selloff(zone: SupplyZone, df: pd.DataFrame, cfg: Config) -> Tuple[float, float, int, float]:
    """Returns (total_rally_pct, continued_move_pct, rally_candles, legout_move_pct)
    -- field/column names kept identical to Demand's measure_total_rally() for a
    like-for-like sheet, values represent the decline's magnitude (positive)."""
    proximal = zone.proximal
    distal   = zone.distal
    if (proximal <= 0 or distal <= 0 or zone.base_end not in df.index
            or zone.breakout_date not in df.index):
        return 0.0, 0.0, 0, 0.0

    base_end_pos = df.index.get_loc(zone.base_end)
    first_candle_pos = base_end_pos + 1
    if first_candle_pos >= len(df):
        return 0.0, 0.0, 0, 0.0
    breakout_pos = df.index.get_loc(zone.breakout_date)

    # candles from the first post-base candle through the qualifying breakdown
    # bar (inclusive) -- these BUILT the leg-out itself, never a "retest".
    legout_window = df.iloc[first_candle_pos: breakout_pos + 1]

    # post-breakdown candles up to (not including) the first retest --
    # a retest here means a candle's range comes back UP into the zone,
    # same overlap test as evaluate_supply_freshness().
    after = df[df.index > zone.breakout_date]
    touched = (after["High"] >= zone.proximal) & (after["Low"] <= zone.distal)
    touched_arr = touched.to_numpy()
    retest_cutoff = int(touched_arr.argmax()) if touched_arr.any() else len(after)
    post_breakdown_window = after.iloc[:retest_cutoff]

    search_space = pd.concat([legout_window, post_breakdown_window])
    if search_space.empty:
        return 0.0, 0.0, 0, 0.0

    # Leg-Out Move %: the single first candle's own Close, as a %% drop below proximal.
    first_close = float(search_space["Close"].iloc[0])
    legout_move_pct = round((proximal - first_close) / proximal * 100.0, 2)

    # Total Rally % (== Total Sell-Off %% here): running-worst Low from the first
    # post-base candle, stop at the first GREEN candle (mirror of Demand's "stop
    # at first RED candle" -- a bounce marks the end of the down-continuation).
    o_arr = search_space["Open"].to_numpy()
    c_arr = search_space["Close"].to_numpy()
    l_arr = search_space["Low"].to_numpy()
    running_worst = np.inf
    trough_pos = 0
    for k in range(len(search_space)):
        if l_arr[k] < running_worst:
            running_worst = l_arr[k]; trough_pos = k
        if k > 0 and c_arr[k] > o_arr[k]:
            break

    trough_val  = float(running_worst)
    trough_date = search_space.index[trough_pos]

    total_rally_pct    = round((proximal - trough_val) / proximal * 100.0, 2)
    continued_move_pct = round(max(total_rally_pct - legout_move_pct, 0.0), 2)
    rally_candles       = int(df.index.get_loc(trough_date) - first_candle_pos + 1)

    return total_rally_pct, continued_move_pct, rally_candles, legout_move_pct


def apply_total_selloff(zones: List[SupplyZone], df: pd.DataFrame, cfg: Config) -> List[SupplyZone]:
    for z in zones:
        z.total_rally_pct, z.continued_move_pct, z.rally_candles, z.legout_move_pct = measure_total_selloff(z, df, cfg)
    return zones


# ─────────────────────────────────────────────────────────────────────────────
# 4. SUPPLY ZONE DISTANCE CLASSIFICATION (same bands as Demand, mirrored)
# ─────────────────────────────────────────────────────────────────────────────
def classify_supply_distance(zone: SupplyZone, current_price: float, cfg: Config) -> Tuple[Optional[str], float]:
    """Distance from current price up to the supply zone's proximal (bottom).
    Supply zones sit ABOVE price, so gap% = (proximal - price) / price * 100."""
    if zone.proximal == 0 or current_price <= 0:
        return None, np.nan

    gap_pct = (zone.proximal - current_price) / current_price * 100

    if gap_pct < cfg.near_min_pct:
        return None, round(gap_pct, 3)
    elif gap_pct <= cfg.near_max_pct:
        label = "NEAR"
    elif gap_pct <= cfg.approaching_max_pct:
        label = "APPROACHING"
    else:
        far_max = cfg.far_max_pct_by_tf.get(zone.timeframe, cfg.far_max_pct)
        if gap_pct <= far_max:
            label = "FAR AWAY"
        else:
            return None, round(gap_pct, 3)

    return label, round(gap_pct, 3)


def apply_supply_distance(zones: List[SupplyZone], current_price: float, cfg: Config) -> List[SupplyZone]:
    out = []
    for z in zones:
        label, gap = classify_supply_distance(z, current_price, cfg)
        if label is None:
            continue
        z.distance_status = label
        z.distance_pct = gap
        out.append(z)
    return out


# ─────────────────────────────────────────────────────────────────────────────
# 5. SUPPLY ZONE SCORING (same weights/formula as Demand's score_zone(), Section 11)
# ─────────────────────────────────────────────────────────────────────────────
def score_supply_zone(zone: SupplyZone, cfg: Config) -> Tuple[float, str]:
    cap = cfg.displacement_cap_pct_by_tf.get(zone.timeframe, 25.0)
    displacement_component = min(zone.displacement_pct / cap, 1.0) * cfg.score_weight_displacement

    quality_base = min(zone.candle_quality, 1.0)
    bonus_mult = 1.0
    if zone.is_marubozu:  bonus_mult += 0.15
    if zone.is_engulfing: bonus_mult += 0.15
    quality_component = min(quality_base * bonus_mult, 1.0) * cfg.score_weight_candle_quality

    base_span = max(cfg.max_base_bars - cfg.min_base_bars, 1)
    tightness_ratio = 1.0 - ((zone.base_bars - cfg.min_base_bars) / base_span)
    tightness_component = max(tightness_ratio, 0.0) * cfg.score_weight_base_tightness

    vacuum_component = (min(zone.profit_vacuum_pct / cap, 1.0) * cfg.score_weight_profit_vacuum) if cap > 0 else 0.0

    subtotal = min(displacement_component + quality_component + tightness_component + vacuum_component, 100.0)
    htf_bonus = cfg.htf_strength_bonus.get(zone.timeframe, 0.0)

    explosive_bonus = cfg.score_weight_explosive_candle if zone.is_single_candle_explosive else 0.0
    aggregate_bonus = cfg.score_weight_aggregate_legout if zone.is_aggregate_legout else 0.0
    gap_down_bonus = cfg.gap_up_legout_bonus if zone.is_gap_down_legout else 0.0

    total = min(subtotal + htf_bonus + explosive_bonus + aggregate_bonus + gap_down_bonus, 100.0)

    breakdown = (f"disp={displacement_component:.1f} qual={quality_component:.1f} "
                 f"tight={tightness_component:.1f} vac={vacuum_component:.1f} "
                 f"htf_bonus={htf_bonus} exp={explosive_bonus} agg={aggregate_bonus} "
                 f"gap_down={gap_down_bonus}")
    return round(total, 1), breakdown


def apply_supply_scoring(zones: List[SupplyZone], cfg: Config) -> List[SupplyZone]:
    for z in zones:
        z.score, z.score_breakdown = score_supply_zone(z, cfg)
    return zones


# ─────────────────────────────────────────────────────────────────────────────
# 6. SUPPLY ZONE WIDTH FILTER (same per-TF caps as Demand's _zone_width_pct, Section 8)
# ─────────────────────────────────────────────────────────────────────────────
def apply_supply_width_filter(zones: List[SupplyZone], cfg: Config) -> List[SupplyZone]:
    kept = []
    for z in zones:
        cap = cfg.max_zone_width_pct_by_tf.get(z.timeframe, cfg.max_zone_width_pct)
        width = (z.distal - z.proximal) / z.distal * 100.0 if z.distal > 0 else float("inf")
        if width <= cap:
            kept.append(z)
    return kept


# ─────────────────────────────────────────────────────────────────────────────
# 7. SUPPLY ZONE KEEP BEST (Dedup, same cfg.keep_best_n_per_symbol_per_tf as Demand)
# ─────────────────────────────────────────────────────────────────────────────
def keep_best_supply_zones(zones: List[SupplyZone], cfg: Config) -> List[SupplyZone]:
    zones.sort(key=lambda z: z.score, reverse=True)
    return zones[:cfg.keep_best_n_per_symbol_per_tf]


# ─────────────────────────────────────────────────────────────────────────────
# 8. SUPPLY ZONE PER-SYMBOL PIPELINE
# ─────────────────────────────────────────────────────────────────────────────
SUPPLY_FUNNEL_COUNTS: Dict[str, Dict[str, int]] = {}


def _bump_supply_funnel(tf: str, stage: str, n: int):
    d = SUPPLY_FUNNEL_COUNTS.setdefault(tf, {})
    d[stage] = d.get(stage, 0) + n


def run_supply_pipeline_for_symbol(symbol: str,
                                    multi_tf: Dict[str, pd.DataFrame],
                                    cfg: Config) -> Dict[str, List[SupplyZone]]:
    """Full supply-zone pipeline for one symbol across all timeframes.

    KEY DIFFERENCE FROM THE DEMAND PIPELINE (Section 14): freshness here is
    wick-based (stricter) and only fresh zones ever survive -- there is no
    drop_stale=False path for supply zones."""
    per_tf: Dict[str, List[SupplyZone]] = {}

    daily_df = multi_tf.get("D")
    if daily_df is None or daily_df.empty:
        return {tf: [] for tf in cfg.timeframes}

    current_price = float(daily_df["Close"].dropna().iloc[-1]) if not daily_df["Close"].dropna().empty else np.nan

    for tf in cfg.timeframes:
        tf_df = multi_tf.get(tf)
        if tf_df is None or tf_df.empty:
            per_tf[tf] = []
            continue

        # Detection uses last-bar-dropped data (same convention as Demand Zone
        # detection, Section 14) -- a still-forming candle shouldn't qualify
        # as a leg-in/base/leg-out.
        tf_df_scan = tf_df.iloc[:-1] if len(tf_df) > 1 else tf_df

        z_raw = detect_supply_zones(tf_df_scan, symbol, tf, cfg)
        z_width = apply_supply_width_filter(z_raw, cfg)

        # FRESHNESS uses the FULL tf_df (latest candle included), same reasoning
        # as Demand Zone's v5.15 fix -- but wick-based and stricter (Section 3 above).
        z_fresh = apply_supply_freshness(z_width, tf_df, cfg)

        z_scored = apply_supply_scoring(z_fresh, cfg)
        z_distance = apply_supply_distance(z_scored, current_price, cfg)
        z_final = keep_best_supply_zones(z_distance, cfg)
        z_final = apply_total_selloff(z_final, tf_df, cfg)   # v5.37: Leg-Out/Continuation/Total/Rally-Candles, full data (same as Demand)

        _bump_supply_funnel(tf, "raw",      len(z_raw))
        _bump_supply_funnel(tf, "width",    len(z_width))
        _bump_supply_funnel(tf, "fresh",    len(z_fresh))
        _bump_supply_funnel(tf, "distance", len(z_distance))
        _bump_supply_funnel(tf, "final",    len(z_final))

        per_tf[tf] = z_final

    per_tf = apply_supply_confluence_boost(per_tf, cfg)   # v5.40: cross-TF supply confluence bonus

    return per_tf


def run_full_supply_pipeline(multi_tf_data: Dict[str, Dict[str, pd.DataFrame]],
                              cfg: Config) -> Dict[str, Dict[str, List[SupplyZone]]]:
    """Run the supply-zone pipeline for ALL symbols."""
    global SUPPLY_FUNNEL_COUNTS
    SUPPLY_FUNNEL_COUNTS = {}

    all_supply: Dict[str, Dict[str, List[SupplyZone]]] = {}
    total = len(multi_tf_data)

    for i, (symbol, multi_tf) in enumerate(multi_tf_data.items(), start=1):
        all_supply[symbol] = run_supply_pipeline_for_symbol(symbol, multi_tf, cfg)
        if i % 50 == 0 or i == total:
            print(f"  [Supply] ... {i}/{total} symbols done")

    return all_supply


# ─────────────────────────────────────────────────────────────────────────────
# 8b. NESTED & CONFLUENCE SUPPLY ZONES (v5.40) -- mirror of Demand's
#     find_nested_pairs() / find_confluence_zones() (Section 13). Same
#     virgin-only gate (both/all legs must be fresh) as Demand's v5.28 fix --
#     for SupplyZone "fresh" already means zero-touch (stricter than Demand,
#     see Section 28 header), so there is no separate wick_touched attribute
#     to gate on here; fresh alone is the virgin check.
# ─────────────────────────────────────────────────────────────────────────────
def find_nested_supply_pairs(all_zones: Dict[str, List["SupplyZone"]], cfg: "Config",
                              prices: Dict[str, float] = None) -> pd.DataFrame:
    prices = prices or {}
    tf_order = cfg.tf_rank
    rows = []
    symbols = set()
    for tf_zones in all_zones.values():
        for z in tf_zones:
            symbols.add(z.symbol)

    for symbol in symbols:
        sym_zones = {tf: [z for z in zones if z.symbol == symbol]
                     for tf, zones in all_zones.items()}
        cur_price = prices.get(symbol, np.nan)
        for i_idx, tf_lower in enumerate(tf_order):
            for tf_higher in tf_order[i_idx+1:]:
                for lz in sym_zones.get(tf_lower, []):
                    for hz in sym_zones.get(tf_higher, []):
                        # virgin-only gate -- both legs must be fresh (zero-touch)
                        if not (lz.fresh and hz.fresh):
                            continue
                        # SupplyZone orientation: distal = top (far), proximal = bottom (near)
                        inter_top = min(lz.distal,   hz.distal)
                        inter_bot = max(lz.proximal, hz.proximal)
                        intersection = max(0.0, inter_top - inter_bot)
                        smaller = min(lz.distal - lz.proximal, hz.distal - hz.proximal)
                        if smaller <= 0: continue
                        overlap = intersection / smaller * 100
                        if overlap >= cfg.overlap_threshold_pct:
                            rows.append({
                                "Symbol":          symbol,
                                "Current Price":   round(cur_price, 2) if not np.isnan(cur_price) else np.nan,
                                "Lower TF":        tf_lower,
                                "Higher TF":       tf_higher,
                                "Lower Zone Top":  lz.distal,
                                "Lower Zone Bot":  lz.proximal,
                                "Lower Dist %":    lz.distance_pct,
                                "Lower Status":    lz.distance_status,
                                "Higher Zone Top": hz.distal,
                                "Higher Zone Bot": hz.proximal,
                                "Higher Dist %":   hz.distance_pct,
                                "Higher Status":   hz.distance_status,
                                "Overlap %":       round(overlap, 1),
                                "Lower Score":     lz.score,
                                "Higher Score":    hz.score,
                                "Strength Score":  max(lz.score, hz.score),
                            })
    df = pd.DataFrame(rows)
    if not df.empty:
        # closest-to-price first (Lower Dist %%, the entry-trigger leg),
        # Strength Score only as the tie-break -- same convention as Demand's.
        df = df.sort_values(["Lower Dist %", "Strength Score"],
                            ascending=[True, False]).reset_index(drop=True)
    return df


def find_confluence_supply_zones(all_zones: Dict[str, List["SupplyZone"]], cfg: "Config",
                                  prices: Dict[str, float] = None) -> pd.DataFrame:
    prices = prices or {}
    symbols = set()
    for zones in all_zones.values():
        for z in zones:
            symbols.add(z.symbol)

    rows = []
    for symbol in symbols:
        sym_all = [z for zones in all_zones.values() for z in zones if z.symbol == symbol]
        if not sym_all: continue
        cur_price = prices.get(symbol, np.nan)
        clusters = []
        for z in sym_all:
            merged = False
            for cl in clusters:
                rep = cl[0]
                inter_top = min(z.distal,   rep.distal)
                inter_bot = max(z.proximal, rep.proximal)
                intersection = max(0.0, inter_top - inter_bot)
                smaller = min(z.distal - z.proximal, rep.distal - rep.proximal)
                if smaller > 0 and intersection / smaller * 100 >= cfg.overlap_threshold_pct:
                    cl.append(z); merged = True; break
            if not merged:
                clusters.append([z])

        for cl in clusters:
            if len(cl) < 2: continue
            # drop any cluster containing even one stale (already-touched) zone --
            # Confluence_Supply_Zones only ever surfaces fully virgin clusters.
            if any(not z.fresh for z in cl):
                continue
            tfs = list({z.timeframe for z in cl})
            best_z = max(cl, key=lambda z: z.score)
            tf_bonus = sum(cfg.htf_strength_bonus.get(tf, 0) for tf in tfs)
            confluence_score = min(best_z.score + tf_bonus * 0.5, 100.0)
            rows.append({
                "Symbol":           symbol,
                "Current Price":    round(cur_price, 2) if not np.isnan(cur_price) else np.nan,
                "Timeframes":       "+".join(sorted(tfs, key=lambda t: cfg.tf_rank.index(t))),
                "TF Count":         len(tfs),
                "Zone Top":         best_z.distal,
                "Zone Bot":         best_z.proximal,
                "Dist %":           best_z.distance_pct,
                "Status":           best_z.distance_status,
                "Strength Score":   best_z.score,
                "Confluence Score": round(confluence_score, 1),
            })

    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.sort_values(["Dist %", "Confluence Score"],
                            ascending=[True, False]).reset_index(drop=True)
    return df


# ─────────────────────────────────────────────────────────────────────────────
# 9. SUPPLY ZONE EXCEL OUTPUT (separate workbook, one sheet per timeframe)
# ─────────────────────────────────────────────────────────────────────────────
SUPPLY_COLOR_MAP = {
    "NEAR":        "FFFF7777",   # red-ish for supply (resistance)
    "APPROACHING": "FFFFB366",   # orange-ish
    "FAR AWAY":    "FFFFD700",   # gold
}


def build_supply_output_workbook(prices: Dict[str, float],
                                  all_supply: Dict[str, Dict[str, List[SupplyZone]]],
                                  cfg: Config,
                                  output_path: str = None):
    """Write supply zones into the SAME workbook as the Demand Zone output --
    one 'Supply_<TF>' sheet per timeframe, added alongside the existing
    Daily_Zones / Weekly_Zones / etc. sheets rather than a separate file.

    v5.36 FIX (user report, Hinglish): "isme supply zone to nahi aa rahe" --
    root cause was NOT a detection bug, it was an output-wiring issue: this
    function used to build a brand-new Workbook() and save it to its own
    'supply_zones_output.xlsx', completely separate from
    'demand_zones_output.xlsx'. The user only ever opened the demand file,
    so the supply sheets were invisible even when the pipeline ran correctly.
    Fixed using the same re-open-and-append pattern already established by
    Section 23's add_mit_sheets_to_workbook(): load_workbook(cfg.output_path),
    drop any stale Supply_* sheets (idempotent re-run), add the fresh ones,
    save back to that ONE path. Nothing above Section 28 is touched -- the
    Daily/Weekly/.../Confluence demand sheets are untouched other than
    gaining Supply_* neighbours in the same tab bar.
    """
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils.dataframe import dataframe_to_rows

    if output_path is None:
        output_path = cfg.output_path

    wb = load_workbook(output_path)

    HEADER_FILL = PatternFill("solid", fgColor="FF8B0000")  # dark red header for supply
    HEADER_FONT = Font(color="FFFFFFFF", bold=True)

    for tf in cfg.timeframes:
        sheet_name = f"Supply_{cfg.tf_sheet_names.get(tf, tf)}"

        # Idempotent re-run: drop a stale Supply_* sheet from a previous run
        # before re-adding, same as add_mit_sheets_to_workbook does for MIT/
        # Demand_Zone_Scan.
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        ws = wb.create_sheet(title=sheet_name)

        rows = []
        for symbol, per_tf in all_supply.items():
            price = prices.get(symbol, np.nan)
            for z in per_tf.get(tf, []):
                rows.append(z.as_row(price))

        if rows:
            df = pd.DataFrame(rows)
            df = df.sort_values(["Distance %", "Strength Score"], ascending=[True, False])
        else:
            df = pd.DataFrame(columns=["Stock Name", "Timeframe", "Current Price",
                                        "Zone Bottom", "Zone Top", "Distance %", "Status",
                                        "Zone Type", "Base Bars", "Leg-Out Move %", "Continuation Move %",
                                        "Total Rally %", "Rally Candles", "Displacement %", "Strength Score"])

        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if r_idx == 1:
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
                    cell.alignment = Alignment(horizontal="center")

        if "Status" in df.columns:
            status_idx = list(df.columns).index("Status") + 1
            for row in ws.iter_rows(min_row=2):
                status_cell = row[status_idx - 1]
                fill_hex = SUPPLY_COLOR_MAP.get(str(status_cell.value or "").strip())
                if fill_hex:
                    for cell in row:
                        cell.fill = PatternFill("solid", fgColor=fill_hex)

        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

    # ── v5.40: Nested_Supply_Zones sheet ────────────────────────────────────
    all_supply_flat: Dict[str, List[SupplyZone]] = {tf: [] for tf in cfg.timeframes}
    for symbol, per_tf in all_supply.items():
        for tf, zones in per_tf.items():
            all_supply_flat[tf].extend(zones)

    nested_sheet_name = "Nested_Supply_Zones"
    if nested_sheet_name in wb.sheetnames:
        del wb[nested_sheet_name]
    ws_nested = wb.create_sheet(title=nested_sheet_name)
    df_nested = find_nested_supply_pairs(all_supply_flat, cfg, prices)
    if df_nested.empty:
        df_nested = pd.DataFrame(columns=["Symbol","Current Price","Lower TF","Higher TF","Lower Zone Top",
                                          "Lower Zone Bot","Lower Dist %","Lower Status","Higher Zone Top",
                                          "Higher Zone Bot","Higher Dist %","Higher Status","Overlap %",
                                          "Lower Score","Higher Score","Strength Score"])
    for r_idx, row in enumerate(dataframe_to_rows(df_nested, index=False, header=True), start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws_nested.cell(row=r_idx, column=c_idx, value=val)
            if r_idx == 1:
                cell.fill = HEADER_FILL; cell.font = HEADER_FONT
                cell.alignment = Alignment(horizontal="center")
    for col in ws_nested.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws_nested.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)
    if not df_nested.empty and "Lower Status" in df_nested.columns:
        status_idx = list(df_nested.columns).index("Lower Status") + 1
        for row in ws_nested.iter_rows(min_row=2):
            status_cell = row[status_idx - 1]
            fill_hex = SUPPLY_COLOR_MAP.get(str(status_cell.value or "").strip())
            if fill_hex:
                for cell in row:
                    cell.fill = PatternFill("solid", fgColor=fill_hex)

    # ── v5.40: Confluence_Supply_Zones sheet ────────────────────────────────
    conf_sheet_name = "Confluence_Supply_Zones"
    if conf_sheet_name in wb.sheetnames:
        del wb[conf_sheet_name]
    ws_conf = wb.create_sheet(title=conf_sheet_name)
    df_conf = find_confluence_supply_zones(all_supply_flat, cfg, prices)
    if df_conf.empty:
        df_conf = pd.DataFrame(columns=["Symbol","Current Price","Timeframes","TF Count","Zone Top","Zone Bot",
                                        "Dist %","Status","Strength Score","Confluence Score"])
    for r_idx, row in enumerate(dataframe_to_rows(df_conf, index=False, header=True), start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws_conf.cell(row=r_idx, column=c_idx, value=val)
            if r_idx == 1:
                cell.fill = HEADER_FILL; cell.font = HEADER_FONT
                cell.alignment = Alignment(horizontal="center")
    for col in ws_conf.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws_conf.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)
    if not df_conf.empty and "Status" in df_conf.columns:
        status_idx = list(df_conf.columns).index("Status") + 1
        for row in ws_conf.iter_rows(min_row=2):
            status_cell = row[status_idx - 1]
            fill_hex = SUPPLY_COLOR_MAP.get(str(status_cell.value or "").strip())
            if fill_hex:
                for cell in row:
                    cell.fill = PatternFill("solid", fgColor=fill_hex)

    wb.save(output_path)
    print(f"\u2705 Supply zone sheets added to: {output_path}")
    return wb


# ─────────────────────────────────────────────────────────────────────────────
# 10. SUPPLY FUNNEL SUMMARY (mirrors Demand's print_funnel_summary, Section 14)
# ─────────────────────────────────────────────────────────────────────────────
def print_supply_funnel_summary(cfg: Config):
    """Prints the aggregate filter funnel for supply zones, per timeframe --
    same shape as Demand's print_funnel_summary() so the two are easy to
    compare side by side."""
    print("\n" + "=" * 78)
    print("SUPPLY ZONE FILTER FUNNEL — zone count surviving each stage, per timeframe")
    print("=" * 78)
    stages = ["raw", "width", "fresh", "distance", "final"]
    header = f"{'TF':<4}" + "".join(f"{s:>10}" for s in stages)
    print(header)
    print("-" * len(header))
    for tf in cfg.timeframes:
        d = SUPPLY_FUNNEL_COUNTS.get(tf, {})
        row = f"{tf:<4}" + "".join(f"{d.get(s, 0):>10}" for s in stages)
        print(row)
    print("=" * 78)
    print("Note: supply zones use WICK-based freshness (stricter than demand's body-based")
    print("rule) -- a bigger drop between 'width' -> 'fresh' here than on the Demand Zone")
    print("funnel is expected, not a bug.")


# ======================= NOTEBOOK CELL 66 =======================
if CFG_SUPPLY_ENABLED := getattr(CFG, 'enable_supply_scan', False):
    if daily_data:
        ALL_SUPPLY = run_full_supply_pipeline(multi_tf_data, CFG)
        wb_supply = build_supply_output_workbook(PRICES, ALL_SUPPLY, CFG)
    
        for tf in CFG.timeframes:
            count = sum(len(v.get(tf, [])) for v in ALL_SUPPLY.values())
            print(f"  [{tf}] {count} fresh supply zone(s) written to Supply_{CFG.tf_sheet_names[tf]}")
        print(f"\n\u2705 Done \u2014 supply zone sheets added to: {CFG.output_path}")
    
        print_supply_funnel_summary(CFG)
    else:
        print("No data loaded \u2014 re-run the fetch cell first.")
else:
    print('Supply zone scan is OFF (v5.60) -- no Supply_* sheets are written. Set CFG.enable_supply_scan = True to enable.')


# ======================= NOTEBOOK CELL 86 =======================
# ══════════════════════════════════════════════════════════════════════════
# Section 23 (MIT v2.0 — simplified): Monthly Income Trade + Demand Zone Scan
#
# This REPLACES the earlier (v1.0) MIT module entirely, per a simpler
# strategy: no Weekly trend, no EMA confluence, no R:R/quality scoring.
# Just Monthly Demand Zone vs Daily Demand Zone relationship + current price
# distance. Reuses the existing zone detection / freshness engine as-is
# (DemandZone, .fresh, .proximal, .distal, .score) — nothing above this
# section is modified.
#
# Produces TWO sheets from the same core logic:
#   - "MIT"               -> Symbol, Current Price, Monthly Demand Zone,
#                             Daily Demand Zone, Nested Demand,
#                             Daily-in-Monthly Overlap %, Max Deviation %,
#                             Relationship, Distance
#   - "Demand_Zone_Scan"   -> same columns (Current Price was already here)
# Both are written by RE-OPENING the already-saved workbook, so the
# existing Section 15 output-building cell is never touched.
#
# v5.41 (additive, Hinglish request): "Nested Demand Zone" feature --
# Monthly Demand Zone ke andar Daily Demand Zone, max 3% bahar tak valid.
# New columns only -- "Relationship" and "Distance" (Near/Approach/Far
# Away) are UNCHANGED, exactly "pehle jaisa". Current Price moved to sit
# right after Symbol on the MIT sheet too, per instruction.
# ══════════════════════════════════════════════════════════════════════════

from dataclasses import dataclass
from typing import Optional, List, Dict
import pandas as pd


@dataclass
class MITConfig:
    enabled: bool = True
    relationship_above_max_pct: float = 2.0   # "Above" band cutoff (Daily zone above Monthly zone) -- UNCHANGED, existing "Relationship" column still uses this
    distance_near_max_pct: float = 2.0        # price within this %% of Daily zone -> Near
    distance_approach_max_pct: float = 5.0    # price within this %% -> Approach; beyond -> Far Away
    nested_max_deviation_pct: float = 3.0     # v5.41: Nested Demand Zone -- Daily zone may poke out of the Monthly zone by up to this %% and still count as YES
    price_decimals: int = 2
    mit_sheet_name: str = "MIT"
    scan_sheet_name: str = "Demand_Zone_Scan"
    old_scan_sheet_to_remove: str = "Trend_Strength_Scan"


# ─────────────────────────────────────────────────────────────────────────
# 1. Zone selection helpers
# ─────────────────────────────────────────────────────────────────────────
def mit_pick_fresh_zone(zones: List) -> Optional[object]:
    """Best fresh zone for a timeframe: highest existing scanner score among
    zones still marked fresh by the existing freshness engine."""
    fresh = [z for z in (zones or []) if z.fresh]
    if not fresh:
        return None
    return max(fresh, key=lambda z: z.score)


def mit_zone_range_str(zone, decimals: int) -> str:
    lo = round(min(zone.proximal, zone.distal), decimals)
    hi = round(max(zone.proximal, zone.distal), decimals)
    if decimals == 0:
        return f"{lo:.0f}-{hi:.0f}"
    return f"{lo:.{decimals}f}-{hi:.{decimals}f}"


# ─────────────────────────────────────────────────────────────────────────
# 2. Relationship: Daily Demand Zone vs Monthly Demand Zone
# ─────────────────────────────────────────────────────────────────────────
def mit_relationship(daily_zone, monthly_zone, mit_cfg: MITConfig) -> str:
    """
    Inside      -> Daily zone fully within the Monthly zone's band.
    Above (X%)  -> Daily zone sits above the Monthly zone, within
                   relationship_above_max_pct of the Monthly zone's top.
    Outside     -> more than that % above, or below the Monthly zone.
    """
    m_lo, m_hi = min(monthly_zone.proximal, monthly_zone.distal), max(monthly_zone.proximal, monthly_zone.distal)
    d_lo, d_hi = min(daily_zone.proximal, daily_zone.distal), max(daily_zone.proximal, daily_zone.distal)

    if d_lo >= m_lo and d_hi <= m_hi:
        return "Inside"

    if d_lo >= m_hi:
        gap_pct = (d_lo - m_hi) / m_hi * 100.0
        if gap_pct <= mit_cfg.relationship_above_max_pct:
            return f"Above ({gap_pct:.1f}%)"
        return "Outside"

    # Overlapping-but-not-fully-inside, or below the Monthly zone entirely
    return "Outside"


# ─────────────────────────────────────────────────────────────────────────
# 2b. v5.41: Nested Demand Zone -- Monthly Demand Zone ke andar Daily
# Demand Zone (independent of "Relationship" above, which is left as-is).
# ─────────────────────────────────────────────────────────────────────────
def mit_nested_demand_zone(daily_zone, monthly_zone, mit_cfg: "MITConfig") -> dict:
    """
    Clearly-defined boundaries, no ambiguity:

    overlap_pct   -> what %% of the Daily zone's OWN width sits inside the
                     Monthly zone's band.
                       100%% = Daily zone fully inside Monthly zone.
                       0%%   = zero overlap -- a pure gap between the two
                               zones (e.g. Daily zone floats above the
                               Monthly zone with nothing touching -- that
                               is the existing "Above (X%%)" Relationship,
                               NOT a nested setup).
    deviation_pct -> how far the Daily zone pokes out beyond the Monthly
                     zone's top or bottom boundary, as %% of that boundary
                     price (top boundary for an above-poke, bottom
                     boundary for a below-poke; larger of the two if both
                     happen, which is rare). 0%% if the Daily zone doesn't
                     poke out at all.
    is_nested     -> YES only when BOTH hold:
                       (a) overlap_pct > 0   (the zones actually overlap)
                       (b) deviation_pct <= nested_max_deviation_pct (3%% default)
                     NO in every other case, including a zone that sits
                     just outside with a gap but 0%% overlap -- per the
                     spec, a gap (even a small one) is not "nested".
    """
    m_lo = min(monthly_zone.proximal, monthly_zone.distal)
    m_hi = max(monthly_zone.proximal, monthly_zone.distal)
    d_lo = min(daily_zone.proximal, daily_zone.distal)
    d_hi = max(daily_zone.proximal, daily_zone.distal)

    overlap_width = max(0.0, min(d_hi, m_hi) - max(d_lo, m_lo))
    daily_width = d_hi - d_lo
    if daily_width > 0:
        overlap_pct = min(overlap_width / daily_width * 100.0, 100.0)
    else:
        overlap_pct = 100.0 if overlap_width > 0 else 0.0

    dev_above = (d_hi - m_hi) / m_hi * 100.0 if d_hi > m_hi else 0.0
    dev_below = (m_lo - d_lo) / m_lo * 100.0 if d_lo < m_lo else 0.0
    deviation_pct = max(dev_above, dev_below, 0.0)

    is_nested = (overlap_pct > 0.0) and (deviation_pct <= mit_cfg.nested_max_deviation_pct)

    return {
        "is_nested": is_nested,
        "overlap_pct": round(overlap_pct, 1),
        "deviation_pct": round(deviation_pct, 1),
    }


# ─────────────────────────────────────────────────────────────────────────
# 3. Distance: current price vs Daily Demand Zone
# ─────────────────────────────────────────────────────────────────────────
def mit_distance(daily_zone, current_price: float, mit_cfg: MITConfig) -> str:
    """
    Near       -> price is inside the zone, or within distance_near_max_pct
                  above its proximal line.
    Approach   -> price is above the zone by distance_near_max_pct..
                  distance_approach_max_pct.
    Far Away   -> price is more than distance_approach_max_pct above the zone.
    Below Zone -> price has already dropped through the zone's distal line
                  (edge case, not in the base spec, flagged separately so
                  it isn't silently mislabelled "Near").
    """
    lo, hi = min(daily_zone.proximal, daily_zone.distal), max(daily_zone.proximal, daily_zone.distal)

    if lo <= current_price <= hi:
        return "Near"
    if current_price < lo:
        return "Below Zone"

    gap_pct = (current_price - hi) / hi * 100.0
    if gap_pct <= mit_cfg.distance_near_max_pct:
        return "Near"
    if gap_pct <= mit_cfg.distance_approach_max_pct:
        return "Approach"
    return "Far Away"


# ─────────────────────────────────────────────────────────────────────────
# 4. Per-symbol row (shared by both sheets)
# ─────────────────────────────────────────────────────────────────────────
def evaluate_mit_symbol(symbol: str, per_tf_zones: Dict, current_price: float,
                        mit_cfg: MITConfig) -> Optional[dict]:
    """Returns None if the symbol doesn't have BOTH a fresh Monthly and a
    fresh Daily Demand Zone right now -- only actionable pairs are reported,
    per instruction ('only what's needed to take the trade')."""
    monthly_zone = mit_pick_fresh_zone(per_tf_zones.get("M", []))
    daily_zone = mit_pick_fresh_zone(per_tf_zones.get("D", []))

    if monthly_zone is None or daily_zone is None or current_price != current_price:
        return None

    # Note: daily_zone here already came from mit_pick_fresh_zone(), which
    # only ever picks zones where z.fresh is True -- so "fresh / untested"
    # on the Daily Demand Zone is already guaranteed before we even get here.
    nested = mit_nested_demand_zone(daily_zone, monthly_zone, mit_cfg)

    return {
        "Symbol": symbol,
        "Current Price": round(current_price, mit_cfg.price_decimals),
        "Monthly Demand Zone": mit_zone_range_str(monthly_zone, mit_cfg.price_decimals),
        "Daily Demand Zone": mit_zone_range_str(daily_zone, mit_cfg.price_decimals),
        "Nested Demand": "YES" if nested["is_nested"] else "NO",
        "Daily-in-Monthly Overlap %": nested["overlap_pct"],
        "Max Deviation %": nested["deviation_pct"],
        "Relationship": mit_relationship(daily_zone, monthly_zone, mit_cfg),
        "Distance": mit_distance(daily_zone, current_price, mit_cfg),
    }


def run_mit_scan(all_per_tf: Dict[str, Dict], prices: Dict[str, float],
                 mit_cfg: MITConfig) -> "pd.DataFrame":
    """One row per symbol that currently has BOTH a fresh Monthly and a
    fresh Daily Demand Zone. Reuses ALL_PER_TF / PRICES exactly as the main
    pipeline produced them -- no re-detection."""
    rows = []
    for symbol, per_tf in all_per_tf.items():
        row = evaluate_mit_symbol(symbol, per_tf, prices.get(symbol, float("nan")), mit_cfg)
        if row is not None:
            rows.append(row)
    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=["Symbol", "Current Price", "Monthly Demand Zone",
                                     "Daily Demand Zone", "Nested Demand",
                                     "Daily-in-Monthly Overlap %", "Max Deviation %",
                                     "Relationship", "Distance"])
    return df.sort_values("Symbol").reset_index(drop=True)


# ─────────────────────────────────────────────────────────────────────────
# 5. Excel — write "MIT" (5 cols) and "Demand_Zone_Scan" (6 cols, with
# Current Price) from the same scan result. Also removes the old
# Trend_Strength_Scan sheet, per instruction, without touching the Section
# 15 cell that originally created it.
# ─────────────────────────────────────────────────────────────────────────
def _style_relationship_distance(ws, df_columns, mit_cfg: MITConfig):
    from openpyxl.styles import PatternFill
    REL_COLORS = {"Inside": "FF92D050"}          # green
    DIST_COLORS = {"Near": "FF92D050", "Approach": "FFFFFF00", "Far Away": "FFD9D9D9",
                   "Below Zone": "FFFF7700"}
    NESTED_COLORS = {"YES": "FF92D050", "NO": "FFD9D9D9"}   # v5.41

    rel_col = list(df_columns).index("Relationship") + 1 if "Relationship" in df_columns else None
    dist_col = list(df_columns).index("Distance") + 1 if "Distance" in df_columns else None
    nested_col = list(df_columns).index("Nested Demand") + 1 if "Nested Demand" in df_columns else None

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        if rel_col:
            val = str(row[rel_col - 1].value or "")
            fill_hex = REL_COLORS.get(val) or ("FFFFC000" if val.startswith("Above") else ("FFFF7700" if val == "Outside" else None))
            if fill_hex:
                row[rel_col - 1].fill = PatternFill("solid", fgColor=fill_hex)
        if dist_col:
            val = str(row[dist_col - 1].value or "")
            fill_hex = DIST_COLORS.get(val)
            if fill_hex:
                row[dist_col - 1].fill = PatternFill("solid", fgColor=fill_hex)
        if nested_col:
            val = str(row[nested_col - 1].value or "")
            fill_hex = NESTED_COLORS.get(val)
            if fill_hex:
                row[nested_col - 1].fill = PatternFill("solid", fgColor=fill_hex)


def _write_df_sheet(wb, sheet_name: str, df: "pd.DataFrame", mit_cfg: MITConfig, index: int = 0):
    from openpyxl.styles import PatternFill, Font, Alignment

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name, index=index)

    HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")
    HEADER_FONT = Font(color="FFFFFFFF", bold=True)
    for c_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

    for r_idx, (_, row) in enumerate(df.iterrows(), start=2):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val if val == val else "")

    _style_relationship_distance(ws, df.columns, mit_cfg)

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 40)
    return ws


def add_mit_sheets_to_workbook(output_path: str, scan_df: "pd.DataFrame", mit_cfg: MITConfig):
    from openpyxl import load_workbook

    wb = load_workbook(output_path)

    if mit_cfg.old_scan_sheet_to_remove in wb.sheetnames:
        del wb[mit_cfg.old_scan_sheet_to_remove]

    mit_df = scan_df[["Symbol", "Current Price", "Monthly Demand Zone", "Daily Demand Zone",
                      "Nested Demand", "Daily-in-Monthly Overlap %", "Max Deviation %",
                      "Relationship", "Distance"]]
    _write_df_sheet(wb, mit_cfg.mit_sheet_name, mit_df, mit_cfg, index=0)
    _write_df_sheet(wb, mit_cfg.scan_sheet_name, scan_df, mit_cfg, index=1)

    wb.save(output_path)


# ======================= NOTEBOOK CELL 90 =======================
# ══════════════════════════════════════════════════════════════════════════
# Section 25 (MIT v2.0 — simplified): Run Scan & Write Sheets
#
# Run this cell AFTER Section 16 ("Run Full Pipeline") has completed and
# saved CFG.output_path. It reuses ALL_PER_TF / PRICES exactly as that
# pipeline produced them, and:
#   1. Writes "MIT"              -> Symbol, Current Price, Monthly Demand
#                                    Zone, Daily Demand Zone, Nested Demand,
#                                    Daily-in-Monthly Overlap %,
#                                    Max Deviation %, Relationship, Distance
#   2. Writes "Demand_Zone_Scan"  -> same columns (v5.41: Nested Demand
#                                    feature added, see Section 23 markdown)
#   3. Removes the old "Trend_Strength_Scan" sheet
# Every other sheet in the workbook is left exactly as Section 15/16 wrote
# it. Safe to re-run any number of times.
# ══════════════════════════════════════════════════════════════════════════

MIT_CFG = MITConfig()

# Optional overrides:
# MIT_CFG.relationship_above_max_pct = 2.0
# MIT_CFG.distance_near_max_pct = 2.0
# MIT_CFG.distance_approach_max_pct = 5.0
# MIT_CFG.nested_max_deviation_pct = 3.0   # v5.41: Nested Demand Zone tolerance

if daily_data and MIT_CFG.enabled:
    MIT_SCAN_DF = run_mit_scan(ALL_PER_TF, PRICES, MIT_CFG)
    add_mit_sheets_to_workbook(CFG.output_path, MIT_SCAN_DF, MIT_CFG)

    print(f"\n📈 MIT / Demand Zone Scan — {len(MIT_SCAN_DF)} symbol(s) with a fresh Monthly + Daily Demand Zone.")
    print(f"   'MIT' and 'Demand_Zone_Scan' sheets written to: {CFG.output_path}")
    print(f"   'Trend_Strength_Scan' sheet removed.")
    if not MIT_SCAN_DF.empty:
        print(MIT_SCAN_DF.to_string(index=False))
else:
    print("No data loaded, or MIT_CFG.enabled=False — run Section 16 first / re-enable MIT_CFG.")


# ======================= NOTEBOOK CELL 92 =======================
# ══════════════════════════════════════════════════════════════════════════
# Section 27 (v5.34): Dual Momentum Scan -- Gary Antonacci's "Dual Momentum
# Investing" framework, merged into the existing Trend_Strength_Scan sheet
# (user request, Hinglish: "isme jo Trend Strength scan hai, ek sheet hai
# usme, usi mein karna hai"). Purely additive -- nothing above this cell is
# touched, and no other sheet is modified.
#
#   Model 1 (Relative Momentum): rank every symbol in the universe by
#     trailing 12-month return (calendar-based, same convention as the
#     v5.31 fix used elsewhere in this notebook) -> 0-100 percentile.
#   Model 2 (Absolute Momentum): trend filter applied at TWO levels --
#     (a) whole-market regime, via a benchmark index's 12M excess return
#         vs a risk-free proxy (RISK-ON / RISK-OFF, same value every row)
#     (b) each stock's OWN 12M excess return vs the same risk-free rate
#         (UP / DOWN -- a stock can trend even in a soft market)
#   Model 3 (Dual Momentum): combines both into one verdict per symbol.
#
# Deliberately kept to the book's single-parameter discipline (Section 8's
# overfitting warning) -- only ONE lookback (12 months) drives the ranking
# and regime call; 6-month return is shown for context only, never used to
# rank or gate anything.
# ══════════════════════════════════════════════════════════════════════════

from dataclasses import dataclass
from typing import Dict, Tuple
import pandas as pd


@dataclass
class DualMomentumConfig:
    enabled: bool = True
    benchmark_ticker: str = "^NSEI"          # Nifty 50. Use "^CRSLDX" for Nifty 500 instead.
    risk_free_annual_pct: float = 6.5        # proxy for the 91-day T-bill / repo-linked yield --
                                              # update this yourself to the current rate.
    primary_lookback_months: int = 12        # GEM-style single parameter -- drives rank + regime.
    secondary_lookback_months: int = 6       # context column only -- never ranks or gates.
    high_conviction_percentile: float = 70.0 # top-of-universe relative momentum -> High Conviction
    low_conviction_percentile: float = 30.0  # bottom-of-universe -> Avoid / Weak
    price_decimals: int = 2
    target_sheet_name: str = "Trend_Strength_Scan"  # merge target -- v5.34 user request
    merge_key_existing: str = "Stock Name"           # column name on the existing sheet
    merge_key_new: str = "Symbol"                    # column name on the momentum scan


# ─────────────────────────────────────────────────────────────────────────
# 1. Calendar-based trailing return (matches the v5.31 calendar-lookback
#    convention used by compute_trend_strength / compute_dist_from_52wk_high
#    above -- a real "past 12 months", not a 252-trading-day stand-in).
# ─────────────────────────────────────────────────────────────────────────
def _calendar_trailing_return_pct(close_series: "pd.Series", months: int) -> float:
    """Total return (%) from the last available Close ON OR BEFORE (as_of - months)
    to the latest Close. Returns NaN if there isn't enough history for a genuine
    N-month lookback -- never guesses off a shorter window."""
    if close_series is None or close_series.empty:
        return float("nan")
    close_series = close_series.dropna()
    if close_series.empty:
        return float("nan")
    as_of = close_series.index.max()
    cutoff = as_of - pd.DateOffset(months=months)
    if close_series.index.min() > cutoff:
        return float("nan")
    window = close_series.loc[close_series.index <= cutoff]
    if window.empty:
        return float("nan")
    start_price = float(window.iloc[-1])
    end_price = float(close_series.iloc[-1])
    if start_price <= 0:
        return float("nan")
    return round((end_price / start_price - 1.0) * 100.0, 2)


# ─────────────────────────────────────────────────────────────────────────
# 2. Absolute momentum -- whole-market regime (benchmark index vs risk-free)
# ─────────────────────────────────────────────────────────────────────────
def fetch_benchmark_series(cfg: DualMomentumConfig) -> "pd.Series":
    """Small, separate fetch (~1 symbol) for the regime filter -- not part of
    the main TICKERS cache, since it's a single index, not the scan universe."""
    try:
        data = yf.download(cfg.benchmark_ticker, period="2y", interval="1d",
                           auto_adjust=False, progress=False)
        if data is None or data.empty:
            logger.warning(f"Dual Momentum: no data returned for benchmark '{cfg.benchmark_ticker}'.")
            return pd.Series(dtype=float)
        close = data["Close"]
        if isinstance(close, pd.DataFrame):   # yfinance sometimes returns a 1-col DataFrame
            close = close.iloc[:, 0]
        return close.dropna()
    except Exception as e:
        logger.warning(f"Dual Momentum: failed to fetch benchmark '{cfg.benchmark_ticker}': {e}")
        return pd.Series(dtype=float)


def compute_market_regime(benchmark_close: "pd.Series", cfg: DualMomentumConfig) -> dict:
    """Book's Model 2 (Absolute Momentum), applied at the INDEX level: trailing
    12-month return vs the risk-free rate. Positive excess -> RISK-ON. Negative
    -> RISK-OFF (book's rule is to move to safety/bonds; this notebook doesn't
    hold a bonds sleeve, so RISK-OFF is surfaced as a sizing flag -- reduce new
    long exposure -- not an auto-executed switch)."""
    ret_12m = _calendar_trailing_return_pct(benchmark_close, cfg.primary_lookback_months)
    if ret_12m != ret_12m:
        return {"benchmark_12m_return_pct": float("nan"), "excess_return_pct": float("nan"),
                "regime": "UNKNOWN (insufficient benchmark history)"}
    excess = round(ret_12m - cfg.risk_free_annual_pct, 2)
    regime = "RISK-ON" if excess > 0 else "RISK-OFF"
    return {"benchmark_12m_return_pct": ret_12m, "excess_return_pct": excess, "regime": regime}


# ─────────────────────────────────────────────────────────────────────────
# 3. Relative + per-stock absolute momentum, combined into one scan
# ─────────────────────────────────────────────────────────────────────────
def compute_symbol_momentum(daily_df: "pd.DataFrame", cfg: DualMomentumConfig) -> dict:
    if daily_df is None or daily_df.empty or "Close" not in daily_df.columns:
        return {"ret_12m": float("nan"), "ret_6m": float("nan")}
    close = daily_df["Close"].dropna()
    return {
        "ret_12m": _calendar_trailing_return_pct(close, cfg.primary_lookback_months),
        "ret_6m": _calendar_trailing_return_pct(close, cfg.secondary_lookback_months),
    }


def build_dual_momentum_scan(daily_data: Dict[str, "pd.DataFrame"], prices: Dict[str, float],
                             cfg: DualMomentumConfig) -> Tuple["pd.DataFrame", dict]:
    """One row per symbol with enough history for a 12-month lookback. Ranked by
    trailing 12M return (Model 1); each row also carries the whole-market regime
    (Model 2a, same value every row) and the stock's own absolute-momentum flag
    (Model 2b), combined into a Dual Momentum Verdict (Model 3)."""
    benchmark_close = fetch_benchmark_series(cfg)
    regime = compute_market_regime(benchmark_close, cfg)

    rows = []
    for symbol, df in daily_data.items():
        m = compute_symbol_momentum(df, cfg)
        if m["ret_12m"] != m["ret_12m"]:
            continue   # not enough history -- skip rather than guess
        rows.append({
            cfg.merge_key_new: symbol,
            "12M Return %": m["ret_12m"],
            "6M Return %": m["ret_6m"],
        })

    df_out = pd.DataFrame(rows)
    if df_out.empty:
        return df_out, regime

    df_out = df_out.sort_values("12M Return %", ascending=False).reset_index(drop=True)
    n = len(df_out)
    rank = df_out.index + 1
    df_out["Relative Momentum Percentile"] = ((n - rank + 1) / n * 100.0).round(1)

    df_out["Stock Absolute Momentum"] = df_out["12M Return %"].apply(
        lambda r: "UP" if (r == r and r - cfg.risk_free_annual_pct > 0) else "DOWN"
    )
    df_out["Market Regime"] = regime["regime"]

    def verdict(row):
        pct = row["Relative Momentum Percentile"]
        if pct != pct:
            return "Insufficient Data"
        if regime["regime"] == "RISK-OFF":
            return "Reduce Size (Market Risk-Off)"
        if pct >= cfg.high_conviction_percentile and row["Stock Absolute Momentum"] == "UP":
            return "High Conviction"
        if pct <= cfg.low_conviction_percentile or row["Stock Absolute Momentum"] == "DOWN":
            return "Avoid / Weak"
        return "Watch"

    df_out["Dual Momentum Verdict"] = df_out.apply(verdict, axis=1)
    return df_out, regime


# ─────────────────────────────────────────────────────────────────────────
# 4. Merge into the EXISTING Trend_Strength_Scan sheet (v5.34 user request)
#    -- re-open the already-saved workbook, read that one sheet back into a
#    DataFrame, left-merge the Dual Momentum columns onto it by symbol, and
#    rewrite the SAME sheet in place at its original tab position. No other
#    sheet is touched -- self-contained writer, doesn't depend on Section
#    15's internal helpers (same independence as Section 23's MIT sheets).
# ─────────────────────────────────────────────────────────────────────────
def merge_dual_momentum_into_trend_strength(output_path: str, df_dm: "pd.DataFrame",
                                            regime: dict, cfg: DualMomentumConfig):
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils.dataframe import dataframe_to_rows

    wb = load_workbook(output_path)
    if cfg.target_sheet_name not in wb.sheetnames:
        logger.warning(f"Dual Momentum: '{cfg.target_sheet_name}' sheet not found -- "
                       f"run Section 16 first.")
        return
    orig_index = wb.sheetnames.index(cfg.target_sheet_name)
    ws_old = wb[cfg.target_sheet_name]

    rows = list(ws_old.iter_rows(values_only=True))
    if not rows:
        logger.warning(f"Dual Momentum: '{cfg.target_sheet_name}' sheet is empty -- nothing to merge.")
        return
    header, *data_rows = rows
    df_existing = pd.DataFrame(data_rows, columns=list(header))

    dm_cols = [cfg.merge_key_new, "12M Return %", "6M Return %", "Relative Momentum Percentile",
              "Stock Absolute Momentum", "Market Regime", "Dual Momentum Verdict"]
    df_dm_small = df_dm[[c for c in dm_cols if c in df_dm.columns]].rename(
        columns={cfg.merge_key_new: cfg.merge_key_existing}
    )
    df_merged = df_existing.merge(df_dm_small, on=cfg.merge_key_existing, how="left")

    wb.remove(ws_old)
    ws = wb.create_sheet(title=cfg.target_sheet_name, index=orig_index)

    HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")
    HEADER_FONT = Font(color="FFFFFFFF", bold=True)
    VERDICT_COLORS = {
        "High Conviction": "FF92D050",               # green
        "Watch": "FFFFFF00",                         # yellow
        "Avoid / Weak": "FFD9D9D9",                  # grey
        "Reduce Size (Market Risk-Off)": "FFFF7700", # orange
    }
    for r_idx, row in enumerate(dataframe_to_rows(df_merged, index=False, header=True), start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=(val if val == val else ""))
            if r_idx == 1:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = Alignment(horizontal="center")

    if "Dual Momentum Verdict" in df_merged.columns:
        v_col = list(df_merged.columns).index("Dual Momentum Verdict") + 1
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            fill_hex = VERDICT_COLORS.get(str(row[v_col - 1].value or ""))
            if fill_hex:
                row[v_col - 1].fill = PatternFill("solid", fgColor=fill_hex)

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

    wb.save(output_path)


# ======================= NOTEBOOK CELL 93 =======================
# ══════════════════════════════════════════════════════════════════════════
# Section 27 -- Run Dual Momentum Scan & Merge into Trend_Strength_Scan
#
# Run this cell AFTER Section 16 ("Run Full Pipeline") has completed and
# saved CFG.output_path (Trend_Strength_Scan sheet must already exist).
# Reuses daily_data / PRICES exactly as that pipeline produced them -- no
# re-fetch of the main universe (only one extra small fetch, for the
# benchmark index).
# ══════════════════════════════════════════════════════════════════════════

DM_CFG = DualMomentumConfig()

# Optional overrides:
# DM_CFG.benchmark_ticker = "^CRSLDX"   # Nifty 500 instead of Nifty 50
# DM_CFG.risk_free_annual_pct = 6.5     # update to the current 91-day T-bill / repo-linked yield
# DM_CFG.high_conviction_percentile = 70.0
# DM_CFG.low_conviction_percentile = 30.0

if daily_data and DM_CFG.enabled:
    DUAL_MOMENTUM_DF, MARKET_REGIME = build_dual_momentum_scan(daily_data, PRICES, DM_CFG)
    if not DUAL_MOMENTUM_DF.empty:
        merge_dual_momentum_into_trend_strength(CFG.output_path, DUAL_MOMENTUM_DF, MARKET_REGIME, DM_CFG)
        print(f"\n Dual Momentum Scan -- {len(DUAL_MOMENTUM_DF)} symbol(s) ranked by 12M relative momentum.")
        print(f"   Market Regime: {MARKET_REGIME['regime']}  "
              f"(Benchmark 12M: {MARKET_REGIME['benchmark_12m_return_pct']}%, "
              f"Excess vs risk-free: {MARKET_REGIME['excess_return_pct']}%)")
        print(f"   Merged into '{DM_CFG.target_sheet_name}' sheet in: {CFG.output_path}")
        print(DUAL_MOMENTUM_DF.head(15).to_string(index=False))
    else:
        print("Dual Momentum: no symbols had enough history for a 12-month lookback.")
else:
    print("No data loaded, or DM_CFG.enabled=False -- run Section 16 first / re-enable DM_CFG.enabled.")


# ======================= NOTEBOOK CELL 95 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28 (v5.42, additive only): Multi-Timeframe Nested Demand Zone
# Scanner -- HIGHER TIMEFRAME (Monthly/Quarterly/Half-Yearly/Yearly) Main
# Demand Zone containing a fully-inside, Fresh + Unmitigated SMALLER
# TIMEFRAME (Daily/Weekly) Demand Zone.
#
# User request (Hinglish): "Nested Demand Zone" concept jo pehle MIT scanner
# (Section 23, Monthly -> Daily only) mein tha, usko extend karo:
#   Monthly     -> Daily / Weekly
#   Quarterly   -> Daily / Weekly
#   Half-Yearly -> Daily / Weekly
#   Yearly      -> Daily / Weekly
# with STRICT full containment (Nested Zone High <= Main Zone High AND
# Nested Zone Low >= Main Zone Low -- no tolerance/poke-out, unlike MIT's
# nested_max_deviation_pct=3% band), Nested leg must be Fresh + Unmitigated
# (fresh AND not wick_touched), max 15% distance from current price, and a
# 3-tier Nearby/Approaching/Far Away classification with its own colours.
#
# IMPORTANT -- nothing above this section is touched. This reuses
# ALL_PER_TF / PRICES / CFG exactly as Section 16 ("Run Full Pipeline")
# produced them (same DemandZone objects, same .fresh / .wick_touched /
# .proximal / .distal fields the rest of the notebook already relies on --
# see Section 6). It does not re-detect or re-score any zone; it only reads
# already-computed zones and reports containment relationships between them.
#
# Design note on "Wick-to-Wick": the instruction allows the Main (higher-TF)
# zone to be treated as its full High->Low candle range. Rather than
# re-deriving that from raw OHLC (which would risk drifting from however
# Section 7/7b already built the zone for that timeframe), this module uses
# each zone's own .proximal/.distal exactly as the existing scanner computed
# them -- i.e. "the existing scanner's current logic," left unmodified, per
# the instruction not to change any existing demand-zone identification rule.
# ════════════════════════════════════════════════════════════════════════════════

from dataclasses import dataclass as _nested_dataclass, field as _nested_field
from typing import Dict as _NDict, Optional as _NOptional
import pandas as pd


@_nested_dataclass
class NestedHTFConfig:
    enabled: bool = True
    higher_tfs: list = _nested_field(default_factory=lambda: ["M", "Q", "H", "Y"])
    lower_tfs: list = _nested_field(default_factory=lambda: ["D", "W"])
    max_distance_pct: float = 15.0          # point 7: zones beyond this are dropped entirely
    nearby_max_pct: float = 5.0             # point 8: 3-tier classification
    approaching_max_pct: float = 10.0       # (nearby_max_pct, approaching_max_pct] -> Approaching
    # (approaching_max_pct, max_distance_pct] -> Far Away; beyond max_distance_pct -> dropped
    price_decimals: int = 2
    sheet_name: str = "Nested_Demand_Zones"


# Reuses the existing scanner's own NEAR/APPROACHING/FAR AWAY colours
# (see COLOR_MAP, Section 15) rather than inventing a new palette, per
# "Existing colour scheme agar available hai to usko disturb mat karo."
NESTED_HTF_DIST_COLORS = {
    "Nearby":      "FF92D050",   # green
    "Approaching": "FFFFFF00",   # yellow
    "Far Away":    "FFD9D9D9",   # grey
}


def _nested_zone_range_str(zone, decimals: int) -> str:
    lo = round(min(zone.proximal, zone.distal), decimals)
    hi = round(max(zone.proximal, zone.distal), decimals)
    return f"{lo:.{decimals}f}-{hi:.{decimals}f}"


def is_fully_inside(inner_zone, outer_zone) -> bool:
    """Point 4: STRICT containment, no tolerance --
    Nested Zone High <= Main Zone High AND Nested Zone Low >= Main Zone Low."""
    outer_lo = min(outer_zone.proximal, outer_zone.distal)
    outer_hi = max(outer_zone.proximal, outer_zone.distal)
    inner_lo = min(inner_zone.proximal, inner_zone.distal)
    inner_hi = max(inner_zone.proximal, inner_zone.distal)
    return inner_hi <= outer_hi and inner_lo >= outer_lo


def is_zone_unmitigated(zone) -> bool:
    """Point 5/6: Fresh + never wick-touched -- the 'No Compromise' rule.
    Reuses the same virgin-only gate Section 13's find_nested_pairs() already
    uses (zone.fresh and not zone.wick_touched), so this module's definition
    of 'Fresh' matches the rest of the scanner exactly."""
    return bool(zone.fresh) and not bool(zone.wick_touched)


def classify_nested_distance(nested_zone, current_price: float,
                              ncfg: "NestedHTFConfig"):
    """Point 7/8: Distance % = abs(Current Price - Zone Price) / Current
    Price x 100, where Zone Price is the NESTED (smaller-TF) zone's proximal
    line -- that's the actual entry trigger, the same reference point
    mit_distance() and the existing per-zone distance_pct already use.
    Returns (category, distance_pct) or None if beyond max_distance_pct."""
    if nested_zone.proximal == 0 or current_price != current_price:
        return None
    distance_pct = abs(current_price - nested_zone.proximal) / current_price * 100.0
    if distance_pct > ncfg.max_distance_pct:
        return None
    if distance_pct <= ncfg.nearby_max_pct:
        category = "Nearby"
    elif distance_pct <= ncfg.approaching_max_pct:
        category = "Approaching"
    else:
        category = "Far Away"
    return category, round(distance_pct, 2)


def find_htf_nested_demand_zones(all_per_tf: _NDict[str, _NDict], prices: _NDict[str, float],
                                  cfg: "Config", ncfg: "NestedHTFConfig") -> pd.DataFrame:
    """One row per (symbol, main-zone, nested-zone) triple satisfying ALL of:
      1. nested (smaller-TF) zone is a valid Demand Zone from the existing
         per-TF detection (Sections 7-9) -- no re-detection here.
      2. nested zone is Fresh + Unmitigated (is_zone_unmitigated).
      3. nested zone is completely inside the main (higher-TF) zone
         (is_fully_inside).
      4. main zone itself is Fresh, per the existing scanner's own rules.
      5. within max_distance_pct (default 15%) of current price.
    """
    rows = []
    for symbol, per_tf in all_per_tf.items():
        cur_price = prices.get(symbol, float("nan"))
        if cur_price != cur_price:   # NaN guard
            continue
        for higher_tf in ncfg.higher_tfs:
            main_zones = [z for z in per_tf.get(higher_tf, []) if z.fresh]
            if not main_zones:
                continue
            for lower_tf in ncfg.lower_tfs:
                nested_candidates = [z for z in per_tf.get(lower_tf, []) if is_zone_unmitigated(z)]
                if not nested_candidates:
                    continue
                for main_zone in main_zones:
                    for nested_zone in nested_candidates:
                        if not is_fully_inside(nested_zone, main_zone):
                            continue
                        dist = classify_nested_distance(nested_zone, cur_price, ncfg)
                        if dist is None:
                            continue
                        category, distance_pct = dist
                        rows.append({
                            "Symbol":             symbol,
                            "Current Price":      round(cur_price, ncfg.price_decimals),
                            "Main TF":             cfg.tf_full_names.get(higher_tf, higher_tf),
                            "Main Zone":           _nested_zone_range_str(main_zone, ncfg.price_decimals),
                            "Main Zone Status":    "Fresh",
                            "Nested TF":           cfg.tf_full_names.get(lower_tf, lower_tf),
                            "Nested Zone":         _nested_zone_range_str(nested_zone, ncfg.price_decimals),
                            "Nested Zone Status":  "Fresh",
                            "Distance %":          distance_pct,
                            "Category":            category,
                            "Nested Demand Zone":  f"{cfg.tf_full_names.get(higher_tf, higher_tf)} \u2192 {cfg.tf_full_names.get(lower_tf, lower_tf)}",
                        })

    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=["Symbol", "Current Price", "Main TF", "Main Zone",
                                     "Main Zone Status", "Nested TF", "Nested Zone",
                                     "Nested Zone Status", "Distance %", "Category",
                                     "Nested Demand Zone"])
    return df.sort_values(["Distance %", "Symbol"]).reset_index(drop=True)


def add_nested_htf_sheet_to_workbook(output_path: str, nested_df: pd.DataFrame,
                                      ncfg: "NestedHTFConfig"):
    """Writes/replaces ONLY the ncfg.sheet_name sheet by re-opening the
    already-saved workbook -- mirrors add_mit_sheets_to_workbook()'s pattern
    (Section 23) so nothing Section 15/16 wrote is disturbed."""
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment

    wb = load_workbook(output_path)
    if ncfg.sheet_name in wb.sheetnames:
        del wb[ncfg.sheet_name]
    ws = wb.create_sheet(title=ncfg.sheet_name)

    HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")
    HEADER_FONT = Font(color="FFFFFFFF", bold=True)
    for c_idx, col_name in enumerate(nested_df.columns, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

    cat_col = list(nested_df.columns).index("Category") + 1 if "Category" in nested_df.columns else None
    for r_idx, (_, row) in enumerate(nested_df.iterrows(), start=2):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val if val == val else "")
        if cat_col:
            fill_hex = NESTED_HTF_DIST_COLORS.get(str(row["Category"]))
            if fill_hex:
                ws.cell(row=r_idx, column=cat_col).fill = PatternFill("solid", fgColor=fill_hex)

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 40)

    wb.save(output_path)

print("Section 28 loaded: find_htf_nested_demand_zones(), is_fully_inside(), "
      "is_zone_unmitigated(), classify_nested_distance(), add_nested_htf_sheet_to_workbook().")


# ======================= NOTEBOOK CELL 97 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28b: Nested Demand Zone (HTF containment) -- Run Scan & Write Sheet
# ════════════════════════════════════════════════════════════════════════════════

NESTED_HTF_CFG = NestedHTFConfig()

# Optional overrides:
# NESTED_HTF_CFG.max_distance_pct = 15.0
# NESTED_HTF_CFG.nearby_max_pct = 5.0
# NESTED_HTF_CFG.approaching_max_pct = 10.0

if daily_data and NESTED_HTF_CFG.enabled:
    NESTED_HTF_DF = find_htf_nested_demand_zones(ALL_PER_TF, PRICES, CFG, NESTED_HTF_CFG)
    add_nested_htf_sheet_to_workbook(CFG.output_path, NESTED_HTF_DF, NESTED_HTF_CFG)

    print(f"\n\U0001FA86 Nested Demand Zones (HTF containment) \u2014 {len(NESTED_HTF_DF)} pair(s) found "
          f"across Monthly/Quarterly/Half-Yearly/Yearly \u2192 Daily/Weekly.")
    print(f"   '{NESTED_HTF_CFG.sheet_name}' sheet written to: {CFG.output_path}")
    if not NESTED_HTF_DF.empty:
        print(NESTED_HTF_DF[["Symbol", "Nested Demand Zone", "Nested Zone", "Main Zone",
                             "Distance %", "Category"]].to_string(index=False))
else:
    print("No data loaded, or NESTED_HTF_CFG.enabled=False \u2014 run Section 16 first / re-enable NESTED_HTF_CFG.")


# ======================= NOTEBOOK CELL 101 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28d (v5.43, additive only): Nested Demand Zone -- 4 Priority Enhancements
#   1. Base-on-Base flag       -- nested zone's proximal sits right at the HTF
#                                  zone's proximal (Sam Seiden's highest-conviction
#                                  nested pattern).
#   2. Dist to HTF Proximal %  -- how far the nested zone's proximal is from the
#                                  main zone's proximal (the single most actionable
#                                  "trade now vs wait" number).
#   3. Nested Zone Age + Freshness Band -- how many days the nested zone has sat
#                                  untouched (Fresh <30d / Seasoned 30-90d / Mature 90d+).
#   4. Post-Nested Reaction Quality -- how strong the rally out of the nested zone
#                                  already was (Strong >=15% / Moderate >=8% / Weak).
#
# IMPORTANT -- nothing in Section 28/28b/28c above is touched. This section reuses
# is_fully_inside(), is_zone_unmitigated(), classify_nested_distance(),
# NestedHTFConfig and add_nested_htf_sheet_to_workbook() exactly as Section 28
# defined them -- same containment / freshness / distance rules, unchanged. It
# only adds 4 new informational columns on top of the same pair-finding loop and
# re-writes the SAME 'Nested_Demand_Zones' sheet (enriched), via the same
# generic sheet-writer Section 28 already wrote (no sheet-writing logic changed).
# ════════════════════════════════════════════════════════════════════════════════

BASE_ON_BASE_TOLERANCE_PCT = 1.5   # point 1: nested proximal within this %% of main proximal
AGE_FRESH_MAX_DAYS = 30            # point 3: <30d = Fresh
AGE_SEASONED_MAX_DAYS = 90         # point 3: 30-90d = Seasoned, >90d = Mature
REACTION_STRONG_MIN_PCT = 15.0     # point 4: Total Rally %% >=15 = Strong
REACTION_MODERATE_MIN_PCT = 8.0    # point 4: >=8 = Moderate, else Weak


def is_base_on_base(nested_zone, main_zone, tolerance_pct: float = BASE_ON_BASE_TOLERANCE_PCT) -> bool:
    """Point 1: True if the nested (smaller-TF) zone's proximal sits within
    tolerance_pct of the main (higher-TF) zone's proximal -- i.e. price rallied
    out of the HTF zone and re-based right at that same level."""
    if not main_zone.proximal:
        return False
    gap_pct = abs(nested_zone.proximal - main_zone.proximal) / main_zone.proximal * 100.0
    return gap_pct <= tolerance_pct


def dist_to_main_proximal_pct(nested_zone, main_zone) -> float:
    """Point 2: %% distance of the nested zone's proximal from the main zone's
    proximal -- separate from (and smaller-scale than) the existing
    'Distance %%' column, which measures distance from CURRENT PRICE."""
    if not main_zone.proximal:
        return float("nan")
    return round(abs(nested_zone.proximal - main_zone.proximal) / main_zone.proximal * 100.0, 2)


def zone_age_days(zone, as_of_date):
    """Point 3: days between the nested zone's breakout_date and as_of_date
    (the latest available Daily bar for that symbol). Returns None if either
    date is unavailable."""
    if as_of_date is None:
        return None
    bd = getattr(zone, "breakout_date", None)
    if bd is None or (hasattr(pd, "isna") and pd.isna(bd)):
        return None
    try:
        return (as_of_date - bd).days
    except Exception:
        return None


def age_band(age_days) -> str:
    """Point 3: Fresh <30d / Seasoned 30-90d / Mature >90d."""
    if age_days is None:
        return "N/A"
    if age_days < AGE_FRESH_MAX_DAYS:
        return "Fresh"
    elif age_days <= AGE_SEASONED_MAX_DAYS:
        return "Seasoned"
    else:
        return "Mature"


def reaction_quality_label(total_rally_pct: float) -> str:
    """Point 4: Strong >=15%% / Moderate >=8%% / Weak <8%%, off the nested
    zone's own total_rally_pct (already computed by Section 7's rally
    measurement -- not re-derived here)."""
    if total_rally_pct is None or total_rally_pct != total_rally_pct:  # NaN guard
        return "Weak"
    if total_rally_pct >= REACTION_STRONG_MIN_PCT:
        return "Strong"
    elif total_rally_pct >= REACTION_MODERATE_MIN_PCT:
        return "Moderate"
    else:
        return "Weak"


def find_htf_nested_demand_zones_enhanced(all_per_tf: _NDict[str, _NDict], prices: _NDict[str, float],
                                           cfg: "Config", ncfg: "NestedHTFConfig",
                                           daily_data: _NOptional[_NDict] = None) -> pd.DataFrame:
    """Same pair-finding loop as Section 28's find_htf_nested_demand_zones() --
    same containment / freshness / distance-cap rules, unchanged -- plus the
    4 new priority columns above. daily_data (symbol -> Daily OHLC DataFrame,
    already fetched by Section 4) supplies the 'as of' date for Zone Age; if
    not passed, Age columns are left blank rather than guessed."""
    rows = []
    for symbol, per_tf in all_per_tf.items():
        cur_price = prices.get(symbol, float("nan"))
        if cur_price != cur_price:   # NaN guard
            continue

        as_of_date = None
        if daily_data and symbol in daily_data and len(daily_data[symbol]) > 0:
            as_of_date = daily_data[symbol].index[-1]

        for higher_tf in ncfg.higher_tfs:
            main_zones = [z for z in per_tf.get(higher_tf, []) if z.fresh]
            if not main_zones:
                continue
            for lower_tf in ncfg.lower_tfs:
                nested_candidates = [z for z in per_tf.get(lower_tf, []) if is_zone_unmitigated(z)]
                if not nested_candidates:
                    continue
                for main_zone in main_zones:
                    for nested_zone in nested_candidates:
                        if not is_fully_inside(nested_zone, main_zone):
                            continue
                        dist = classify_nested_distance(nested_zone, cur_price, ncfg)
                        if dist is None:
                            continue
                        category, distance_pct = dist

                        bob = is_base_on_base(nested_zone, main_zone)
                        dist_main_prox_pct = dist_to_main_proximal_pct(nested_zone, main_zone)
                        age_d = zone_age_days(nested_zone, as_of_date)
                        band = age_band(age_d)
                        rq = reaction_quality_label(nested_zone.total_rally_pct)

                        rows.append({
                            "Symbol":                symbol,
                            "Current Price":         round(cur_price, ncfg.price_decimals),
                            "Main TF":                cfg.tf_full_names.get(higher_tf, higher_tf),
                            "Main Zone":              _nested_zone_range_str(main_zone, ncfg.price_decimals),
                            "Main Zone Status":       "Fresh",
                            "Nested TF":              cfg.tf_full_names.get(lower_tf, lower_tf),
                            "Nested Zone":            _nested_zone_range_str(nested_zone, ncfg.price_decimals),
                            "Nested Zone Status":     "Fresh",
                            "Distance %":             distance_pct,
                            "Category":               category,
                            "Nested Demand Zone":     f"{cfg.tf_full_names.get(higher_tf, higher_tf)} \u2192 {cfg.tf_full_names.get(lower_tf, lower_tf)}",
                            "Base-on-Base":           "Yes" if bob else "No",
                            "Dist to HTF Proximal %": dist_main_prox_pct,
                            "Nested Zone Age (days)": age_d if age_d is not None else "",
                            "Age Band":               band,
                            "Nested Reaction %":      round(nested_zone.total_rally_pct, 2),
                            "Reaction Quality":       rq,
                        })

    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=["Symbol", "Current Price", "Main TF", "Main Zone",
                                     "Main Zone Status", "Nested TF", "Nested Zone",
                                     "Nested Zone Status", "Distance %", "Category",
                                     "Nested Demand Zone", "Base-on-Base", "Dist to HTF Proximal %",
                                     "Nested Zone Age (days)", "Age Band", "Nested Reaction %",
                                     "Reaction Quality"])
    return df.sort_values(["Distance %", "Symbol"]).reset_index(drop=True)


print("Section 28d loaded: is_base_on_base(), dist_to_main_proximal_pct(), zone_age_days(), "
      "age_band(), reaction_quality_label(), find_htf_nested_demand_zones_enhanced().")

# ======================= NOTEBOOK CELL 103 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28e: Run the enhanced nested-zone scan and write the enriched sheet.
# Reuses NESTED_HTF_CFG (Section 28b) and add_nested_htf_sheet_to_workbook()
# (Section 28) UNCHANGED -- this cell only calls Section 28d's new function and
# writes its output to the SAME sheet name, so the workbook still has exactly
# one Nested Demand Zones sheet, now with the 4 extra columns.
# ════════════════════════════════════════════════════════════════════════════════

if daily_data and NESTED_HTF_CFG.enabled:
    NESTED_HTF_DF_ENHANCED = find_htf_nested_demand_zones_enhanced(
        ALL_PER_TF, PRICES, CFG, NESTED_HTF_CFG, daily_data=daily_data
    )
    add_nested_htf_sheet_to_workbook(CFG.output_path, NESTED_HTF_DF_ENHANCED, NESTED_HTF_CFG)

    print(f"\n🪆 Nested Demand Zones (enriched) — {len(NESTED_HTF_DF_ENHANCED)} pair(s) found.")
    print(f"   '{NESTED_HTF_CFG.sheet_name}' sheet re-written (with Base-on-Base, Dist to HTF "
          f"Proximal %, Age, Reaction Quality) to: {CFG.output_path}")
    if not NESTED_HTF_DF_ENHANCED.empty:
        print(NESTED_HTF_DF_ENHANCED[["Symbol", "Nested Demand Zone", "Nested Zone", "Main Zone",
                                       "Base-on-Base", "Dist to HTF Proximal %",
                                       "Nested Zone Age (days)", "Age Band",
                                       "Reaction Quality", "Distance %", "Category"]].to_string(index=False))
else:
    print("No data loaded, or NESTED_HTF_CFG.enabled=False — run Section 16 first / re-enable NESTED_HTF_CFG.")

# ======================= NOTEBOOK CELL 107 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28g (v5.44, additive only): Nested Demand Zone -- Full Enrichment.
# Adds, as a NEW/SEPARATE sheet (does not touch or alter the strict virgin-only
# 'Nested_Demand_Zones' sheet from Section 28d/28e, or Section 28's original
# containment/freshness rules):
#   5. Combined Score        -- 0.4*Main_Zone_Score + 0.5*Adjusted_Nested_Score + 0.1*HTF_Bonus
#   7. Overlap Quality %     -- reuses Section 13b's existing _overlap_pct() unchanged
#   8. Wick-Touch Soft-Flag  -- candidate set relaxed to admit FRESH-but-wick-touched
#                                nested zones too (tagged, with a -3 score modifier,
#                                instead of being hard-excluded like the strict sheet)
#   9. Zone Symmetry %       -- base_bars shape match between nested & main zone
#  11. S/R Confluence        -- 200 EMA / 52-Week High / prior-swing-high (polarity flip)
#
# Also carries forward items 1-4 (Base-on-Base, Dist to HTF Proximal %, Zone Age,
# Reaction Quality) from Section 28d so this sheet is a single complete view.
#
# Reused UNCHANGED from earlier sections: is_fully_inside(), classify_nested_distance(),
# NestedHTFConfig, _nested_zone_range_str(), _overlap_pct() (Section 13b),
# compute_dist_from_52wk_high() (Section 13g/23), cfg.ema_periods / cfg.tf_rank /
# cfg.near_52wk_high_pct, is_base_on_base() / dist_to_main_proximal_pct() /
# zone_age_days() / age_band() / reaction_quality_label() (Section 28d).
# Note on candidate set: is_zone_unmitigated() (Section 28, virgin-only) is
# deliberately NOT used as a hard filter here -- see point 8 -- so this function
# is intentionally separate from find_htf_nested_demand_zones()/_enhanced().
# ════════════════════════════════════════════════════════════════════════════════

SR_EMA200_TOLERANCE_PCT = 3.0   # point 11: nested proximal within this %% of the 200 EMA
                                 # (no existing scanner threshold covers this specific check,
                                 # so a fresh, clearly-labelled tolerance is used here)
WICK_TOUCH_SCORE_PENALTY = 3.0  # point 8: "1 touch = -3 score" per the improvement note


def overlap_quality_pct(nested_zone, main_zone) -> float:
    """Point 7: reuses Section 13b's existing _overlap_pct() (intersection / smaller
    zone's range * 100) exactly as-is. Under Section 28's STRICT full-containment gate
    this will always compute to 100.0 for any row that passed containment -- shown
    anyway (as requested) and would become genuinely informative if the containment
    rule is ever loosened to a tolerance band, matching how MIT already uses it."""
    return round(_overlap_pct(nested_zone, main_zone), 2)


def zone_symmetry_pct(nested_zone, main_zone) -> float:
    """Point 9: base_bars shape match between the nested and main zone bases --
    both tight (similar base length) implies more consistent institutional footprint."""
    denom = max(nested_zone.base_bars, main_zone.base_bars)
    if denom <= 0:
        return 100.0
    return round((1.0 - abs(nested_zone.base_bars - main_zone.base_bars) / denom) * 100.0, 2)


def wick_touch_soft_flag(zone):
    """Point 8: returns (count, label, score_modifier). The zone model only tracks a
    boolean wick_touched (Section 6), not a running count, so 'count' here is 0/1 --
    0 = fully virgin, 1 = touched-but-still-fresh ('almost virgin'). Never a hard
    filter -- callers that want strict virgin-only should keep using
    is_zone_unmitigated() (Section 28) as before."""
    if zone.wick_touched:
        return 1, "Almost Virgin", -WICK_TOUCH_SCORE_PENALTY
    return 0, "Virgin", 0.0


def _ema200_value(daily_df: pd.DataFrame, cfg: "Config"):
    """Mirrors Section 13b's compute_trend_context() EMA math exactly (same
    span=cfg.ema_periods[1], ewm(adjust=False), last close) but returns the raw
    EMA level instead of a trend tag, since no existing function exposes that value."""
    if daily_df is None or daily_df.empty:
        return None
    span_slow = cfg.ema_periods[1]
    close = daily_df["Close"].dropna()
    if len(close) < span_slow:
        return None
    return float(close.ewm(span=span_slow, adjust=False).mean().iloc[-1])


def sr_confluence(nested_zone, main_zone, daily_df, cfg: "Config"):
    """Point 11: checks the NESTED zone's proximal against three support/resistance
    references, reusing already-computed pipeline logic wherever it exists:
      - 200 EMA: recomputed via _ema200_value() (mirrors Section 13b, no existing
        function exposes the raw level) -- 'near' if within SR_EMA200_TOLERANCE_PCT.
      - 52-Week High: reuses compute_dist_from_52wk_high() (Section 13g/23) UNCHANGED,
        passing the zone's proximal as the price to check -- 'near' if within the
        scanner's existing cfg.near_52wk_high_pct threshold (same one Buy-on-Dip uses).
      - Prior Swing High: reuses nested_zone.is_polarity_flip (Section 13f/v5.22)
        UNCHANGED -- that flag already means "zone base sits at a prior resistance
        high the price broke through," i.e. exactly a prior swing high.
    Returns (tags: List[str], count: int).
    """
    tags = []
    ema200 = _ema200_value(daily_df, cfg) if daily_df is not None else None
    if ema200 and ema200 > 0:
        gap_pct = abs(nested_zone.proximal - ema200) / ema200 * 100.0
        if gap_pct <= SR_EMA200_TOLERANCE_PCT:
            tags.append("Near 200 EMA")
    if daily_df is not None and not daily_df.empty:
        dist_52w = compute_dist_from_52wk_high(daily_df, nested_zone.proximal, cfg)
        if dist_52w == dist_52w and 0 <= dist_52w <= cfg.near_52wk_high_pct:  # NaN guard
            tags.append("Near 52W High")
    if getattr(nested_zone, "is_polarity_flip", False):
        tags.append("Prior Swing High (Polarity Flip)")
    return tags, len(tags)


def find_htf_nested_demand_zones_full(all_per_tf: _NDict[str, _NDict], prices: _NDict[str, float],
                                       cfg: "Config", ncfg: "NestedHTFConfig",
                                       daily_data: _NOptional[_NDict] = None) -> pd.DataFrame:
    """Full-enrichment version of Section 28's pair-finding loop. Containment and
    distance-cap rules are UNCHANGED (is_fully_inside / classify_nested_distance);
    only the nested-candidate freshness gate is relaxed from strict virgin-only to
    'fresh' (wick-touched-but-fresh zones are included and tagged, see point 8)."""
    rows = []
    for symbol, per_tf in all_per_tf.items():
        cur_price = prices.get(symbol, float("nan"))
        if cur_price != cur_price:
            continue

        as_of_date = None
        daily_df = None
        if daily_data and symbol in daily_data and len(daily_data[symbol]) > 0:
            daily_df = daily_data[symbol]
            as_of_date = daily_df.index[-1]

        for higher_tf in ncfg.higher_tfs:
            main_zones = [z for z in per_tf.get(higher_tf, []) if z.fresh]
            if not main_zones:
                continue
            for lower_tf in ncfg.lower_tfs:
                # Point 8: soft candidate set -- fresh only, wick_touched NOT excluded.
                nested_candidates = [z for z in per_tf.get(lower_tf, []) if z.fresh]
                if not nested_candidates:
                    continue
                for main_zone in main_zones:
                    for nested_zone in nested_candidates:
                        if not is_fully_inside(nested_zone, main_zone):
                            continue
                        dist = classify_nested_distance(nested_zone, cur_price, ncfg)
                        if dist is None:
                            continue
                        category, distance_pct = dist

                        # points 1-4 (Section 28d, reused unchanged)
                        bob = is_base_on_base(nested_zone, main_zone)
                        dist_main_prox_pct = dist_to_main_proximal_pct(nested_zone, main_zone)
                        age_d = zone_age_days(nested_zone, as_of_date)
                        band = age_band(age_d)
                        rq = reaction_quality_label(nested_zone.total_rally_pct)

                        # points 7, 9, 8
                        overlap_q = overlap_quality_pct(nested_zone, main_zone)
                        symmetry = zone_symmetry_pct(nested_zone, main_zone)
                        wick_count, wick_label, wick_mod = wick_touch_soft_flag(nested_zone)

                        # point 5: Combined Score. HTF_Bonus interpretation (not
                        # spelled out further in the source doc): reuses the zone's
                        # OWN already-computed HTF-alignment signals -- v5.27
                        # trend_strength_bonus (3M/6M/52W High alignment) plus +5 if
                        # v5.16 Break of Structure (is_bos) fired -- rather than
                        # inventing an unrelated number.
                        adjusted_nested_score = round(nested_zone.score + wick_mod, 2)
                        htf_bonus = round(getattr(nested_zone, "trend_strength_bonus", 0.0)
                                           + (5.0 if getattr(nested_zone, "is_bos", False) else 0.0), 2)
                        combined_score = round(0.4 * main_zone.score
                                                + 0.5 * adjusted_nested_score
                                                + 0.1 * htf_bonus, 2)

                        # point 11
                        sr_tags, sr_count = sr_confluence(nested_zone, main_zone, daily_df, cfg)

                        rows.append({
                            "Symbol":                symbol,
                            "Current Price":         round(cur_price, ncfg.price_decimals),
                            "Main TF":                cfg.tf_full_names.get(higher_tf, higher_tf),
                            "Main Zone":              _nested_zone_range_str(main_zone, ncfg.price_decimals),
                            "Nested TF":              cfg.tf_full_names.get(lower_tf, lower_tf),
                            "Nested Zone":            _nested_zone_range_str(nested_zone, ncfg.price_decimals),
                            "Distance %":             distance_pct,
                            "Category":               category,
                            "Nested Demand Zone":     f"{cfg.tf_full_names.get(higher_tf, higher_tf)} \u2192 {cfg.tf_full_names.get(lower_tf, lower_tf)}",
                            "Base-on-Base":           "Yes" if bob else "No",
                            "Dist to HTF Proximal %": dist_main_prox_pct,
                            "Nested Zone Age (days)": age_d if age_d is not None else "",
                            "Age Band":               band,
                            "Reaction Quality":       rq,
                            "Overlap Quality %":      overlap_q,
                            "Zone Symmetry %":        symmetry,
                            "Wick Touch Count":       wick_count,
                            "Wick Touch Label":       wick_label,
                            "Main Zone Score":        round(main_zone.score, 2),
                            "Nested Zone Score (Adj.)": adjusted_nested_score,
                            "HTF Bonus":              htf_bonus,
                            "Combined Score":         combined_score,
                            "S/R Confluence":         ", ".join(sr_tags) if sr_tags else "None",
                            "S/R Confluence Count":   sr_count,
                        })

    cols = ["Symbol", "Current Price", "Main TF", "Main Zone", "Nested TF", "Nested Zone",
            "Distance %", "Category", "Nested Demand Zone", "Base-on-Base",
            "Dist to HTF Proximal %", "Nested Zone Age (days)", "Age Band", "Reaction Quality",
            "Overlap Quality %", "Zone Symmetry %", "Wick Touch Count", "Wick Touch Label",
            "Main Zone Score", "Nested Zone Score (Adj.)", "HTF Bonus", "Combined Score",
            "S/R Confluence", "S/R Confluence Count"]
    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=cols)
    return df.sort_values(["Combined Score"], ascending=False).reset_index(drop=True)


print("Section 28g loaded: overlap_quality_pct(), zone_symmetry_pct(), wick_touch_soft_flag(), "
      "sr_confluence(), find_htf_nested_demand_zones_full().")

# ======================= NOTEBOOK CELL 109 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28h: Run the full-enrichment nested-zone scan and write it to a NEW sheet
# ('Nested_Demand_Zones_Full'). Reuses NESTED_HTF_CFG and
# add_nested_htf_sheet_to_workbook() UNCHANGED -- only ncfg.sheet_name is swapped
# via a lightweight copy so the strict 'Nested_Demand_Zones' sheet from Section
# 28e is left exactly as it was.
# ════════════════════════════════════════════════════════════════════════════════

import copy as _copy28h

NESTED_HTF_CFG_FULL = _copy28h.copy(NESTED_HTF_CFG)
NESTED_HTF_CFG_FULL.sheet_name = "Nested_Demand_Zones_Full"

if daily_data and NESTED_HTF_CFG.enabled:
    NESTED_HTF_DF_FULL = find_htf_nested_demand_zones_full(
        ALL_PER_TF, PRICES, CFG, NESTED_HTF_CFG, daily_data=daily_data
    )
    add_nested_htf_sheet_to_workbook(CFG.output_path, NESTED_HTF_DF_FULL, NESTED_HTF_CFG_FULL)

    print(f"\n🪆 Nested Demand Zones (Full Enrichment) — {len(NESTED_HTF_DF_FULL)} pair(s) "
          f"(includes wick-touched-but-fresh, soft-flagged).")
    print(f"   '{NESTED_HTF_CFG_FULL.sheet_name}' sheet written to: {CFG.output_path}")
    if not NESTED_HTF_DF_FULL.empty:
        print(NESTED_HTF_DF_FULL[["Symbol", "Nested Demand Zone", "Base-on-Base",
                                   "Wick Touch Label", "Overlap Quality %", "Zone Symmetry %",
                                   "Combined Score", "S/R Confluence"]].head(20).to_string(index=False))
else:
    print("No data loaded, or NESTED_HTF_CFG.enabled=False — run Section 16 first / re-enable NESTED_HTF_CFG.")

# ======================= NOTEBOOK CELL 111 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28i (v5.44, additive only): Triple Nested Demand Zone Scanner.
#   6.  Triple Nested (Outer HTF contains Mid TF contains Inner/entry TF) --
#       e.g. Yearly -> Monthly -> Daily, Quarterly -> Monthly -> Weekly, etc.
#  10.  Deep Nesting: the specific Weekly-inside-Monthly-inside-Quarterly chain,
#       written to its own sheet as requested.
#
# Reused UNCHANGED from Section 28: is_fully_inside(), is_zone_unmitigated(),
# classify_nested_distance(), _nested_zone_range_str(), NestedHTFConfig,
# add_nested_htf_sheet_to_workbook(). Reused UNCHANGED from Section 5/Config:
# cfg.tf_rank (smallest -> largest ordering, e.g. ["D","W","M","Q","H","Y"]).
# Containment is STRICT at every level (same is_fully_inside() rule Section 28
# already uses -- no new tolerance introduced). Only the INNERMOST (entry) zone
# is required to be fully unmitigated (is_zone_unmitigated) -- the outer and mid
# zones only need to be 'fresh', matching the same convention Section 28 already
# uses for its 2-level main zone.
# ════════════════════════════════════════════════════════════════════════════════

OUTER_TFS_TRIPLE = ["Q", "H", "Y"]
MID_TFS_TRIPLE = ["M", "W"]
INNER_TFS_TRIPLE = ["W", "D"]


def find_triple_nested_demand_zones(all_per_tf: _NDict[str, _NDict], prices: _NDict[str, float],
                                     cfg: "Config", ncfg: "NestedHTFConfig") -> pd.DataFrame:
    """One row per (symbol, outer-zone, mid-zone, inner-zone) triple where:
      outer (Q/H/Y) fully contains mid (M/W) fully contains inner (W/D, unmitigated),
      each pairwise containment using the SAME is_fully_inside() rule as Section 28,
      and the inner (entry) zone is within ncfg.max_distance_pct of current price.
      TF ordering/validity (mid must rank below outer, inner must rank below mid)
      is read off cfg.tf_rank so it stays correct if the Config's TF list ever changes.
    """
    rank = {tf: i for i, tf in enumerate(cfg.tf_rank)}
    rows = []
    for symbol, per_tf in all_per_tf.items():
        cur_price = prices.get(symbol, float("nan"))
        if cur_price != cur_price:
            continue
        for outer_tf in OUTER_TFS_TRIPLE:
            outer_zones = [z for z in per_tf.get(outer_tf, []) if z.fresh]
            if not outer_zones:
                continue
            for mid_tf in MID_TFS_TRIPLE:
                if rank.get(mid_tf, -1) >= rank.get(outer_tf, 999):
                    continue
                mid_zones = [z for z in per_tf.get(mid_tf, []) if z.fresh]
                if not mid_zones:
                    continue
                for inner_tf in INNER_TFS_TRIPLE:
                    if rank.get(inner_tf, -1) >= rank.get(mid_tf, 999):
                        continue
                    inner_zones = [z for z in per_tf.get(inner_tf, []) if is_zone_unmitigated(z)]
                    if not inner_zones:
                        continue
                    for outer_zone in outer_zones:
                        for mid_zone in mid_zones:
                            if not is_fully_inside(mid_zone, outer_zone):
                                continue
                            for inner_zone in inner_zones:
                                if not is_fully_inside(inner_zone, mid_zone):
                                    continue
                                dist = classify_nested_distance(inner_zone, cur_price, ncfg)
                                if dist is None:
                                    continue
                                category, distance_pct = dist
                                rows.append({
                                    "Symbol":           symbol,
                                    "Current Price":    round(cur_price, ncfg.price_decimals),
                                    "Outer TF":         cfg.tf_full_names.get(outer_tf, outer_tf),
                                    "Outer Zone":       _nested_zone_range_str(outer_zone, ncfg.price_decimals),
                                    "Mid TF":           cfg.tf_full_names.get(mid_tf, mid_tf),
                                    "Mid Zone":         _nested_zone_range_str(mid_zone, ncfg.price_decimals),
                                    "Inner TF":         cfg.tf_full_names.get(inner_tf, inner_tf),
                                    "Inner Zone":       _nested_zone_range_str(inner_zone, ncfg.price_decimals),
                                    "Distance %":       distance_pct,
                                    "Category":         category,
                                    "Chain":            f"{cfg.tf_full_names.get(outer_tf, outer_tf)} \u2192 "
                                                         f"{cfg.tf_full_names.get(mid_tf, mid_tf)} \u2192 "
                                                         f"{cfg.tf_full_names.get(inner_tf, inner_tf)}",
                                })

    cols = ["Symbol", "Current Price", "Outer TF", "Outer Zone", "Mid TF", "Mid Zone",
            "Inner TF", "Inner Zone", "Distance %", "Category", "Chain"]
    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=cols)
    return df.sort_values(["Distance %", "Symbol"]).reset_index(drop=True)


def filter_deep_nested_wmq(triple_df: pd.DataFrame) -> pd.DataFrame:
    """Point 10: the specific Weekly-inside-Monthly-inside-Quarterly chain,
    filtered from the generic triple-nested output above (no separate scan --
    same rows, same rules, just this one named chain)."""
    if triple_df.empty:
        return triple_df.copy()
    mask = (triple_df["Outer TF"] == "Quarterly") & (triple_df["Mid TF"] == "Monthly") \
           & (triple_df["Inner TF"] == "Weekly")
    return triple_df[mask].reset_index(drop=True)


print("Section 28i loaded: find_triple_nested_demand_zones(), filter_deep_nested_wmq().")

# ======================= NOTEBOOK CELL 113 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28j: Run the triple-nested scan and write both new sheets. Reuses
# NESTED_HTF_CFG (for max_distance_pct/nearby/approaching thresholds -- same
# 3-tier distance rule Section 28 already uses) and add_nested_htf_sheet_to_workbook()
# UNCHANGED, just with different sheet names.
# ════════════════════════════════════════════════════════════════════════════════

NESTED_HTF_CFG_TRIPLE = _copy28h.copy(NESTED_HTF_CFG)
NESTED_HTF_CFG_TRIPLE.sheet_name = "Triple_Nested_Demand_Zones"

NESTED_HTF_CFG_WMQ = _copy28h.copy(NESTED_HTF_CFG)
NESTED_HTF_CFG_WMQ.sheet_name = "Deep_Nested_WMQ"

if daily_data and NESTED_HTF_CFG.enabled:
    TRIPLE_NESTED_DF = find_triple_nested_demand_zones(ALL_PER_TF, PRICES, CFG, NESTED_HTF_CFG)
    add_nested_htf_sheet_to_workbook(CFG.output_path, TRIPLE_NESTED_DF, NESTED_HTF_CFG_TRIPLE)

    DEEP_NESTED_WMQ_DF = filter_deep_nested_wmq(TRIPLE_NESTED_DF)
    add_nested_htf_sheet_to_workbook(CFG.output_path, DEEP_NESTED_WMQ_DF, NESTED_HTF_CFG_WMQ)

    print(f"\n🪆🪆 Triple Nested Demand Zones — {len(TRIPLE_NESTED_DF)} triple(s) found "
          f"across Q/H/Y \u2192 M/W \u2192 W/D.")
    print(f"   '{NESTED_HTF_CFG_TRIPLE.sheet_name}' sheet written to: {CFG.output_path}")
    print(f"   '{NESTED_HTF_CFG_WMQ.sheet_name}' sheet written ({len(DEEP_NESTED_WMQ_DF)} row(s) "
          f"-- Weekly-inside-Monthly-inside-Quarterly only).")
    if not TRIPLE_NESTED_DF.empty:
        print(TRIPLE_NESTED_DF[["Symbol", "Chain", "Inner Zone", "Distance %", "Category"]]
              .head(20).to_string(index=False))
else:
    print("No data loaded, or NESTED_HTF_CFG.enabled=False — run Section 16 first / re-enable NESTED_HTF_CFG.")

# ======================= NOTEBOOK CELL 115 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28k (v5.44, additive only): Sector-Level Nested Zone Heatmap.
#  12. If 5+ stocks in the same sector all show nested zones -> sector rotation signal.
#
# HONEST LIMITATION: the scanner's stock list (Section 3) is ticker-only -- no
# sector column anywhere in the existing pipeline. There is no existing
# sector-mapping function to reuse (unlike items 1-11 above), so this section adds
# ONE new piece of infrastructure: a per-ticker sector lookup via yfinance's
# Ticker.info, disk-cached the same way fetch_daily_data() (Section 4) already
# caches OHLC -- same pattern (cfg.cache_dir, pickle, skip-if-cached), but a
# SEPARATE cache file so Section 4's own cache is untouched.
# This does one network call per NEW ticker (not cached yet) and is opt-in
# (SECTOR_HEATMAP_ENABLED, default False) since it can be slow for large stock
# lists and depends on yfinance's sector field being populated for NSE tickers.
# ════════════════════════════════════════════════════════════════════════════════

import pickle as _pickle28k
import os as _os28k

SECTOR_HEATMAP_ENABLED = False          # flip to True to run Section 28l
SECTOR_ROTATION_MIN_STOCKS = 5          # point 12: "5+ stocks" threshold, as specified


def _sector_cache_path(cfg: "Config") -> str:
    _os28k.makedirs(cfg.cache_dir, exist_ok=True)
    return _os28k.path.join(cfg.cache_dir, "sector_map_cache.pkl")


def fetch_sector_map(tickers, cfg: "Config", force_refetch: bool = False) -> _NDict[str, str]:
    """symbol -> sector, via yfinance Ticker.info, disk-cached. Falls back to
    'Unknown' per-ticker on any fetch error (delisted symbol, missing field,
    throttling, etc.) rather than failing the whole scan."""
    path = _sector_cache_path(cfg)
    cached: _NDict[str, str] = {}
    if not force_refetch and _os28k.path.exists(path):
        try:
            with open(path, "rb") as f:
                cached = _pickle28k.load(f)
        except Exception:
            cached = {}

    pending = [t for t in tickers if force_refetch or t not in cached]
    for t in pending:
        try:
            info = yf.Ticker(t).info
            cached[t] = info.get("sector") or "Unknown"
        except Exception:
            cached[t] = "Unknown"

    try:
        with open(path, "wb") as f:
            _pickle28k.dump(cached, f)
    except Exception as e:
        logger.warning(f"Failed to write sector cache: {e}")

    return {t: cached.get(t, "Unknown") for t in tickers}


def build_sector_nested_heatmap(nested_df: pd.DataFrame, sector_map: _NDict[str, str]) -> pd.DataFrame:
    """Groups an already-computed nested-zone DataFrame (any of the 'Symbol'-column
    sheets above) by sector and flags sectors with >= SECTOR_ROTATION_MIN_STOCKS
    unique stocks showing nested zones as a possible rotation signal."""
    cols = ["Sector", "Unique Stocks With Nested Zones", "Total Nested Pairs",
            "Stocks", "Sector Rotation Signal"]
    if nested_df.empty or "Symbol" not in nested_df.columns:
        return pd.DataFrame(columns=cols)

    df = nested_df.copy()
    df["Sector"] = df["Symbol"].map(lambda s: sector_map.get(s, "Unknown"))

    rows = []
    for sector, g in df.groupby("Sector"):
        stocks = sorted(g["Symbol"].unique().tolist())
        rows.append({
            "Sector":                            sector,
            "Unique Stocks With Nested Zones":    len(stocks),
            "Total Nested Pairs":                 len(g),
            "Stocks":                             ", ".join(stocks),
            "Sector Rotation Signal":             "Yes" if len(stocks) >= SECTOR_ROTATION_MIN_STOCKS else "No",
        })
    return pd.DataFrame(rows, columns=cols).sort_values(
        "Unique Stocks With Nested Zones", ascending=False).reset_index(drop=True)


print("Section 28k loaded: fetch_sector_map(), build_sector_nested_heatmap(). "
      "Set SECTOR_HEATMAP_ENABLED = True before running Section 28l.")

# ======================= NOTEBOOK CELL 117 =======================
# ════════════════════════════════════════════════════════════════════════════════
# Section 28l: Run the sector heatmap, opt-in only (SECTOR_HEATMAP_ENABLED, set in
# Section 28k). Only fetches sector info for symbols that actually have a nested
# zone (from Section 28g's Full sheet — the broadest of the nested outputs, falls
# back to Section 28e's strict sheet if Full wasn't run), to minimize network calls.
# ════════════════════════════════════════════════════════════════════════════════

NESTED_HTF_CFG_SECTOR = _copy28h.copy(NESTED_HTF_CFG)
NESTED_HTF_CFG_SECTOR.sheet_name = "Sector_Nested_Heatmap"

if not SECTOR_HEATMAP_ENABLED:
    print("Sector heatmap skipped (SECTOR_HEATMAP_ENABLED = False). Set it to True in "
          "Section 28k and re-run this cell to include it.")
elif daily_data and NESTED_HTF_CFG.enabled:
    _source_df = NESTED_HTF_DF_FULL if "NESTED_HTF_DF_FULL" in dir() and not NESTED_HTF_DF_FULL.empty \
        else NESTED_HTF_DF
    _symbols = sorted(_source_df["Symbol"].unique().tolist()) if not _source_df.empty else []

    if not _symbols:
        SECTOR_HEATMAP_DF = pd.DataFrame(columns=["Sector", "Unique Stocks With Nested Zones",
                                                   "Total Nested Pairs", "Stocks", "Sector Rotation Signal"])
        print("No nested-zone symbols to map to sectors.")
    else:
        SECTOR_MAP = fetch_sector_map(_symbols, CFG)
        SECTOR_HEATMAP_DF = build_sector_nested_heatmap(_source_df, SECTOR_MAP)
        add_nested_htf_sheet_to_workbook(CFG.output_path, SECTOR_HEATMAP_DF, NESTED_HTF_CFG_SECTOR)

        print(f"\n🗺️ Sector Nested Zone Heatmap — {len(SECTOR_HEATMAP_DF)} sector(s), "
              f"{len(_symbols)} unique stock(s) looked up.")
        print(f"   '{NESTED_HTF_CFG_SECTOR.sheet_name}' sheet written to: {CFG.output_path}")
        print(SECTOR_HEATMAP_DF[["Sector", "Unique Stocks With Nested Zones",
                                  "Sector Rotation Signal"]].to_string(index=False))
else:
    print("No data loaded, or NESTED_HTF_CFG.enabled=False — run Section 16 first / re-enable NESTED_HTF_CFG.")

# ======================= NOTEBOOK CELL 121 =======================
# ═══════════════════════════════════════════════════════════════════════════════
# Section 29 (v5.60): Nested A++ / A+++ engine + BEST_OF_BEST ranking
# NO hourly timeframe anywhere (D>1H / 75m is intentionally NOT implemented).
# Reuses ALL_PER_TF / PRICES from Section 16 (zones already carry erc_grade / htf_base_ok from 13i).
# ═══════════════════════════════════════════════════════════════════════════════
import datetime as _dt

_TF_LETTER = {"D": "D", "W": "W", "M": "M", "Q": "Q", "H": "H", "Y": "Y"}
_TF_WEIGHT = {"Y": 0, "H": 1, "Q": 2, "M": 3, "W": 4, "D": 5}   # smaller = higher timeframe = better
_BAND_ORDER = {"NEAR": 0, "APPROACHING": 1, "WATCH": 2}

# setup priority (smaller = better).  Re-nested gets +0.5 (ranked right below its fresh twin).
PRIO_TRIPLE, PRIO_HTF_D, PRIO_HTF_W, PRIO_W_D, PRIO_A_PLUS, PRIO_A_SINGLE = 1, 2, 3, 4, 5, 6
PRIO_A_GAP = 5.5     # v5.62: Gap-Up ERC ranks right below A+ and above single-ERC
_PAIR_GRADE = {
    PRIO_TRIPLE: "A+++ (Sniper)",
    PRIO_HTF_D:  "A++ (Ultra)",
    PRIO_HTF_W:  "A++ (Positional)",
    PRIO_W_D:    "A++ (Swing)",
    PRIO_A_PLUS: "A+ (Non-nested)",
    PRIO_A_GAP: "A (Gap-Up ERC)",
    PRIO_A_SINGLE: "A (Single Explosive ERC)",
}


def v560_distance_pct(zone, price: float) -> float:
    """% the current price is ABOVE the zone's proximal line (entry line)."""
    if not price or price != price or zone.proximal <= 0:
        return float("nan")
    return (price - zone.proximal) / zone.proximal * 100.0


def v560_band(dist_pct: float, cfg) -> Optional[str]:
    """NEAR 0-2% / APPROACHING 2-5% / WATCH 5-8%.  None if outside 0..8%."""
    if dist_pct != dist_pct or dist_pct < cfg.near_min_pct:
        return None
    if dist_pct <= cfg.band_near_max_pct:
        return "NEAR"
    if dist_pct <= cfg.band_approaching_max_pct:
        return "APPROACHING"
    if dist_pct <= cfg.v560_max_distance_pct:
        return "WATCH"
    return None


def zone_overlap_frac(inner, outer) -> float:
    ilo, ihi = min(inner.proximal, inner.distal), max(inner.proximal, inner.distal)
    olo, ohi = min(outer.proximal, outer.distal), max(outer.proximal, outer.distal)
    height = ihi - ilo
    if height <= 0:
        return 0.0
    return max(0.0, min(ihi, ohi) - max(ilo, olo)) / height


def is_nested_inside(inner, outer, cfg) -> bool:
    """LTF zone fully inside the HTF zone, OR >= cfg.nested_min_overlap_pct of the LTF zone overlaps it."""
    f = zone_overlap_frac(inner, outer)
    return f >= 0.999999 or f >= cfg.nested_min_overlap_pct / 100.0


def _touch_episodes(zone, df) -> Tuple[int, bool]:
    """(# separate body-touch episodes since breakout, is the LAST bar currently touching the zone)."""
    after = df[df.index > zone.breakout_date]
    if after.empty:
        return 0, False
    body_hi = after[["Open", "Close"]].max(axis=1).to_numpy()
    body_lo = after[["Open", "Close"]].min(axis=1).to_numpy()
    t = (body_hi >= zone.distal) & (body_lo <= zone.proximal)
    episodes = int(t[0]) + int(((~t[:-1]) & t[1:]).sum()) if len(t) else 0
    return episodes, bool(t[-1])


def find_retested_htf_zones(symbol, multi_tf, price, cfg) -> Dict[str, list]:
    """'Re-nested' support: HTF zones that were body-tested EXACTLY ONCE, are not being touched right now,
    still sit within 0-8% of price and qualify as an HTF base (A+ or 1 strong ERC).
    The normal pipeline drops tested zones (only_fresh_zones), so they are re-detected here."""
    res: Dict[str, list] = {}
    for tf in cfg.nested_htf_tfs:
        df = multi_tf.get(tf)
        if df is None or df.empty or len(df) < 4:
            continue
        scan = df.iloc[:-1] if len(df) > 1 else df
        zs = apply_width_filter(detect_zones(scan, symbol, tf, cfg), cfg)
        keep = []
        for z in zs:
            if evaluate_freshness(z, df, cfg):
                continue                                  # still fresh -> handled by the normal path
            episodes, touching_now = _touch_episodes(z, df)
            if episodes != 1 or touching_now:
                continue
            if v560_band(v560_distance_pct(z, price), cfg) is None:
                continue
            apply_erc_grading([z], df, cfg)
            if z.htf_base_ok:
                z.fresh = False
                z.is_renested = True
                keep.append(z)
        if keep:
            res[tf] = keep
    return res


def _zone_range(z) -> str:
    lo, hi = min(z.proximal, z.distal), max(z.proximal, z.distal)
    return f"{lo:.2f}-{hi:.2f}"


def _sl_pct(z) -> float:
    return (z.proximal - z.distal) / z.proximal * 100.0 if z.proximal > 0 else float("nan")


def _row(symbol, price, prio, pair, htf_tf, htf_z, ltf_tf, ltf_z, cfg, renested=False, mid_z=None):
    dist = v560_distance_pct(ltf_z, price)
    ep = getattr(ltf_z, "erc_profile", {}) or {}
    grade = _PAIR_GRADE[prio]
    if renested:
        grade = "Re-nested " + grade
    return {
        "Stock Name": symbol,
        "Current Price": round(price, 2),
        "Nested_Pair": pair,
        "Setup Grade": grade,
        "Distance Band": v560_band(dist, cfg) or "",
        "Entry Distance %": round(dist, 2),
        "HTF": cfg.tf_full_names.get(htf_tf, htf_tf) if htf_z is not None else "-",
        "HTF Zone": _zone_range(htf_z) if htf_z is not None else "-",
        "HTF Distance %": round(v560_distance_pct(htf_z, price), 2) if htf_z is not None else "",
        "Mid TF Zone (Weekly)": _zone_range(mid_z) if mid_z is not None else "-",
        "Entry TF": cfg.tf_full_names.get(ltf_tf, ltf_tf),
        "Entry Zone (Bottom-Top)": _zone_range(ltf_z),
        "Entry (Proximal)": round(ltf_z.proximal, 2),
        "SL (Distal)": round(ltf_z.distal, 2),
        "SL Size %": round(_sl_pct(ltf_z), 2),
        "ERC Count": int(ep.get("count", 0)),
        "ERC Leg-Out Strength %": round(float(ep.get("leg_pct", 0.0)), 2),
        "Structure Break": "Yes" if ep.get("structure_break") else "No",
        "Gap-Up %": round(float(ep.get("gap_pct", 0.0)), 2) if ep.get("gap_up") else "",
        "Gap Type": ep.get("gap_type", "-"),
        "Gap Unfilled": ("Yes" if ep.get("gap_unfilled") else "No") if ep.get("gap_up") else "",
        "Re-nested": "Yes" if renested else "No",
        "Strength Score": getattr(ltf_z, "score", 0.0),
        "_prio": prio + (0.5 if renested else 0.0),
        "_band": _BAND_ORDER.get(v560_band(dist, cfg) or "", 9),
        "_tfw": _TF_WEIGHT.get(htf_tf if htf_z is not None else ltf_tf, 9),
    }


def _in_range(z, price, cfg) -> bool:
    return v560_band(v560_distance_pct(z, price), cfg) is not None


def find_v560_nested(all_per_tf, prices, cfg, multi_tf_data=None) -> pd.DataFrame:
    """All nested setups: Triple (HTF>W>D = A+++), HTF>D (A++ Ultra), HTF>W (A++ Positional), W>D (A++ Swing).
    Rules: LTF zone = A+ (2 ERC + structure break); HTF zone = A+ OR 1 strong ERC (relaxed);
    LTF inside HTF (fully, or >=50% overlap); BOTH zones within 0-8% of price; both Fresh
    (Re-nested: HTF tested exactly once, LTF fresh)."""
    rows = []
    for symbol, per_tf in all_per_tf.items():
        price = prices.get(symbol, float("nan"))
        if price != price:
            continue
        ltf = {tf: [z for z in per_tf.get(tf, [])
                    if z.fresh and getattr(z, "erc_grade", "") in (GRADE_A_PLUS, GRADE_A_GAP) and _in_range(z, price, cfg)]
               for tf in ("D", "W")}
        htf = {tf: [z for z in per_tf.get(tf, [])
                    if z.fresh and getattr(z, "htf_base_ok", False) and _in_range(z, price, cfg)]
               for tf in cfg.nested_htf_tfs}
        weekly_base = [z for z in per_tf.get("W", [])
                       if z.fresh and getattr(z, "htf_base_ok", False) and _in_range(z, price, cfg)]
        if cfg.nested_allow_renested and multi_tf_data and symbol in multi_tf_data:
            for tf, zs in find_retested_htf_zones(symbol, multi_tf_data[symbol], price, cfg).items():
                htf.setdefault(tf, []).extend(zs)

        for htf_tf, hzs in htf.items():
            for hz in hzs:
                ren = bool(getattr(hz, "is_renested", False))
                L = _TF_LETTER[htf_tf]
                w_in = [w for w in ltf["W"] if is_nested_inside(w, hz, cfg)]
                d_in = [d for d in ltf["D"] if is_nested_inside(d, hz, cfg)]
                for w in w_in:
                    rows.append(_row(symbol, price, PRIO_HTF_W, f"{L} > W", htf_tf, hz, "W", w, cfg, ren))
                for d in d_in:
                    rows.append(_row(symbol, price, PRIO_HTF_D, f"{L} > D", htf_tf, hz, "D", d, cfg, ren))
                for w in w_in:                                   # triple: HTF > W > D
                    for d in d_in:
                        if is_nested_inside(d, w, cfg):
                            rows.append(_row(symbol, price, PRIO_TRIPLE, f"{L} > W > D", htf_tf, hz,
                                             "D", d, cfg, ren, mid_z=w))
        for w in weekly_base:                                    # W > D (weekly zone is the HTF leg)
            for d in ltf["D"]:
                if is_nested_inside(d, w, cfg):
                    rows.append(_row(symbol, price, PRIO_W_D, "W > D", "W", w, "D", d, cfg, False))

    df = pd.DataFrame(rows)
    if df.empty:
        return df
    return _sort_setups(df)


def _sort_setups(df: pd.DataFrame) -> pd.DataFrame:
    """Nested pair priority -> distance band -> higher TF first -> smaller SL% -> stronger leg-out."""
    return (df.sort_values(["_prio", "_band", "_tfw", "SL Size %", "ERC Leg-Out Strength %"],
                           ascending=[True, True, True, True, False], kind="mergesort")
              .reset_index(drop=True))


def collect_graded_zone_rows(all_per_tf, prices, cfg) -> pd.DataFrame:
    """Every fresh A+ / single-explosive zone within 0-8%, nested or not (feeds A_Grade_Zones + BEST_OF_BEST)."""
    rows = []
    for symbol, per_tf in all_per_tf.items():
        price = prices.get(symbol, float("nan"))
        if price != price:
            continue
        for tf, zs in per_tf.items():
            for z in zs:
                g = getattr(z, "erc_grade", "")
                if not z.fresh or g not in (GRADE_A_PLUS, GRADE_A_GAP, GRADE_A_SINGLE):
                    continue
                dist = v560_distance_pct(z, price)
                if v560_band(dist, cfg) is None or dist > cfg.bestofbest_nonnested_max_pct:
                    continue
                prio = PRIO_A_PLUS if g == GRADE_A_PLUS else (PRIO_A_GAP if g == GRADE_A_GAP else PRIO_A_SINGLE)
                r = _row(symbol, price, prio, "-", tf, None, tf, z, cfg)
                r["Entry TF"] = cfg.tf_full_names.get(tf, tf)
                rows.append(r)
    df = pd.DataFrame(rows)
    return _sort_setups(df) if not df.empty else df


def build_best_of_best(nested_df: pd.DataFrame, graded_df: pd.DataFrame, cfg) -> pd.DataFrame:
    """One best setup per stock, ranked:  Nested pair (Triple > M>D > M>W > W>D > non-nested A+ > single ERC)
    -> NEAR > APPROACHING > WATCH -> higher TF -> smaller SL% -> bigger ERC leg-out.  Top cfg.best_of_best_top_n."""
    parts = [d for d in (nested_df, graded_df) if d is not None and not d.empty]
    if not parts:
        return pd.DataFrame()
    allc = _sort_setups(pd.concat(parts, ignore_index=True))
    best = allc.drop_duplicates(subset=["Stock Name"], keep="first")
    best = best.head(cfg.best_of_best_top_n).reset_index(drop=True)
    best.insert(0, "Rank", range(1, len(best) + 1))
    return best


def _public_cols(df: pd.DataFrame) -> pd.DataFrame:
    return df[[c for c in df.columns if not c.startswith("_")]]


V560_BAND_FILL = {"NEAR": "FF92D050", "APPROACHING": "FFFFFF00", "WATCH": "FFFF7700"}
V560_GRADE_FONT_COLOR = {"A+++": "FF7030A0", "A++": "FF0070C0"}


def _write_df_sheet(wb, name: str, df: pd.DataFrame, index: Optional[int] = None):
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(title=name, index=index)
    if df is None or df.empty:
        ws.cell(row=1, column=1, value="(no setups matched the v5.60 rules today)")
        return ws
    pub = _public_cols(df)
    for ci, col in enumerate(pub.columns, start=1):
        cell = ws.cell(row=1, column=ci, value=col)
        cell.fill = PatternFill("solid", fgColor="FF1F4E79")
        cell.font = Font(color="FFFFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    for ri, (_, row) in enumerate(pub.iterrows(), start=2):
        for ci, v in enumerate(row, start=1):
            if isinstance(v, (np.integer,)): v = int(v)
            elif isinstance(v, (np.floating,)): v = None if v != v else float(v)
            ws.cell(row=ri, column=ci, value=v)
    cols = list(pub.columns)
    if "Distance Band" in cols:
        bc = cols.index("Distance Band") + 1
        for r in range(2, len(pub) + 2):
            fill = V560_BAND_FILL.get(str(ws.cell(row=r, column=bc).value or ""))
            if fill:
                for c in range(1, len(cols) + 1):
                    ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=fill)
    if "Setup Grade" in cols:
        gc = cols.index("Setup Grade") + 1
        for r in range(2, len(pub) + 2):
            v = str(ws.cell(row=r, column=gc).value or "")
            for key, colr in V560_GRADE_FONT_COLOR.items():
                if v.replace("Re-nested ", "").startswith(key):
                    ws.cell(row=r, column=gc).font = Font(bold=True, color=colr)
                    break
    for col_cells in ws.columns:
        width = max((len(str(c.value or "")) for c in col_cells), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(width + 3, 34)
    ws.freeze_panes = "C2"
    return ws


def add_scan_info_sheet(wb, cfg, data_check=None, name: str = "Scan_Info"):
    """Run stamp in IST + data freshness, so a stale price / wrong date is visible at a glance."""
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(title=name)
    now = market_now()
    last_dates = None
    if data_check is not None and getattr(data_check, "empty", True) is False:
        d = pd.to_datetime(data_check["Last Bar Date"])
        last_dates = (d.min(), d.max())
    info = [
        ("Scan run (IST)", now.strftime("%d-%b-%Y %H:%M")),
        ("Market status now", market_status_line(now)),
        ("Newest CMP bar date", last_dates[1].strftime("%d-%b-%Y") if last_dates else "n/a"),
        ("Oldest CMP bar date", last_dates[0].strftime("%d-%b-%Y") if last_dates else "n/a"),
        ("Output file (absolute path)", os.path.abspath(cfg.output_path)),
        ("Cache folder", os.path.abspath(cfg.cache_dir)),
        ("Scanner version", "v5.60"),
        ("Timeframes scanned", ", ".join(cfg.tf_full_names[t] for t in cfg.timeframes) + "  (no hourly)"),
        ("ERC rule", f"body>={cfg.erc_body_pct:.0f}%, size>={cfg.erc_size_mult}x prior {cfg.erc_avg_lookback} candles, "
                     f"min {cfg.erc_min_consecutive} consecutive + structure break"),
        ("Distance filter", f"{cfg.near_min_pct:.0f}%-{cfg.v560_max_distance_pct:.0f}% above zone top"),
    ]
    for r, (k, v) in enumerate(info, start=1):
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        ws.cell(row=r, column=2, value=v)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 90
    return ws


def add_v560_sheets_to_workbook(output_path, best_df, nested_df, graded_df, cfg, data_check=None):
    from openpyxl import load_workbook
    wb = load_workbook(output_path)
    _write_df_sheet(wb, "BEST_OF_BEST", best_df, index=0)
    _write_df_sheet(wb, "Nested_Ranked", nested_df, index=1)
    _write_df_sheet(wb, "A_Grade_Zones", graded_df, index=2)
    add_scan_info_sheet(wb, cfg, data_check)
    wb.save(output_path)


print("Section 29 loaded: find_v560_nested(), collect_graded_zone_rows(), build_best_of_best(), add_v560_sheets_to_workbook().")


# ======================= NOTEBOOK CELL 123 =======================
# ═══════════════════════════════════════════════════════════════════════════════
# Section 29b (v5.60): Run nested + BEST_OF_BEST and write the sheets
# ═══════════════════════════════════════════════════════════════════════════════
if daily_data and 'ALL_PER_TF' in globals():
    V560_NESTED  = find_v560_nested(ALL_PER_TF, PRICES, CFG, multi_tf_data)
    V560_GRADED  = collect_graded_zone_rows(ALL_PER_TF, PRICES, CFG)
    V560_BEST    = build_best_of_best(V560_NESTED, V560_GRADED, CFG)
    add_v560_sheets_to_workbook(CFG.output_path, V560_BEST, V560_NESTED, V560_GRADED, CFG,
                                globals().get("DATA_CHECK"))

    n_nested = 0 if V560_NESTED is None or V560_NESTED.empty else V560_NESTED["Stock Name"].nunique()
    n_graded = 0 if V560_GRADED is None or V560_GRADED.empty else V560_GRADED["Stock Name"].nunique()
    print(f"\n🏆 v5.60 — BEST_OF_BEST: {len(V560_BEST)} stock(s) | Nested stocks: {n_nested} | "
          f"A+/A graded stocks (0-8%): {n_graded}")
    print(f"   Sheets 'BEST_OF_BEST', 'Nested_Ranked', 'A_Grade_Zones', 'Scan_Info' written to:\n   {os.path.abspath(CFG.output_path)}")
    if not V560_BEST.empty:
        show = ["Rank", "Stock Name", "Current Price", "Nested_Pair", "Setup Grade", "Distance Band",
                "Entry Distance %", "SL Size %", "ERC Leg-Out Strength %"]
        print(V560_BEST[show].to_string(index=False))
    total_candidates = n_nested + n_graded
    if total_candidates > CFG.erc_tighten_hint_count:
        print(f"\n💡 {total_candidates} candidate stocks > {CFG.erc_tighten_hint_count}: ab CFG.erc_body_pct = 65 "
              f"karke dobara run karein (sirf tab -- warna 60% / 1.5x hi sweet-spot hai).")
else:
    print("No data / pipeline output — run Section 16 first.")


# ======================= NOTEBOOK CELL 129 =======================
# ═══════════════════════════════════════════════════════════════════════════════
# Section 30 (v5.63, ADDITIVE ONLY): ZONE-HUNTER-STYLE STATUS ENGINE
#   Lifecycle status for every zone : NEW ZONE | APPROACHING | IN ZONE | REACTION | BREACH
#   Card tags                        : Zone Position (VLIZ/Low/Mid/High), Bias, Momentum
#                                      (Selling Exhausted / Balanced), EMA confluence
#   Extra views                      : Aligned Hub (multi-TF confluence), Dashboard (counts)
#   Optional                         : Index-membership chips, F&O tag, intraday 15m/75m/125m
#
# NOTE: existing sections are NOT modified. v5.62 pipeline drops every zone whose price is
# already inside it (near_min_pct=0) or was touched/breached (only_fresh_zones). This section
# re-reads the SAME detected zones (detect_zones + width filter, NO freshness drop) and
# classifies where price stands relative to each one.
# Definitions below are OUR OWN (inferred from screenshots) -- not Zone Hunter's source code.
# ═══════════════════════════════════════════════════════════════════════════════
import copy as _zh_copy

ZH = {
    # APPROACHING: untouched zone, CMP above proximal by <= this % (per TF)
    "approaching_pct_by_tf":    {"D": 5.0, "W": 8.0, "M": 10.0, "Q": 12.0, "H": 15.0, "Y": 20.0,
                                 "I15": 1.5, "I75": 2.5, "I125": 3.0},
    # NEW ZONE: leg-out confirmed within the last N closed bars of that TF
    "new_zone_bars_by_tf":      {"D": 5, "W": 2, "M": 1, "Q": 1, "H": 1, "Y": 1, "I15": 8, "I75": 4, "I125": 3},
    # REACTION: last touch was within N bars AND price bounced >= X% above proximal
    "reaction_window_bars_by_tf": {"D": 5, "W": 2, "M": 2, "Q": 1, "H": 1, "Y": 1, "I15": 8, "I75": 4, "I125": 3},
    "reaction_bounce_pct_by_tf":  {"D": 3.0, "W": 5.0, "M": 8.0, "Q": 10.0, "H": 12.0, "Y": 15.0,
                                   "I15": 0.6, "I75": 1.0, "I125": 1.2},
    # BREACH: a candle CLOSED below distal within the last N bars (older breaches = dead zone, ignored)
    "breach_window_bars_by_tf":   {"D": 5, "W": 2, "M": 2, "Q": 1, "H": 1, "Y": 1, "I15": 8, "I75": 4, "I125": 3},
    # Zone Position (0 = distal, 1 = proximal) -> tag
    "vliz_max": 0.20, "low_max": 0.40, "mid_max": 0.70,       # above mid_max = "High in Zone"
    # EMA confluence: an EMA of this TF lying inside the zone (+/- tol %)
    "ema_periods": (20, 50, 100, 200), "ema_tol_pct": 0.5,
    "bias_ema_fast": 20, "bias_ema_slow": 50,
    "rsi_exhaust_low": 40.0, "rsi_exhaust_high": 60.0,
    "max_zones_per_symbol_tf_status": 1,
    # priority when one zone carries several flags
    "status_priority": ["BREACH", "IN ZONE", "REACTION", "APPROACHING", "NEW ZONE"],
    "tfs": ["D", "W", "M", "Q", "H", "Y"],
    # Aligned Hub
    "hub_anchor_tf": "D", "hub_min_tfs": 2, "hub_status_ok": ("IN ZONE", "APPROACHING", "REACTION"),
    "hub_zone_gap_pct": 3.0,        # two TFs' zones are 'aligned' if they overlap or lie within this % of each other
    # Optional extras (network) -- all OFF by default
    "enable_index_tags": False, "enable_fno_tag": False, "enable_intraday": False,
    "index_map_excel": "",          # optional offline file: columns Symbol, Indices ("NIFTY 50, NIFTY BANK")
    "fno_list_excel": "",           # optional offline file: column Symbol
}

TF_SORT = {"I15": 0, "I75": 1, "I125": 2, "D": 3, "W": 4, "M": 5, "Q": 6, "H": 7, "Y": 8}
TF_LABEL = {"I15": "15 MIN", "I75": "75 MIN", "I125": "125 MIN", "D": "DAILY", "W": "WEEKLY",
            "M": "MONTHLY", "Q": "QUARTERLY", "H": "HALF YEARLY", "Y": "YEARLY"}


# ── indicators ────────────────────────────────────────────────────────────────
def _zh_ema(close: pd.Series, n: int) -> float:
    if len(close) < max(5, n // 2):
        return float("nan")
    return float(close.ewm(span=n, adjust=False).mean().iloc[-1])


def _zh_rsi(close: pd.Series, n: int = 14) -> float:
    if len(close) < n + 2:
        return float("nan")
    d = close.diff()
    up = d.clip(lower=0).ewm(alpha=1 / n, adjust=False).mean()
    dn = (-d.clip(upper=0)).ewm(alpha=1 / n, adjust=False).mean()
    rs = up.iloc[-1] / dn.iloc[-1] if dn.iloc[-1] > 0 else float("inf")
    return float(100 - 100 / (1 + rs))


# ── card tags ─────────────────────────────────────────────────────────────────
def zh_position_tag(cmp_: float, proximal: float, distal: float, zh=ZH) -> Tuple[str, float]:
    """Where is price INSIDE the zone? 0 = at distal (zone bottom), 1 = at proximal (top)."""
    rng = proximal - distal
    if rng <= 0 or np.isnan(cmp_):
        return "", float("nan")
    pos = (cmp_ - distal) / rng
    if pos < 0.0:
        return "Below Zone (Breached)", round(pos, 3)
    if pos > 1.0:
        return "Above Zone", round(pos, 3)
    if pos <= zh["vliz_max"]:
        return "VLIZ (Very Low in Zone)", round(pos, 3)
    if pos <= zh["low_max"]:
        return "Low in Zone", round(pos, 3)
    if pos <= zh["mid_max"]:
        return "Mid in Zone", round(pos, 3)
    return "High in Zone", round(pos, 3)


def zh_bias_tag(df: pd.DataFrame, zh=ZH) -> str:
    """BULLISH / BEARISH / NEUTRAL from this TF's own close vs EMA20/EMA50."""
    c = df["Close"].dropna()
    f, s = _zh_ema(c, zh["bias_ema_fast"]), _zh_ema(c, zh["bias_ema_slow"])
    if np.isnan(f) or np.isnan(s):
        return "NEUTRAL"
    last = float(c.iloc[-1])
    if last > s and f > s:
        return "BULLISH"
    if last < s and f < s:
        return "BEARISH"
    return "NEUTRAL"


def zh_momentum_tag(df: pd.DataFrame, zh=ZH) -> str:
    """'Selling Exhausted' = weak RSI + shrinking ranges OR a rejection (hammer) candle.
       'Buying Exhausted'  = mirror. Else 'Balanced'. (Our proxy -- label text copied, logic is ours.)"""
    if len(df) < 20:
        return "Balanced"
    c, h, l, o = df["Close"], df["High"], df["Low"], df["Open"]
    rsi = _zh_rsi(c)
    rng = (h - l).replace(0, np.nan)
    shrink = bool(rng.iloc[-3:].mean() <= 0.8 * rng.iloc[-13:-3].mean()) if len(rng) >= 14 else False
    last_rng = float(h.iloc[-1] - l.iloc[-1])
    if last_rng > 0:
        lower_wick = (min(o.iloc[-1], c.iloc[-1]) - l.iloc[-1]) / last_rng
        upper_wick = (h.iloc[-1] - max(o.iloc[-1], c.iloc[-1])) / last_rng
    else:
        lower_wick = upper_wick = 0.0
    if not np.isnan(rsi):
        if rsi <= zh["rsi_exhaust_low"] and (shrink or lower_wick >= 0.5):
            return "Selling Exhausted"
        if rsi >= zh["rsi_exhaust_high"] and (shrink or upper_wick >= 0.5):
            return "Buying Exhausted"
    return "Balanced"


def zh_ema_confluence(df: pd.DataFrame, proximal: float, distal: float, zh=ZH) -> str:
    """Which EMAs (of this TF) pass through the zone? e.g. 'EMA50, EMA200'. '' if none."""
    c = df["Close"].dropna()
    tol = zh["ema_tol_pct"] / 100.0
    lo, hi = distal * (1 - tol), proximal * (1 + tol)
    hits = []
    for n in zh["ema_periods"]:
        e = _zh_ema(c, n)
        if not np.isnan(e) and lo <= e <= hi:
            hits.append(f"EMA{n}")
    return ", ".join(hits)


# ── the lifecycle classifier ─────────────────────────────────────────────────
def zh_classify_zone(z, df: pd.DataFrame, zh=ZH) -> Optional[dict]:
    """Returns dict(flags=[...], status=primary, touch_count, ...) or None if the zone is dead/irrelevant.
       df = FULL tf data (latest bar included, like freshness/total-rally in the main pipeline)."""
    tf = z.timeframe
    ph, dl = float(z.proximal), float(z.distal)
    if ph <= 0 or dl <= 0 or ph <= dl or df is None or df.empty:
        return None
    pos_after = np.where(df.index > z.breakout_date)[0]
    n_bars_since = len(pos_after)               # closed+current bars after the leg-out bar
    if n_bars_since == 0:
        return None
    a = df.iloc[pos_after]
    H, L, C = a["High"].to_numpy(float), a["Low"].to_numpy(float), a["Close"].to_numpy(float)
    last = len(a) - 1
    cmp_ = float(C[last])

    flags = []
    # ---- BREACH: first close below distal --------------------------------------------------
    below = np.where(C < dl)[0]
    breach_i = int(below[0]) if below.size else None
    if breach_i is not None:
        if (last - breach_i) < zh["breach_window_bars_by_tf"].get(tf, 3):
            flags.append("BREACH")
        else:
            return None                         # old breach = dead zone
        touch_count = 1
        touched_before = True
    else:
        tol = ph * 1e-6
        inside = (L <= ph + tol) & (H >= dl - tol)   # wick-based "price is/was in the zone" (tiny float tolerance)
        touch_idx = np.where(inside)[0]
        touched_before = touch_idx.size > 0
        if touched_before:
            edges = np.diff(np.concatenate([[0], inside.astype(int)]))
            touch_count = int((edges == 1).sum())
        else:
            touch_count = 0

        if touched_before:
            t_last = int(touch_idx[-1])
            since_touch = last - t_last
            if since_touch == 0:                                   # current bar is inside the zone
                flags.append("IN ZONE")
            else:
                peak = float(H[t_last + 1:].max()) if t_last + 1 <= last else cmp_
                bounce = (peak - ph) / ph * 100.0
                if (since_touch <= zh["reaction_window_bars_by_tf"].get(tf, 3)
                        and cmp_ > ph
                        and bounce >= zh["reaction_bounce_pct_by_tf"].get(tf, 3.0)):
                    flags.append("REACTION")
                elif dl <= cmp_ <= ph:
                    flags.append("IN ZONE")
        else:
            gap = (cmp_ - ph) / ph * 100.0
            if 0 <= gap <= zh["approaching_pct_by_tf"].get(tf, 5.0):
                flags.append("APPROACHING")

        # NEW ZONE = leg-out is fresh (a flag in addition to the above, e.g. new + approaching)
        if n_bars_since <= zh["new_zone_bars_by_tf"].get(tf, 3) and not touched_before:
            flags.append("NEW ZONE")

    if not flags:
        return None
    primary = next(s for s in zh["status_priority"] if s in flags)
    pos_tag, pos_val = zh_position_tag(cmp_, ph, dl, zh)
    wick_depth = ""
    if touched_before and breach_i is None:
        lo_since = float(L[np.where((L <= ph + tol) & (H >= dl - tol))[0]].min())
        wick_depth = round(max(0.0, min(1.0, (ph - lo_since) / (ph - dl))) * 100, 1)   # % of zone consumed
    return {
        "flags": flags, "status": primary, "touch_count": touch_count,
        "first_touch": bool(touch_count == 1), "bars_since_leg_out": n_bars_since,
        "cmp": cmp_, "pos_tag": pos_tag if primary in ("IN ZONE", "BREACH") else "",
        "pos_val": pos_val if primary in ("IN ZONE", "BREACH") else "", "wick_depth_pct": wick_depth,
        "last_bar_vol": float(df["Volume"].iloc[-1]) if "Volume" in df.columns else float("nan"),
        "asof": df.index[-1],
    }


# ── per-symbol scan ──────────────────────────────────────────────────────────
def zh_scan_symbol(symbol: str, multi_tf: Dict[str, pd.DataFrame], cfg, zh=ZH,
                   intraday_cfg=None) -> List[dict]:
    rows = []
    for tf in list(zh["tfs"]) + [t for t in ("I15", "I75", "I125") if t in multi_tf]:
        df = multi_tf.get(tf)
        if df is None or df.empty or len(df) < 12:
            continue
        use_cfg = intraday_cfg if (tf.startswith("I") and intraday_cfg is not None) else cfg
        scan_df = df.iloc[:-1] if len(df) > 1 else df          # detection never uses the forming bar
        try:
            raw = detect_zones(scan_df, symbol, tf, use_cfg)
            raw = apply_width_filter(raw, use_cfg)
        except Exception as e:                                  # one bad symbol/TF must not stop the scan
            logger.warning(f"ZH detect failed {symbol} {tf}: {e}")
            continue
        if not raw:
            continue
        if "apply_erc_grading" in globals():
            try:
                raw = apply_erc_grading(raw, df, use_cfg)
            except Exception:
                pass
        bias, mom = zh_bias_tag(df, zh), zh_momentum_tag(df, zh)
        found = []
        for z in raw:
            res = zh_classify_zone(z, df, zh)
            if res is None:
                continue
            # weak-zone floor (same rule as main pipeline, v5.61) -- optional
            if getattr(use_cfg, "rally_floor_enabled", False) and "apply_total_rally" in globals() and not tf.startswith("I"):
                try:
                    tmp = apply_total_rally([z], df, use_cfg)
                    floor = use_cfg.rally_floor_pct_by_tf.get(tf, 0.0)
                    if tmp and max(tmp[0].total_rally_pct, tmp[0].legout_move_pct) < floor:
                        continue
                except Exception:
                    pass
            erc = getattr(z, "erc", {}) or {}
            ema_hit = zh_ema_confluence(df, float(z.proximal), float(z.distal), zh)
            found.append({
                "Stock Name": symbol, "TF": tf, "TF Label": TF_LABEL.get(tf, tf),
                "Status": res["status"], "All Flags": ", ".join(res["flags"]),
                "Current Price": round(res["cmp"], 2),
                "Zone Top": round(float(z.proximal), 2), "Zone Bottom": round(float(z.distal), 2),
                "Dist to Zone Top %": round((res["cmp"] - z.proximal) / z.proximal * 100, 2),
                "Zone Position": res["pos_tag"], "Position (0=bottom,1=top)": res["pos_val"],
                "Zone Consumed % (wick)": res["wick_depth_pct"],
                "Touch Count": res["touch_count"], "First Retest": "Yes" if res["first_touch"] else "No",
                "Bias": bias, "Momentum": mom, "EMA Confluence": ema_hit,
                "VOL (last bar)": res["last_bar_vol"],
                "ERC Grade": erc.get("ERC Grade", "-"),
                "Leg-Out Date": pd.Timestamp(z.breakout_date).strftime("%d-%b-%Y"),
                "Bars Since Leg-Out": res["bars_since_leg_out"],
                "As Of": pd.Timestamp(res["asof"]).strftime("%d %b %Y"),
                "_prox": float(z.proximal), "_dist": float(z.distal),
                "_prio": zh["status_priority"].index(res["status"]),
            })
        # keep the best N per (symbol, TF, status): nearest to price
        found.sort(key=lambda r: (r["_prio"], abs(r["Dist to Zone Top %"])))
        seen: Dict[str, int] = {}
        for r in found:
            k = r["Status"]
            seen[k] = seen.get(k, 0) + 1
            if seen[k] <= zh["max_zones_per_symbol_tf_status"]:
                rows.append(r)
    return rows


# ── optional tags: index chips + F&O ─────────────────────────────────────────
NIFTY_INDEX_FILES = {          # niftyindices.com constituent CSV names (best-known; any that 404 are skipped)
    "NIFTY 50": "ind_nifty50list", "NIFTY NEXT 50": "ind_niftynext50list", "NIFTY 500": "ind_nifty500list",
    "NIFTY MIDCAP 50": "ind_niftymidcap50list", "NIFTY MIDCAP 100": "ind_niftymidcap100list",
    "NIFTY SMALLCAP 50": "ind_niftysmallcap50list", "NIFTY SMALLCAP 100": "ind_niftysmallcap100list",
    "NIFTY SMALLCAP": "ind_niftysmallcap250list", "NIFTY BANK": "ind_niftybanklist",
    "NIFTY AUTO": "ind_niftyautolist", "NIFTY IT": "ind_niftyitlist", "NIFTY FMCG": "ind_niftyfmcglist",
    "NIFTY PHARMA": "ind_niftypharmalist", "NIFTY METAL": "ind_niftymetallist",
    "NIFTY ENERGY": "ind_niftyenergylist", "NIFTY REALTY": "ind_niftyrealtylist",
    "NIFTY PSU BANK": "ind_niftypsubanklist", "NIFTY INFRA": "ind_niftyinfralist",
    "NIFTY CONSUMPTION": "ind_niftyconsumptionlist",
}


def load_index_membership(zh=ZH) -> Dict[str, str]:
    """{SYMBOL: 'NIFTY 500, NIFTY AUTO'} -- from an offline Excel (zh['index_map_excel']) if given, else
       from niftyindices.com CSVs (needs internet; Colab is fine). Failures are skipped silently."""
    out: Dict[str, List[str]] = {}
    path = zh.get("index_map_excel", "")
    if path and os.path.exists(path):
        m = pd.read_excel(path)
        for _, r in m.iterrows():
            out[str(r.iloc[0]).strip().upper()] = [x.strip() for x in str(r.iloc[1]).split(",") if x.strip()]
        return {k: ", ".join(v) for k, v in out.items()}
    try:
        import requests, io as _io
    except Exception:
        return {}
    hdr = {"User-Agent": "Mozilla/5.0"}
    for name, f in NIFTY_INDEX_FILES.items():
        try:
            r = requests.get(f"https://www.niftyindices.com/IndexConstituent/{f}.csv", headers=hdr, timeout=15)
            if r.status_code != 200:
                continue
            d = pd.read_csv(_io.StringIO(r.text))
            col = next((c for c in d.columns if c.strip().lower() == "symbol"), None)
            for s in d[col].astype(str).str.strip().str.upper():
                out.setdefault(s, []).append(name)
        except Exception:
            continue
    return {k: ", ".join(v) for k, v in out.items()}


def load_fno_symbols(zh=ZH) -> set:
    path = zh.get("fno_list_excel", "")
    if path and os.path.exists(path):
        return set(pd.read_excel(path).iloc[:, 0].astype(str).str.strip().str.upper())
    try:
        import requests, io as _io
        r = requests.get("https://nsearchives.nseindia.com/content/fo/fo_mktlots.csv",
                         headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        d = pd.read_csv(_io.StringIO(r.text))
        col = [c for c in d.columns if "SYMBOL" in c.upper()][0]
        return set(d[col].astype(str).str.strip().str.upper()) - {"SYMBOL"}
    except Exception:
        return set()


# ── optional: intraday 15m / 75m / 125m ──────────────────────────────────────
def build_intraday_frames(ticker: str) -> Dict[str, pd.DataFrame]:
    """Yahoo gives ~60 days of 15m only. 75m = 5 x 15m, 125m = 8 x 15m + ... anchored at the 09:15 open
       (NSE session = 375 min -> 75 min x 5 bars, 125 min x 3 bars)."""
    d = yf.download(ticker, period="60d", interval="15m", progress=False, auto_adjust=False)
    if d is None or d.empty:
        return {}
    if isinstance(d.columns, pd.MultiIndex):
        d.columns = d.columns.get_level_values(0)
    d = d[["Open", "High", "Low", "Close", "Volume"]].dropna()
    d.index = d.index.tz_convert("Asia/Kolkata").tz_localize(None) if d.index.tz is not None else d.index
    out = {"I15": d}
    mod = d.index.hour * 60 + d.index.minute - (9 * 60 + 15)          # minutes since the 09:15 open
    day = d.index.normalize()
    for key, mins in (("I75", 75), ("I125", 125)):
        g = d.groupby([day, mod // mins])                              # bins restart at 09:15 EVERY day
        r = g.agg({"Open": "first", "High": "max", "Low": "min", "Close": "last", "Volume": "sum"})
        r.index = g["Open"].apply(lambda x: x.index[0]).values         # bar stamped at its first 15m bar
        out[key] = r.sort_index().dropna(subset=["Open", "Close"])
    return out


def make_intraday_cfg(cfg):
    c = _zh_copy.deepcopy(cfg)
    c.min_displacement_pct_by_tf.update({"I15": 1.2, "I75": 1.8, "I125": 2.2})
    c.displacement_cap_pct_by_tf.update({"I15": 8.0, "I75": 10.0, "I125": 12.0})
    c.max_zone_width_pct_by_tf.update({"I15": 3.0, "I75": 4.0, "I125": 5.0})
    c.legout_lookahead_bars_by_tf.update({"I15": 3, "I75": 3, "I125": 3})
    c.rally_floor_enabled = False
    return c


# ── Aligned Hub ──────────────────────────────────────────────────────────────
def zh_build_aligned_hub(df: pd.DataFrame, zh=ZH) -> pd.DataFrame:
    """One row per symbol: anchor-TF zone + >=N other TFs whose zone (active status) overlaps / lies within
       zh['hub_zone_gap_pct'] of the anchor zone. = 'CONFLUENCE' card."""
    if df is None or df.empty:
        return pd.DataFrame()
    ok = df[df["Status"].isin(zh["hub_status_ok"])]
    rows = []
    for sym, g in ok.groupby("Stock Name"):
        anchors = g[g["TF"] == zh["hub_anchor_tf"]]
        if anchors.empty:
            continue
        a = anchors.sort_values("_prio").iloc[0]
        mates = []
        for _, r in g.iterrows():
            if r["TF"] == a["TF"]:
                continue
            lo, hi = max(a["_dist"], r["_dist"]), min(a["_prox"], r["_prox"])
            overlap = hi >= lo
            gap = 0.0 if overlap else (lo - hi) / a["_prox"] * 100
            if overlap or gap <= zh["hub_zone_gap_pct"]:
                mates.append((r["TF"], r["Status"], r["Zone Bottom"], r["Zone Top"], overlap))
        if len(mates) + 1 >= zh["hub_min_tfs"]:
            mates.sort(key=lambda m: TF_SORT.get(m[0], 99))
            rows.append({
                "Stock Name": sym, "Anchor TF": a["TF"], "Anchor Status": a["Status"],
                "Aligned TFs": " + ".join([a["TF"]] + [m[0] for m in mates]),
                "TF Count": len(mates) + 1,
                "Anchor Zone Bottom": a["Zone Bottom"], "Anchor Zone Top": a["Zone Top"],
                "Aligned Zones (TF: bottom-top, status)": " | ".join(f"{m[0]}: {m[2]}-{m[3]} {m[1]}" for m in mates),
                "Price Overlap": "Yes" if any(m[4] for m in mates) else "Near",
                "Current Price": a["Current Price"], "Bias": a["Bias"], "Momentum": a["Momentum"],
                "EMA Confluence": a["EMA Confluence"], "Index Tags": a.get("Index Tags", ""),
            })
    out = pd.DataFrame(rows)
    return out.sort_values(["TF Count"], ascending=False).reset_index(drop=True) if not out.empty else out


# ── Dashboard (counts like the website header) ───────────────────────────────
def zh_build_dashboard(df: pd.DataFrame, zh=ZH) -> pd.DataFrame:
    rows = []
    if df is None or df.empty:
        return pd.DataFrame()
    flag_cols = zh["status_priority"][::-1]            # NEW ZONE ... BREACH
    for st in ["APPROACHING", "IN ZONE", "REACTION", "NEW ZONE", "BREACH"]:
        sub = df[df["All Flags"].str.contains(st, regex=False)]
        row = {"Status": st, "Stocks (unique)": sub["Stock Name"].nunique(), "Zones": len(sub)}
        for tf in sorted(df["TF"].unique(), key=lambda t: TF_SORT.get(t, 99)):
            row[TF_LABEL.get(tf, tf)] = int((sub["TF"] == tf).sum())
        rows.append(row)
    return pd.DataFrame(rows)


# ── run everything + write sheets ────────────────────────────────────────────
ZH_COLS = ["Stock Name", "TF Label", "Status", "All Flags", "Current Price", "Zone Top", "Zone Bottom",
           "Dist to Zone Top %", "Zone Position", "Zone Consumed % (wick)", "Touch Count", "First Retest",
           "Bias", "Momentum", "EMA Confluence", "Index Tags", "F&O", "VOL (last bar)", "ERC Grade",
           "Leg-Out Date", "Bars Since Leg-Out", "As Of"]
ZH_FILL = {"IN ZONE": "FF7C5CFA", "APPROACHING": "FF3B82F6", "REACTION": "FFF59E0B",
           "NEW ZONE": "FF14B8A6", "BREACH": "FFEF4444"}


def run_zonehunter_scan(multi_tf_data_, cfg, zh=ZH, intraday_frames: Optional[dict] = None):
    index_map = load_index_membership(zh) if zh["enable_index_tags"] else {}
    fno = load_fno_symbols(zh) if zh["enable_fno_tag"] else set()
    icfg = make_intraday_cfg(cfg) if zh["enable_intraday"] else None
    rows = []
    for sym, mtf in multi_tf_data_.items():
        mt = dict(mtf)
        if intraday_frames and sym in intraday_frames:
            mt.update(intraday_frames[sym])
        rows += zh_scan_symbol(sym, mt, cfg, zh, intraday_cfg=icfg)
    df = pd.DataFrame(rows)
    if df.empty:
        return df, pd.DataFrame(), pd.DataFrame()
    base = df["Stock Name"].str.replace(".NS", "", regex=False).str.upper()
    df["Index Tags"] = base.map(index_map).fillna("") if index_map else ""
    df["F&O"] = np.where(base.isin(fno), "F&O", "") if fno else ""
    df["_tfs"] = df["TF"].map(TF_SORT)
    df = df.sort_values(["_prio", "_tfs", "Dist to Zone Top %"]).reset_index(drop=True)
    hub = zh_build_aligned_hub(df, zh)
    dash = zh_build_dashboard(df, zh)
    return df, hub, dash


def write_zonehunter_sheets(path: str, df: pd.DataFrame, hub: pd.DataFrame, dash: pd.DataFrame, zh=ZH):
    from openpyxl import load_workbook
    wb = load_workbook(path) if os.path.exists(path) else Workbook()
    for nm in ("ZH_Dashboard", "ZH_Zones", "ZH_Aligned_Hub", "ZH_IN_ZONE", "ZH_APPROACHING",
               "ZH_REACTION", "ZH_NEW_ZONE", "ZH_BREACH"):
        if nm in wb.sheetnames:
            del wb[nm]

    def _put(name, frame, cols=None):
        ws = wb.create_sheet(name)
        if frame is None or frame.empty:
            ws.append(["(no rows)"]); return ws
        f = frame[[c for c in (cols or list(frame.columns)) if c in frame.columns]]
        for r in dataframe_to_rows(f, index=False, header=True):
            ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFFFF"); c.fill = PatternFill("solid", fgColor="FF1F2937")
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.freeze_panes = "B2"; ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(f.columns, 1):
            w = max(len(str(col)), *(len(str(v)) for v in f[col].head(60))) + 2
            ws.column_dimensions[get_column_letter(i)].width = min(max(w, 9), 44)
        if "Status" in f.columns:
            si = list(f.columns).index("Status") + 1
            for row in ws.iter_rows(min_row=2, min_col=si, max_col=si):
                col = ZH_FILL.get(str(row[0].value))
                if col:
                    row[0].fill = PatternFill("solid", fgColor=col); row[0].font = Font(bold=True, color="FFFFFFFF")
        return ws

    _put("ZH_Dashboard", dash)
    _put("ZH_Zones", df, ZH_COLS)
    _put("ZH_Aligned_Hub", hub)
    for st in ZH_FILL:
        sub = df[df["All Flags"].str.contains(st, regex=False)] if not df.empty else df
        _put("ZH_" + st.replace(" ", "_"), sub, ZH_COLS)
    wb.save(path)
    return path


print("Section 30 (v5.63) loaded: run_zonehunter_scan(), write_zonehunter_sheets(), zh_classify_zone().")


# ======================= NOTEBOOK CELL 131 =======================
# ═══════════════════════════════════════════════════════════════════════════════
# Section 30b (v5.63): Run ZoneHunter-style scan & write sheets
# ═══════════════════════════════════════════════════════════════════════════════
if daily_data and 'multi_tf_data' in globals():
    _INTRA = None
    if ZH["enable_intraday"]:
        _INTRA = {}
        print("Fetching 15m data (Yahoo, ~60 days) for intraday TFs ... slow for big universes")
        for _i, _sym in enumerate(multi_tf_data, 1):
            try:
                _INTRA[_sym] = build_intraday_frames(_sym)
            except Exception as _e:
                logger.warning(f"intraday fetch failed {_sym}: {_e}")
            time.sleep(0.2)
    ZH_DF, ZH_HUB, ZH_DASH = run_zonehunter_scan(multi_tf_data, CFG, ZH, intraday_frames=_INTRA)
    write_zonehunter_sheets(CFG.output_path, ZH_DF, ZH_HUB, ZH_DASH, ZH)
    print(f"\n🎯 ZoneHunter-style scan: {len(ZH_DF)} zone row(s) | Aligned Hub: {len(ZH_HUB)} stock(s)")
    print(f"   Sheets 'ZH_*' written to: {os.path.abspath(CFG.output_path)}")
    if not ZH_DASH.empty:
        print(ZH_DASH.to_string(index=False))
    if not ZH_DF.empty:
        _show = ["Stock Name", "TF Label", "Status", "Current Price", "Zone Top", "Zone Bottom",
                 "Zone Position", "Bias", "Momentum", "EMA Confluence"]
        print("\nIN ZONE (top 15):")
        print(ZH_DF[ZH_DF["Status"] == "IN ZONE"][_show].head(15).to_string(index=False))
else:
    print("No data -- run the fetch + Section 16 cells first.")
