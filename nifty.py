import datetime as dt
import json
import math
import os
import time
from typing import Dict, List, Optional, Tuple

from fyers_apiv3 import fyersModel
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# ==============================================================================
# 1. CONFIGURATION (5 YEARS | 09:20 -> 15:25 IST | NIFTY WEEKLY ATM | DTE 1 TO 5)
# ==============================================================================
START_DATE = "2021-12-01"
END_DATE = dt.date.today().strftime("%Y-%m-%d")
ENTRY_TIME = "09:20"
EXIT_TIME = "15:25"
ATM_STEP = 50
ALLOWED_DTES = {1, 2, 3, 4, 5}       # Strictly DTE 1 to 5 (excludes 0 DTE and 6 DTE)
RISK_FREE_RATE = 0.065

# Strategy & Cost Model Parameters
TARGET_PCT = 5.0                     # +5% target from 09:20 straddle open
SL_VARIANTS = [10.0, 15.0, 20.0, None]  # 10% SL, 15% SL, 20% SL, and No SL
LOT_SIZE = 75                        # NIFTY lot size
BASE_CAPITAL = 50000.0               # Capital per lot (INR)
BROKERAGE_RS = 80.0                  # Rs 20 x 4 orders
SLIPPAGE_RS = 20.0                   # Round-trip slippage (INR)
TAX_RATE = 0.0016                    # 0.16% round-trip turnover taxes

# Fyers Credentials (override via environment variables if preferred)
FYERS_APP_ID = os.environ.get("FYERS_APP_ID", "YOUR_FYERS_APP_ID").strip()
FYERS_SECRET_ID = os.environ.get("FYERS_SECRET_ID", "YOUR_FYERS_SECRET_ID").strip()
FYERS_REDIRECT_URI = os.environ.get(
    "FYERS_REDIRECT_URI",
    "https://trade.fyers.in/api-login/redirect-uri/index.html",
).strip()

INDEX_SYMBOL = "NSE:NIFTY50-INDEX"
VIX_SYMBOL = "NSE:INDIAVIX-INDEX"
TOKEN_FILE = ".fyers_nifty_token.json"
CACHE_DIR = "fyers_nifty_5yr_cache"
OUTPUT_XLSX = f"NIFTY_5Yr_DTE1to5_5PctTgt_SL_Comparison_{END_DATE}.xlsx"


# ==============================================================================
# 2. FYERS AUTH CODE -> ACCESS TOKEN HELPER (DAILY CACHE)
# ==============================================================================
def get_fyers_client() -> fyersModel.FyersModel:
    access_token: Optional[str] = None
    today_str = dt.date.today().strftime("%Y-%m-%d")

    if os.path.exists(TOKEN_FILE):
        try:
            with open(TOKEN_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if saved.get("date") == today_str and saved.get("access_token"):
                access_token = saved["access_token"]
                print("Loaded cached Fyers access_token for today.\n", flush=True)
        except Exception:
            access_token = None

    if not access_token:
        session = fyersModel.SessionModel(
            client_id=FYERS_APP_ID,
            secret_key=FYERS_SECRET_ID,
            redirect_uri=FYERS_REDIRECT_URI,
            response_type="code",
            grant_type="authorization_code",
        )
        auth_url = session.generate_authcode()
        print("\n=== STEP 1: OPEN THIS URL IN BROWSER & LOG IN TO FYERS ===", flush=True)
        print(auth_url, flush=True)
        raw_input_code = input(
            "\nPaste the `auth_code` (or full redirected URL) and press Enter: "
        ).strip()

        if "auth_code=" in raw_input_code:
            auth_code = raw_input_code.split("auth_code=")[1].split("&")[0].strip()
        else:
            auth_code = raw_input_code

        session.set_token(auth_code)
        token_resp = session.generate_token()
        if not isinstance(token_resp, dict) or not token_resp.get("access_token"):
            raise RuntimeError(f"Failed to generate access_token: {token_resp}")

        access_token = token_resp["access_token"]
        with open(TOKEN_FILE, "w", encoding="utf-8") as f:
            json.dump({"date": today_str, "access_token": access_token}, f, indent=2)
        print("Access token generated and cached for today.\n", flush=True)

    os.makedirs(CACHE_DIR, exist_ok=True)
    return fyersModel.FyersModel(
        client_id=FYERS_APP_ID, token=access_token, is_async=False, log_path=""
    )


# ==============================================================================
# 3. VERIFIED FYERS V3 DATA FETCHERS (SPOT, VIX, EXPIRIES, CONTRACTS, FNO 1-MIN)
# ==============================================================================
def _spot_candles_to_df(candles: list) -> pd.DataFrame:
    if not candles:
        return pd.DataFrame(
            columns=["dt_ist", "date", "time", "open", "high", "low", "close", "volume"]
        )
    trimmed = [c[:6] for c in candles if len(c) >= 6]
    cdf = pd.DataFrame(trimmed, columns=["epoch", "open", "high", "low", "close", "volume"])
    cdf = cdf.drop_duplicates(subset=["epoch"]).sort_values("epoch").reset_index(drop=True)
    cdf["dt_ist"] = (
        pd.to_datetime(cdf["epoch"], unit="s", utc=True)
        .dt.tz_convert("Asia/Kolkata")
        .dt.tz_localize(None)
    )
    cdf["date"] = cdf["dt_ist"].dt.strftime("%Y-%m-%d")
    cdf["time"] = cdf["dt_ist"].dt.strftime("%H:%M")
    return cdf[["dt_ist", "date", "time", "open", "high", "low", "close", "volume"]]


def fetch_spot_or_vix_candles(
    fyers: fyersModel.FyersModel, symbol: str, start_str: str, end_str: str
) -> pd.DataFrame:
    safe_sym = symbol.replace(":", "_").replace("-", "_")
    cache_path = os.path.join(CACHE_DIR, f"{safe_sym}_1_{start_str}_{end_str}.parquet")
    if os.path.exists(cache_path):
        return pd.read_parquet(cache_path)

    d_start = dt.date.fromisoformat(start_str)
    d_end = dt.date.fromisoformat(end_str)
    all_candles: List[list] = []
    cur = d_start
    while cur <= d_end:
        nxt = min(d_end, cur + dt.timedelta(days=95))
        resp = fyers.history(
            data={
                "symbol": symbol,
                "resolution": "1",
                "date_format": "1",
                "range_from": cur.strftime("%Y-%m-%d"),
                "range_to": nxt.strftime("%Y-%m-%d"),
                "cont_flag": "1",
            }
        )
        if isinstance(resp, dict) and resp.get("s") == "ok" and resp.get("candles"):
            all_candles.extend(resp["candles"])
        cur = nxt + dt.timedelta(days=1)
        time.sleep(0.12)

    out = _spot_candles_to_df(all_candles)
    if not out.empty:
        out.to_parquet(cache_path, index=False)
    return out


def fetch_nifty_expiry_dates(
    fyers: fyersModel.FyersModel, start_str: str, end_str: str
) -> List[dt.date]:
    cache_path = os.path.join(CACHE_DIR, f"nifty_expiries_{start_str}_{end_str}.json")
    if os.path.exists(cache_path):
        with open(cache_path, "r", encoding="utf-8") as f:
            cached = [dt.date.fromisoformat(x) for x in json.load(f)]
            if cached:
                return cached

    d_start = dt.date.fromisoformat(start_str)
    d_end = dt.date.fromisoformat(end_str) + dt.timedelta(days=14)
    exp_set = set()
    cur = d_start
    while cur <= d_end:
        nxt = min(d_end, cur + dt.timedelta(days=360))
        resp = fyers.expiry_dates(
            data={
                "symbol": INDEX_SYMBOL,
                "range_from": cur.strftime("%Y-%m-%d"),
                "range_to": nxt.strftime("%Y-%m-%d"),
                "date_format": "1",
            }
        )
        if isinstance(resp, dict) and resp.get("s") == "ok":
            opt_dates = (resp.get("data") or {}).get("expiry_dates", {}).get("options", [])
            for ds in opt_dates:
                exp_set.add(dt.date.fromisoformat(ds))
        cur = nxt + dt.timedelta(days=1)
        time.sleep(0.12)

    sorted_exps = sorted(exp_set)
    if sorted_exps:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump([d.isoformat() for d in sorted_exps], f, indent=2)
    return sorted_exps


def fetch_expiry_option_contracts(
    fyers: fyersModel.FyersModel, exp_date: dt.date
) -> List[str]:
    exp_str = exp_date.strftime("%Y-%m-%d")
    cache_path = os.path.join(CACHE_DIR, f"nifty_contracts_{exp_str}.json")
    if os.path.exists(cache_path):
        with open(cache_path, "r", encoding="utf-8") as f:
            cached = json.load(f)
            if cached:
                return cached

    resp = fyers.history_underlying_symbols(
        data={"symbol": INDEX_SYMBOL, "expiry_date": exp_str}
    )
    opts: List[str] = []
    if isinstance(resp, dict) and resp.get("s") == "ok":
        opts = (resp.get("data") or {}).get("contracts", {}).get("options", []) or []

    if opts:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(opts, f, indent=2)
    time.sleep(0.08)
    return opts


def pick_atm_ce_pe(contracts: List[str], atm_strike: int) -> Tuple[Optional[str], Optional[str]]:
    strike_s = str(int(atm_strike))
    ce_sym = next((s for s in contracts if s.endswith(f"{strike_s}CE")), None)
    pe_sym = next((s for s in contracts if s.endswith(f"{strike_s}PE")), None)
    return ce_sym, pe_sym


def fetch_fno_option_day(
    fyers: fyersModel.FyersModel, symbol: str, day_str: str
) -> pd.DataFrame:
    safe_sym = symbol.replace(":", "_").replace("-", "_")
    cache_path = os.path.join(CACHE_DIR, f"{safe_sym}_fno1m_{day_str}.parquet")
    if os.path.exists(cache_path):
        return pd.read_parquet(cache_path)

    resp = fyers.fno_historical_data(
        data={
            "symbol": symbol,
            "resolution": "1",
            "date_format": "1",
            "range_from": day_str,
            "range_to": day_str,
            "include_oi": 1,
            "include_greeks": 1,
        }
    )
    candles = resp.get("candles") if isinstance(resp, dict) and resp.get("s") == "ok" else []
    cols = resp.get("columns") if isinstance(resp, dict) and resp.get("columns") else []

    if not candles:
        resp_live = fyers.history(
            data={
                "symbol": symbol,
                "resolution": "1",
                "date_format": "1",
                "range_from": day_str,
                "range_to": day_str,
                "cont_flag": "1",
            }
        )
        if isinstance(resp_live, dict) and resp_live.get("s") == "ok" and resp_live.get("candles"):
            candles = resp_live["candles"]
            cols = ["timestamp", "open", "high", "low", "close", "volume"]

    if not candles:
        time.sleep(0.08)
        return pd.DataFrame(
            columns=["dt_ist", "date", "time", "open", "high", "low", "close", "iv"]
        )

    if not cols or len(cols) != len(candles[0]):
        base_names = [
            "timestamp", "open", "high", "low", "close", "volume",
            "open_interest", "implied_volatility", "delta", "gamma", "theta", "vega",
        ]
        cols = base_names[: len(candles[0])]

    cdf = pd.DataFrame(candles, columns=cols)
    cdf = cdf.drop_duplicates(subset=["timestamp"]).sort_values("timestamp").reset_index(drop=True)
    cdf["dt_ist"] = (
        pd.to_datetime(cdf["timestamp"], unit="s", utc=True)
        .dt.tz_convert("Asia/Kolkata")
        .dt.tz_localize(None)
    )
    cdf["date"] = cdf["dt_ist"].dt.strftime("%Y-%m-%d")
    cdf["time"] = cdf["dt_ist"].dt.strftime("%H:%M")
    cdf["iv"] = (
        pd.to_numeric(cdf["implied_volatility"], errors="coerce")
        if "implied_volatility" in cdf.columns
        else np.nan
    )

    out = cdf[["dt_ist", "date", "time", "open", "high", "low", "close", "iv"]]
    out.to_parquet(cache_path, index=False)
    time.sleep(0.08)
    return out


# ==============================================================================
# 4. BLACK-SCHOLES IV FALLBACK (IF FYERS_GREEKS IV IS MISSING/ZERO)
# ==============================================================================
def _norm_cdf(x: float) -> float:
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def _norm_pdf(x: float) -> float:
    return math.exp(-0.5 * x * x) / math.sqrt(2.0 * math.pi)


def implied_vol_newton(
    market_price: float, spot: float, strike: float, t_years: float, rate: float, opt_type: str
) -> float:
    if market_price <= 0.05 or t_years <= 1e-6 or spot <= 0 or strike <= 0:
        return np.nan
    sigma = 0.16
    sqrt_t = math.sqrt(t_years)
    disc = math.exp(-rate * t_years)
    for _ in range(40):
        d1 = (math.log(spot / strike) + (rate + 0.5 * sigma * sigma) * t_years) / (sigma * sqrt_t)
        d2 = d1 - sigma * sqrt_t
        px = (
            (spot * _norm_cdf(d1) - strike * disc * _norm_cdf(d2))
            if opt_type == "CE"
            else (strike * disc * _norm_cdf(-d2) - spot * _norm_cdf(-d1))
        )
        vega = spot * _norm_pdf(d1) * sqrt_t
        diff = px - market_price
        if abs(diff) < 1e-4:
            return round(sigma * 100.0, 2)
        if vega < 1e-6:
            break
        sigma = max(0.02, min(2.50, sigma - diff / vega))
    return round(sigma * 100.0, 2)


# ==============================================================================
# 5. BUILD 5-YEAR INTRADAY 1-MINUTE STRADDLE SERIES (ONLY DTE 1 TO 5)
# ==============================================================================
def build_nifty_intraday_records(fyers: fyersModel.FyersModel) -> List[dict]:
    print(f"Fetching {INDEX_SYMBOL} & {VIX_SYMBOL} 1-min candles ({START_DATE} -> {END_DATE})...", flush=True)
    idx_df = fetch_spot_or_vix_candles(fyers, INDEX_SYMBOL, START_DATE, END_DATE)
    vix_df = fetch_spot_or_vix_candles(fyers, VIX_SYMBOL, START_DATE, END_DATE)

    if idx_df.empty:
        raise RuntimeError(f"No 1-minute candles returned for {INDEX_SYMBOL}.")

    daily_idx = (
        idx_df.sort_values("dt_ist")
        .groupby("date", as_index=False)
        .agg(day_open=("open", "first"), day_close=("close", "last"))
    )
    daily_idx["ret"] = np.log(daily_idx["day_close"] / daily_idx["day_close"].shift(1))
    daily_idx["rv_20d_pct"] = (daily_idx["ret"].rolling(20).std() * np.sqrt(252.0) * 100.0).round(2)
    rv_lookup = dict(zip(daily_idx["date"], daily_idx["rv_20d_pct"]))

    vix_0920 = vix_df[vix_df["time"] == ENTRY_TIME].set_index("date")["open"].to_dict()
    if not vix_0920 and not vix_df.empty:
        vix_0920 = vix_df.groupby("date")["open"].first().to_dict()

    trading_dates = [dt.date.fromisoformat(d) for d in sorted(idx_df["date"].unique())]
    exp_dates = fetch_nifty_expiry_dates(fyers, START_DATE, END_DATE)
    print(f"Loaded {len(trading_dates)} trading days and {len(exp_dates)} NIFTY option expiries.", flush=True)

    contracts_cache: Dict[dt.date, List[str]] = {}
    idx_by_date = {d_str: g.reset_index(drop=True) for d_str, g in idx_df.groupby("date")}

    records: List[dict] = []
    skipped = 0

    for idx_i, d in enumerate(trading_dates, start=1):
        future_exps = [e for e in exp_dates if e >= d]
        if not future_exps:
            skipped += 1
            continue
        exp_date = future_exps[0]
        cal_dte = max(0, (exp_date - d).days)

        # Strictly filter ONLY DTE 1 to 5 (excludes 0 DTE and 6+ DTE)
        if cal_dte not in ALLOWED_DTES:
            continue

        d_str = d.strftime("%Y-%m-%d")
        g_idx = idx_by_date.get(d_str)
        if g_idx is None or g_idx.empty:
            continue

        row_0920 = g_idx[g_idx["time"] >= ENTRY_TIME]
        g_win = g_idx[(g_idx["time"] >= ENTRY_TIME) & (g_idx["time"] <= EXIT_TIME)]
        if row_0920.empty or g_win.empty:
            continue

        spot_open = float(row_0920.iloc[0]["open"])
        spot_close = float(g_win.iloc[-1]["close"])
        atm_strike = int(round(spot_open / ATM_STEP) * ATM_STEP)

        if exp_date not in contracts_cache:
            contracts_cache[exp_date] = fetch_expiry_option_contracts(fyers, exp_date)

        ce_sym, pe_sym = pick_atm_ce_pe(contracts_cache[exp_date], atm_strike)
        if not ce_sym or not pe_sym:
            skipped += 1
            continue

        ce_df = fetch_fno_option_day(fyers, ce_sym, d_str)
        pe_df = fetch_fno_option_day(fyers, pe_sym, d_str)

        ce_win = ce_df[(ce_df["time"] >= ENTRY_TIME) & (ce_df["time"] <= EXIT_TIME)].copy()
        pe_win = pe_df[(pe_df["time"] >= ENTRY_TIME) & (pe_df["time"] <= EXIT_TIME)].copy()
        if ce_win.empty or pe_win.empty:
            skipped += 1
            continue

        ce_0920 = ce_win.iloc[0]
        pe_0920 = pe_win.iloc[0]
        ce_open = float(ce_0920["open"])
        pe_open = float(pe_0920["open"])
        strad_open = round(ce_open + pe_open, 2)
        if strad_open <= 0:
            skipped += 1
            continue

        merged = pd.merge(
            ce_win[["dt_ist", "time", "high", "low", "close"]],
            pe_win[["dt_ist", "time", "high", "low", "close"]],
            on=["dt_ist", "time"],
            suffixes=("_ce", "_pe"),
        ).sort_values("dt_ist").reset_index(drop=True)
        if merged.empty:
            skipped += 1
            continue

        merged["strad_high"] = merged["high_ce"] + merged["high_pe"]
        merged["strad_low"] = merged["low_ce"] + merged["low_pe"]
        merged["strad_close"] = merged["close_ce"] + merged["close_pe"]
        strad_close_1525 = round(float(merged.iloc[-1]["strad_close"]), 2)

        vix_val = round(float(vix_0920.get(d_str, np.nan)), 2) if d_str in vix_0920 else np.nan
        iv_vals = [v for v in (ce_0920["iv"], pe_0920["iv"]) if pd.notna(v) and float(v) > 0]
        if iv_vals:
            open_iv = round(float(np.mean(iv_vals)), 2)
        else:
            t_yrs = max(cal_dte / 365.0, 1.0 / 365.0)
            iv_ce = implied_vol_newton(ce_open, spot_open, atm_strike, t_yrs, RISK_FREE_RATE, "CE")
            iv_pe = implied_vol_newton(pe_open, spot_open, atm_strike, t_yrs, RISK_FREE_RATE, "PE")
            open_iv = round(float(np.nanmean([iv_ce, iv_pe])), 2) if not np.isnan([iv_ce, iv_pe]).all() else np.nan

        rv_20d = rv_lookup.get(d_str, np.nan)

        records.append({
            "Date": d_str,
            "Year": int(d.year),
            "Month": d.strftime("%Y-%m"),
            "Weekday": d.strftime("%A"),
            "Expiry_Date": exp_date.strftime("%Y-%m-%d"),
            "Cal_DTE": int(cal_dte),
            "NIFTY_Open_0920": round(spot_open, 2),
            "NIFTY_Close_1525": round(spot_close, 2),
            "ATM_Strike": int(atm_strike),
            "CE_Symbol": ce_sym,
            "PE_Symbol": pe_sym,
            "CE_Open_0920": round(ce_open, 2),
            "PE_Open_0920": round(pe_open, 2),
            "Entry_Price": strad_open,
            "Close_1525": strad_close_1525,
            "India_VIX_0920": vix_val,
            "Opening_IV_Pct": open_iv,
            "Opening_RV_20D_Pct": rv_20d,
            "bars": merged[["time", "strad_high", "strad_low", "strad_close"]],
        })

        if idx_i % 50 == 0 or idx_i == len(trading_dates):
            print(
                f"  Progress: {idx_i}/{len(trading_dates)} calendar days | DTE 1-5 Built={len(records)} | Skipped={skipped}",
                flush=True,
            )

    return records


# ==============================================================================
# 6. SIMULATE +5% TARGET WITH 10% SL, 15% SL, 20% SL, AND NO SL
# ==============================================================================
def simulate_strategy_variant(
    records: List[dict], target_pct: float, sl_pct: Optional[float]
) -> pd.DataFrame:
    tgt_mult = 1.0 + (target_pct / 100.0)
    sl_mult = (1.0 - (sl_pct / 100.0)) if sl_pct is not None else None
    logs: List[dict] = []

    for rec in records:
        entry_px = rec["Entry_Price"]
        tgt_px = round(entry_px * tgt_mult, 2)
        sl_px = round(entry_px * sl_mult, 2) if sl_mult is not None else np.nan

        exit_px = rec["Close_1525"]
        exit_time = EXIT_TIME
        exit_reason = "TIME_EXIT_1525"

        # Walk 1-minute bars chronologically from 09:20 to 15:25
        for b in rec["bars"].itertuples(index=False):
            # Conservative check: if both SL and Target trigger in the same 1-min bar, SL executes first
            if sl_mult is not None and b.strad_low <= sl_px:
                exit_px = sl_px
                exit_time = str(b.time)
                exit_reason = f"SL_HIT_{int(sl_pct)}PCT"
                break
            if b.strad_high >= tgt_px:
                exit_px = tgt_px
                exit_time = str(b.time)
                exit_reason = f"TARGET_HIT_{int(target_pct)}PCT"
                break

        gross_pts = round(exit_px - entry_px, 2)
        gross_rs = round(gross_pts * LOT_SIZE, 2)
        turnover_rs = (entry_px + exit_px) * LOT_SIZE
        taxes_rs = turnover_rs * TAX_RATE
        costs_rs = round(BROKERAGE_RS + taxes_rs + SLIPPAGE_RS, 2)
        net_rs = round(gross_rs - costs_rs, 2)
        net_pct = round((net_rs / (entry_px * LOT_SIZE)) * 100.0, 2)

        logs.append({
            "Date": rec["Date"],
            "Year": rec["Year"],
            "Month": rec["Month"],
            "Weekday": rec["Weekday"],
            "Expiry_Date": rec["Expiry_Date"],
            "Cal_DTE": rec["Cal_DTE"],
            "NIFTY_Open_0920": rec["NIFTY_Open_0920"],
            "NIFTY_Close_1525": rec["NIFTY_Close_1525"],
            "ATM_Strike": rec["ATM_Strike"],
            "CE_Symbol": rec["CE_Symbol"],
            "PE_Symbol": rec["PE_Symbol"],
            "CE_Open_0920": rec["CE_Open_0920"],
            "PE_Open_0920": rec["PE_Open_0920"],
            "Entry_Time": ENTRY_TIME,
            "Entry_Price": entry_px,
            "Target_Price": tgt_px,
            "SL_Price": sl_px,
            "Exit_Time": exit_time,
            "Exit_Price": exit_px,
            "Exit_Reason": exit_reason,
            "Gross_Pts": gross_pts,
            "Gross_PnL_Rs": gross_rs,
            "Costs_Rs": costs_rs,
            "Net_PnL_Rs": net_rs,
            "Trade_Net_Pct": net_pct,
            "India_VIX_0920": rec["India_VIX_0920"],
            "Opening_IV_Pct": rec["Opening_IV_Pct"],
            "Opening_RV_20D_Pct": rec["Opening_RV_20D_Pct"],
        })

    tdf = pd.DataFrame(logs)
    tdf["Cum_Net_PnL_Rs"] = tdf["Net_PnL_Rs"].cumsum().round(2)
    tdf["Account_Equity_Rs"] = (BASE_CAPITAL + tdf["Cum_Net_PnL_Rs"]).round(2)
    peak_eq = np.maximum(BASE_CAPITAL, np.maximum.accumulate(tdf["Account_Equity_Rs"]))
    tdf["Drawdown_Rs"] = (peak_eq - tdf["Account_Equity_Rs"]).round(2)
    tdf["Drawdown_Pct"] = ((tdf["Drawdown_Rs"] / peak_eq) * 100.0).round(2)
    return tdf


# ==============================================================================
# 7. EXPORT MULTI-SHEET STYLED EXCEL WORKBOOK WITH ALL TRADE LOGS
# ==============================================================================
def style_worksheet(ws, currency_cols=None, pct_cols=None, int_cols=None) -> None:
    currency_cols = currency_cols or set()
    pct_cols = pct_cols or set()
    int_cols = int_cols or set()

    navy_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:
        cell.fill = navy_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 26

    headers = [c.value for c in ws[1]]
    for r_idx in range(2, ws.max_row + 1):
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = border
            if r_idx % 2 == 0:
                cell.fill = zebra_fill
            if h in currency_cols:
                cell.number_format = "#,##0.00"
            elif h in pct_cols:
                cell.number_format = '0.00"%"'
            elif h in int_cols:
                cell.number_format = "#,##0"

    for c_idx, h in enumerate(headers, start=1):
        col_letter = get_column_letter(c_idx)
        max_len = max(
            len(str(h or "")),
            *(len(str(ws.cell(row=r, column=c_idx).value or "")) for r in range(2, min(ws.max_row + 1, 200))),
        )
        ws.column_dimensions[col_letter].width = min(max_len + 4, 28)


def export_backtest_excel(variant_dfs: Dict[str, pd.DataFrame], out_path: str) -> None:
    summary_rows = []
    annual_series = []
    monthly_series = []

    for label, tdf in variant_dfs.items():
        net = tdf["Net_PnL_Rs"]
        wins = net[net > 0]
        losses = net[net <= 0]
        pf = wins.sum() / abs(losses.sum()) if len(losses) and losses.sum() < 0 else np.inf
        tot_net = net.sum()
        roi_pct = (tot_net / BASE_CAPITAL) * 100.0
        max_dd_rs = tdf["Drawdown_Rs"].max()
        max_dd_pct = tdf["Drawdown_Pct"].max()

        summary_rows.append({
            "Strategy_Variant": label,
            "Lot_Size": LOT_SIZE,
            "Base_Capital_Rs": BASE_CAPITAL,
            "Total_Trades": len(tdf),
            "Target_Hits_5Pct": int(tdf["Exit_Reason"].str.startswith("TARGET_HIT").sum()),
            "SL_Hits": int(tdf["Exit_Reason"].str.startswith("SL_HIT").sum()),
            "Time_Exits_1525": int((tdf["Exit_Reason"] == "TIME_EXIT_1525").sum()),
            "Win_Rate_Pct": round((net > 0).mean() * 100.0, 2),
            "Gross_PnL_Rs": round(tdf["Gross_PnL_Rs"].sum(), 2),
            "Total_Costs_Rs": round(tdf["Costs_Rs"].sum(), 2),
            "Net_PnL_Rs": round(tot_net, 2),
            "ROI_Pct": round(roi_pct, 2),
            "Max_DD_Rs": round(max_dd_rs, 2),
            "Max_DD_Pct": round(max_dd_pct, 2),
            "Return_to_DD": round(roi_pct / max_dd_pct, 2) if max_dd_pct > 0 else np.inf,
            "Profit_Factor": round(pf, 2),
            "Avg_Net_Per_Trade_Rs": round(net.mean(), 2),
        })

        annual_series.append(tdf.groupby("Year")["Net_PnL_Rs"].sum().rename(label))
        monthly_series.append(tdf.groupby("Month")["Net_PnL_Rs"].sum().rename(label))

    summary_df = pd.DataFrame(summary_rows)
    annual_df = pd.concat(annual_series, axis=1).fillna(0).reset_index()
    monthly_df = pd.concat(monthly_series, axis=1).fillna(0).reset_index()

    print("\n=== 5-YEAR NIFTY DTE 1-5 (+5% TARGET) SUMMARY ===", flush=True)
    print(summary_df.to_string(index=False), flush=True)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary_Comparison", index=False)
        annual_df.to_excel(writer, sheet_name="Annual_Breakdown", index=False)
        monthly_df.to_excel(writer, sheet_name="Monthly_MTM", index=False)
        for label, tdf in variant_dfs.items():
            sheet_name = f"TradeLog_{label}"[:31]
            tdf.to_excel(writer, sheet_name=sheet_name, index=False)

    wb = openpyxl.load_workbook(out_path)
    style_worksheet(
        wb["Summary_Comparison"],
        currency_cols={"Base_Capital_Rs", "Gross_PnL_Rs", "Total_Costs_Rs", "Net_PnL_Rs", "Max_DD_Rs", "Avg_Net_Per_Trade_Rs"},
        pct_cols={"Win_Rate_Pct", "ROI_Pct", "Max_DD_Pct"},
        int_cols={"Lot_Size", "Total_Trades", "Target_Hits_5Pct", "SL_Hits", "Time_Exits_1525"},
    )
    style_worksheet(wb["Annual_Breakdown"], currency_cols=set(variant_dfs.keys()), int_cols={"Year"})
    style_worksheet(wb["Monthly_MTM"], currency_cols=set(variant_dfs.keys()))

    for label in variant_dfs.keys():
        sheet_name = f"TradeLog_{label}"[:31]
        style_worksheet(
            wb[sheet_name],
            currency_cols={
                "NIFTY_Open_0920", "NIFTY_Close_1525", "CE_Open_0920", "PE_Open_0920",
                "Entry_Price", "Target_Price", "SL_Price", "Exit_Price",
                "Gross_Pts", "Gross_PnL_Rs", "Costs_Rs", "Net_PnL_Rs",
                "Cum_Net_PnL_Rs", "Account_Equity_Rs", "Drawdown_Rs",
            },
            pct_cols={"Trade_Net_Pct", "Drawdown_Pct", "India_VIX_0920", "Opening_IV_Pct", "Opening_RV_20D_Pct"},
            int_cols={"Year", "Cal_DTE", "ATM_Strike"},
        )

    wb.save(out_path)
    print(f"\n[SAVED] Complete 5-Year NIFTY Backtest & Trade Logs -> {out_path}", flush=True)


def main() -> None:
    fyers = get_fyers_client()
    records = build_nifty_intraday_records(fyers)
    if not records:
        print("[ERROR] No NIFTY DTE 1-5 sessions were built. Check token or date range.", flush=True)
        return

    variant_results: Dict[str, pd.DataFrame] = {}
    for sl in SL_VARIANTS:
        label = f"{int(sl)}Pct_SL" if sl is not None else "No_SL"
        variant_results[label] = simulate_strategy_variant(records, TARGET_PCT, sl)

    export_backtest_excel(variant_results, OUTPUT_XLSX)


if __name__ == "__main__":
    main()