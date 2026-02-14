import os
import hashlib
from io import BytesIO
from datetime import datetime
from urllib.parse import urlencode
from django.contrib.auth.decorators import login_required
from django.contrib import messages
from django.shortcuts import redirect, render
from django.core.cache import cache
from django.http import HttpResponse, JsonResponse
from django.views.decorators.http import require_POST
import pandas as pd
import yfinance as yf

from .signals import compute_market_regime_from_data, compute_signal, get_tech

TRADE_INPUTS_FILE = r"C:\Users\nikhi\OneDrive\Desktop\Vamshi_Stock_project\trade_inputs.csv"
TRADE_INPUT_COLUMNS = ["TickerRaw", "Buy Date", "Buy Quantity", "Buy Price", "Strategy"]
STRATEGY_OPTIONS = {"BL Small Cap", "EQSIS", "BL Newspaper", "Index Stocks"}
STRATEGY_DISPLAY_ORDER = ["BL Small Cap", "EQSIS", "BL Newspaper", "Index Stocks"]
DEFAULT_STRATEGY = "BL Small Cap"
CACHE_TIMEOUT_SECONDS = 900  # 15 minutes
SIGNALS_CACHE_KEY = "signals_df"
MARKET_REGIME_CACHE_KEY = "market_regime"
SIGNALS_CACHE_META_KEY = "signals_df_meta"
BREADTH_CACHE_KEY = "market_breadth_payload"


ALERTS_FILE = r"C:\Users\nikhi\OneDrive\Desktop\Vamshi_Stock_project\Alerts23.xlsx"

# Editable sector strength ranking (1=weak, 5=strong).
SECTOR_RANKS = {
    "BANKING": 4,
    "IT": 4,
    "PHARMA": 3,
    "AUTO": 3,
    "FMCG": 3,
    "METALS": 2,
    "ENERGY": 3,
}

# NIFTY 50 universe used to compute market-wide advance/decline breadth.
NIFTY50_TICKERS = [
    "ADANIENT.NS", "ADANIPORTS.NS", "APOLLOHOSP.NS", "ASIANPAINT.NS", "AXISBANK.NS",
    "BAJAJ-AUTO.NS", "BAJFINANCE.NS", "BAJAJFINSV.NS", "BEL.NS", "BHARTIARTL.NS",
    "BPCL.NS", "BRITANNIA.NS", "CIPLA.NS", "COALINDIA.NS", "DRREDDY.NS",
    "EICHERMOT.NS", "ETERNAL.NS", "GRASIM.NS", "HCLTECH.NS", "HDFCBANK.NS",
    "HDFCLIFE.NS", "HEROMOTOCO.NS", "HINDALCO.NS", "HINDUNILVR.NS", "ICICIBANK.NS",
    "INDUSINDBK.NS", "INFY.NS", "ITC.NS", "JIOFIN.NS", "JSWSTEEL.NS",
    "KOTAKBANK.NS", "LT.NS", "M&M.NS", "MARUTI.NS", "NESTLEIND.NS",
    "NTPC.NS", "ONGC.NS", "POWERGRID.NS", "RELIANCE.NS", "SBILIFE.NS",
    "SHRIRAMFIN.NS", "SBIN.NS", "SUNPHARMA.NS", "TCS.NS", "TATACONSUM.NS",
    "TATAMOTORS.NS", "TATASTEEL.NS", "TECHM.NS", "TITAN.NS", "TRENT.NS",
    "ULTRACEMCO.NS", "WIPRO.NS",
]


def load_tickers_from_excel():
    try:
        # Read by header names only; never infer Strategy from positional columns.
        df = pd.read_excel(ALERTS_FILE, sheet_name="Sheet1", header=0)
    except Exception as e:
        print("Excel load failed:", e)
        return []

    # Normalize header labels for robust matching (e.g., trailing spaces).
    normalized_columns = {str(c).strip().lower(): c for c in df.columns}
    ticker_col = (
        normalized_columns.get("ticker")
        or normalized_columns.get("stock")
        or normalized_columns.get("symbol")
    )
    sector_col = normalized_columns.get("sector")
    strategy_col = normalized_columns.get("strategy")

    if not ticker_col:
        return []

    # Explicit ordering ensures Strategy is handled as the first display attribute.
    ordered_df = pd.DataFrame(
        {
            "Ticker": df[ticker_col],
            "Sector": df[sector_col] if sector_col else "",
            "Strategy": df[strategy_col] if strategy_col else "BL Small Cap",
        }
    )

    tickers = []
    for _, row in ordered_df.iterrows():
        raw_ticker = row["Ticker"]
        if pd.isna(raw_ticker):
            continue
        ticker = str(raw_ticker).strip().upper()
        if not ticker:
            continue
        if not ticker.endswith(".NS"):
            ticker = f"{ticker}.NS"

        sector = str(row["Sector"]).strip() if pd.notna(row["Sector"]) else ""

        strategy = str(row["Strategy"]).strip() if pd.notna(row["Strategy"]) else ""
        if not strategy or strategy.lower() in {"nan", "none"}:
            strategy = "BL Small Cap"

        tickers.append({"ticker": ticker, "sector": sector, "strategy": strategy})

    return tickers


def _normalize_stock_code(value: str) -> str:
    ticker = str(value or "").strip().upper()
    if ticker.endswith(".NS"):
        ticker = ticker[:-3]
    return ticker


def _load_alerts_source_df():
    if os.path.exists(ALERTS_FILE):
        try:
            df = pd.read_excel(ALERTS_FILE, sheet_name="Sheet1", header=0)
        except Exception:
            df = pd.DataFrame()
    else:
        df = pd.DataFrame()

    if df.empty:
        df = pd.DataFrame(columns=["Ticker", "Sector", "Strategy"])

    normalized_columns = {str(c).strip().lower(): c for c in df.columns}
    ticker_col = (
        normalized_columns.get("ticker")
        or normalized_columns.get("stock")
        or normalized_columns.get("symbol")
    )
    sector_col = normalized_columns.get("sector")
    strategy_col = normalized_columns.get("strategy")

    if not ticker_col:
        ticker_col = "Ticker"
        df[ticker_col] = ""
    if not sector_col:
        sector_col = "Sector"
        df[sector_col] = ""
    if not strategy_col:
        strategy_col = "Strategy"
        df[strategy_col] = DEFAULT_STRATEGY

    return df, ticker_col, sector_col, strategy_col


def _save_alerts_source_df(df: pd.DataFrame):
    folder = os.path.dirname(ALERTS_FILE)
    if folder:
        os.makedirs(folder, exist_ok=True)

    if os.path.exists(ALERTS_FILE):
        with pd.ExcelWriter(
            ALERTS_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace"
        ) as writer:
            df.to_excel(writer, sheet_name="Sheet1", index=False)
    else:
        with pd.ExcelWriter(ALERTS_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Sheet1", index=False)


def _invalidate_market_cache():
    cache.delete(SIGNALS_CACHE_KEY)
    cache.delete(MARKET_REGIME_CACHE_KEY)
    cache.delete(SIGNALS_CACHE_META_KEY)


REQUIRED_SIGNAL_COLUMNS = ["Open", "High", "Low", "Close", "Volume"]
REQUIRED_FEATURE_COLUMNS = [
    "Close",
    "Volume",
    "EMA15",
    "ADX",
    "+DI",
    "-DI",
    "ROC10",
    "Vol_MA20",
]


def _normalize_ohlcv_columns(df: pd.DataFrame) -> pd.DataFrame:
    normalized = df.copy()

    # yfinance may return MultiIndex columns; flatten to a single level.
    if isinstance(normalized.columns, pd.MultiIndex):
        levels = list(zip(*normalized.columns.tolist()))
        target_level = None
        for i, lvl in enumerate(levels):
            names = {str(x).lower() for x in lvl}
            if {"open", "high", "low", "close", "volume"}.issubset(names):
                target_level = i
                break
        if target_level is not None:
            normalized.columns = [str(col[target_level]) for col in normalized.columns]
        else:
            normalized.columns = [
                "_".join([str(part) for part in col if str(part) != ""]).strip("_")
                for col in normalized.columns
            ]
    else:
        normalized.columns = [str(col) for col in normalized.columns]

    lower_to_actual = {col.lower(): col for col in normalized.columns}
    rename_map = {}
    for expected in REQUIRED_SIGNAL_COLUMNS:
        source_name = lower_to_actual.get(expected.lower())
        if source_name:
            rename_map[source_name] = expected

    normalized = normalized.rename(columns=rename_map)
    normalized = normalized.loc[:, ~normalized.columns.duplicated(keep="first")]
    return normalized


def _as_series(df: pd.DataFrame, col: str) -> pd.Series:
    data = df[col]
    if isinstance(data, pd.DataFrame):
        return data.iloc[:, 0]
    return data


def _ensure_trade_inputs_file():
    # Create CSV (with required headers) if it does not exist yet.
    folder = os.path.dirname(TRADE_INPUTS_FILE)
    if folder:
        os.makedirs(folder, exist_ok=True)
    if not os.path.exists(TRADE_INPUTS_FILE):
        pd.DataFrame(columns=TRADE_INPUT_COLUMNS).to_csv(TRADE_INPUTS_FILE, index=False)


def load_trade_inputs():
    _ensure_trade_inputs_file()
    try:
        df = pd.read_csv(TRADE_INPUTS_FILE)
    except Exception:
        return pd.DataFrame(columns=TRADE_INPUT_COLUMNS)

    # Keep only supported schema and ensure all required columns exist.
    df = df[[c for c in df.columns if c in TRADE_INPUT_COLUMNS]].copy()
    for col in TRADE_INPUT_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[TRADE_INPUT_COLUMNS].copy()

    df["TickerRaw"] = df["TickerRaw"].astype(str).str.strip().str.upper()
    df["Buy Date"] = (
        pd.to_datetime(df["Buy Date"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    )
    df["Buy Quantity"] = pd.to_numeric(df["Buy Quantity"], errors="coerce")
    df["Buy Price"] = pd.to_numeric(df["Buy Price"], errors="coerce")
    df["Strategy"] = df["Strategy"].astype(str).str.strip()
    df.loc[df["Strategy"].isin(["", "nan", "None", "NONE"]), "Strategy"] = DEFAULT_STRATEGY
    df.loc[~df["Strategy"].isin(STRATEGY_OPTIONS), "Strategy"] = DEFAULT_STRATEGY
    df = df.drop_duplicates(subset=["TickerRaw"], keep="last")
    return df


def save_trade_inputs(df: pd.DataFrame):
    # Persist only the required CSV columns.
    out = df.copy()
    for col in TRADE_INPUT_COLUMNS:
        if col not in out.columns:
            out[col] = ""
    out = out[TRADE_INPUT_COLUMNS].copy()
    out["TickerRaw"] = out["TickerRaw"].astype(str).str.strip().str.upper()
    out["Buy Date"] = (
        pd.to_datetime(out["Buy Date"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    )
    out["Buy Quantity"] = pd.to_numeric(out["Buy Quantity"], errors="coerce")
    out["Buy Price"] = pd.to_numeric(out["Buy Price"], errors="coerce")
    out["Strategy"] = out["Strategy"].astype(str).str.strip()
    out.loc[out["Strategy"].isin(["", "nan", "None", "NONE"]), "Strategy"] = DEFAULT_STRATEGY
    out.loc[~out["Strategy"].isin(STRATEGY_OPTIONS), "Strategy"] = DEFAULT_STRATEGY
    out = out.drop_duplicates(subset=["TickerRaw"], keep="last")
    out.to_csv(TRADE_INPUTS_FILE, index=False)


def _normalize_strategy(strategy_value: str) -> str:
    strategy = str(strategy_value or "").strip()
    return strategy if strategy in STRATEGY_OPTIONS else DEFAULT_STRATEGY


def _upsert_trade_row(trade_df: pd.DataFrame, row_payload: dict) -> pd.DataFrame:
    row_df = pd.DataFrame([row_payload], columns=TRADE_INPUT_COLUMNS)
    if trade_df.empty:
        return row_df
    base = trade_df.loc[trade_df["TickerRaw"] != row_payload["TickerRaw"]].copy()
    return pd.concat([base, row_df], ignore_index=True)


def _tickers_signature(tickers) -> str:
    tickers_signature = "|".join(sorted(str(t.get("ticker", "")).upper() for t in tickers))
    return hashlib.md5(tickers_signature.encode("utf-8")).hexdigest()


def _compute_market_breadth(force_refresh=False):
    if not force_refresh:
        cached = cache.get(BREADTH_CACHE_KEY)
        if isinstance(cached, dict):
            return cached

    adv = 0
    dec = 0

    for ticker in NIFTY50_TICKERS:
        cache_key = f"yf_hist:{ticker}:period=1mo:auto_adjust=0"
        df = None if force_refresh else cache.get(cache_key)
        if df is None:
            try:
                df = yf.download(ticker, period="1mo", progress=False, auto_adjust=False)
            except Exception:
                df = pd.DataFrame()
            cache.set(cache_key, df, timeout=CACHE_TIMEOUT_SECONDS)
        else:
            df = df.copy()

        if getattr(df, "empty", True):
            continue

        normalized = _normalize_ohlcv_columns(df)
        if "Close" not in normalized.columns:
            continue

        close_series = pd.to_numeric(_as_series(normalized, "Close"), errors="coerce").dropna()
        if len(close_series) < 2:
            continue

        prev_close = float(close_series.iloc[-2])
        latest_close = float(close_series.iloc[-1])
        if latest_close > prev_close:
            adv += 1
        elif latest_close < prev_close:
            dec += 1

    adr = round(adv / dec, 3) if dec != 0 else (float("inf") if adv > 0 else 0.0)
    payload = {"adv": adv, "dec": dec, "adr": adr}
    cache.set(BREADTH_CACHE_KEY, payload, timeout=CACHE_TIMEOUT_SECONDS)
    return payload


def _compute_market_snapshot(tickers, force_refresh=False):
    if not tickers:
        tickers = [{"ticker": "RELIANCE.NS", "sector": "Unknown"}]

    tickers_signature = _tickers_signature(tickers)
    if not force_refresh:
        cached_signals_df = cache.get(SIGNALS_CACHE_KEY)
        cached_regime = cache.get(MARKET_REGIME_CACHE_KEY)
        cached_signature = cache.get(SIGNALS_CACHE_META_KEY)
        if (
            cached_signals_df is not None
            and cached_regime is not None
            and cached_signature == tickers_signature
        ):
            if isinstance(cached_signals_df, pd.DataFrame):
                stocks = cached_signals_df.to_dict("records")
            else:
                stocks = list(cached_signals_df or [])
            return {
                "stocks": stocks,
                "adv": cached_regime.get("adv", 0),
                "dec": cached_regime.get("dec", 0),
                "adr": cached_regime.get("adr", 0.0),
                "reg": cached_regime.get("reg", "VOLATILE"),
                "reg_reason": cached_regime.get("reg_reason", "Mixed Data"),
                "n_200": cached_regime.get("n_200"),
                "vix": cached_regime.get("vix"),
                "autoroc": cached_regime.get("autoroc"),
            }

    stocks = []
    watchlist_adv = 0
    watchlist_dec = 0
    reg = "VOLATILE"
    reason = "Mixed Data"
    adr = 0.0
    n_200 = None
    vix = None
    autoroc = None

    for row in tickers:
        t = row["ticker"]
        sector = (row.get("sector") or "Unknown").strip()
        sector_key = sector.upper()
        sector_rank = int(SECTOR_RANKS.get(sector_key, 3))

        cache_key = f"yf_hist:{t}:period=6mo:auto_adjust=0"
        df = None if force_refresh else cache.get(cache_key)
        if df is None:
            df = yf.download(t, period="6mo", progress=False, auto_adjust=False)
            cache.set(cache_key, df, timeout=CACHE_TIMEOUT_SECONDS)
        else:
            df = df.copy()

        if df.empty:
            continue

        df = _normalize_ohlcv_columns(df).reset_index()
        if not set(REQUIRED_SIGNAL_COLUMNS).issubset(df.columns):
            continue

        df = df[["Date", "Open", "High", "Low", "Close", "Volume"]].copy()
        df[REQUIRED_SIGNAL_COLUMNS] = df[REQUIRED_SIGNAL_COLUMNS].apply(
            pd.to_numeric, errors="coerce"
        )

        df["Volume"] = pd.to_numeric(_as_series(df, "Volume"), errors="coerce")
        df["Close"] = pd.to_numeric(_as_series(df, "Close"), errors="coerce")
        df["Vol_MA20"] = df["Volume"].rolling(20).mean()
        df["ROC10"] = (df["Close"] - df["Close"].shift(10)) / df["Close"].shift(10) * 100
        df = get_tech(df)

        valid = df.dropna(subset=REQUIRED_FEATURE_COLUMNS)
        if len(valid) < 2:
            continue

        latest = {k: float(valid.iloc[-1][k]) for k in REQUIRED_FEATURE_COLUMNS}
        prev = {k: float(valid.iloc[-2][k]) for k in REQUIRED_FEATURE_COLUMNS}

        if latest["Close"] > prev["Close"]:
            watchlist_adv += 1
        elif latest["Close"] < prev["Close"]:
            watchlist_dec += 1

        signal = compute_signal(
            latest,
            prev,
            reg,
            sector_rank,
            20,
            2,
            1.2,
        )
        close_series = pd.to_numeric(_as_series(df, "Close"), errors="coerce").dropna()
        sparkline = [round(float(v), 2) for v in close_series.tail(20).tolist()] if not close_series.empty else []

        stocks.append(
            {
                "ticker_raw": t.replace(".NS", ""),
                "stock": t.replace(".NS", ""),
                "strategy": _normalize_strategy(row.get("strategy")),
                "close": round(latest["Close"], 2),
                "ema15": round(latest["EMA15"], 2),
                "adx": round(latest["ADX"], 2),
                "roc10": round(latest["ROC10"], 2),
                "di_plus": round(latest["+DI"], 2),
                "di_minus": round(latest["-DI"], 2),
                "vol_ma20": round(latest["Vol_MA20"], 2),
                "sparkline": sparkline,
                "sector": sector,
                "sector_rank": sector_rank,
                "reg": reg,
                "signal": signal,
            }
        )

    breadth_payload = _compute_market_breadth(force_refresh=force_refresh)
    adv = int(breadth_payload.get("adv", 0))
    dec = int(breadth_payload.get("dec", 0))
    adr = breadth_payload.get("adr", 0.0)

    # Fallback only if breadth data could not be computed.
    if adv == 0 and dec == 0:
        adv = watchlist_adv
        dec = watchlist_dec
        adr = round(adv / dec, 3) if dec != 0 else (float("inf") if adv > 0 else 0.0)

    # Compute market regime summary once per snapshot.
    try:
        n_cache_key = "yf_hist:^NSEI:period=1y:auto_adjust=0"
        n_df = None if force_refresh else cache.get(n_cache_key)
        if n_df is None:
            n_df = yf.download("^NSEI", period="1y", progress=False, auto_adjust=False)
            cache.set(n_cache_key, n_df, timeout=CACHE_TIMEOUT_SECONDS)
        else:
            n_df = n_df.copy()

        vix_cache_key = "yf_hist:^INDIAVIX:period=3mo:auto_adjust=0"
        vix_df = None if force_refresh else cache.get(vix_cache_key)
        if vix_df is None:
            vix_df = yf.download("^INDIAVIX", period="3mo", progress=False, auto_adjust=False)
            cache.set(vix_cache_key, vix_df, timeout=CACHE_TIMEOUT_SECONDS)
        else:
            vix_df = vix_df.copy()

        if not n_df.empty and not vix_df.empty:
            n_df = _normalize_ohlcv_columns(n_df)
            vix_df = _normalize_ohlcv_columns(vix_df)
            if (
                "Close" in n_df.columns
                and "Close" in vix_df.columns
                and len(n_df) >= 200
                and len(n_df) >= 22
            ):
                vix_close = float(pd.to_numeric(vix_df["Close"], errors="coerce").dropna().iloc[-1])
                reg, reason, n_200, vix, autoroc, adr = compute_market_regime_from_data(
                    adv, dec, n_df, vix_close
                )
    except Exception:
        pass

    signals_df = pd.DataFrame(stocks)
    market_regime_payload = {
        "adv": adv,
        "dec": dec,
        "adr": adr,
        "reg": reg,
        "reg_reason": reason,
        "n_200": n_200,
        "vix": vix,
        "autoroc": autoroc,
    }
    cache.set(SIGNALS_CACHE_KEY, signals_df, timeout=CACHE_TIMEOUT_SECONDS)
    cache.set(MARKET_REGIME_CACHE_KEY, market_regime_payload, timeout=CACHE_TIMEOUT_SECONDS)
    cache.set(SIGNALS_CACHE_META_KEY, tickers_signature, timeout=CACHE_TIMEOUT_SECONDS)
    return {"stocks": stocks, **market_regime_payload}


def _latest_close_from_cache(ticker_raw: str):
    ticker_raw = str(ticker_raw or "").strip().upper()
    if not ticker_raw:
        return None

    ticker = ticker_raw if ticker_raw.endswith(".NS") else f"{ticker_raw}.NS"
    cache_key = f"yf_hist:{ticker}:period=6mo:auto_adjust=0"
    df = cache.get(cache_key)
    if df is None or getattr(df, "empty", True):
        return None

    normalized = _normalize_ohlcv_columns(df.copy()).reset_index()
    if "Close" not in normalized.columns:
        return None

    close_series = pd.to_numeric(_as_series(normalized, "Close"), errors="coerce").dropna()
    if close_series.empty:
        return None
    return float(close_series.iloc[-1])


def _build_public_strategy_tiles(stocks):
    stats = {
        strategy: {"name": strategy, "total": 0, "buy_like": 0}
        for strategy in STRATEGY_DISPLAY_ORDER
    }

    for stock in stocks:
        strategy = _normalize_strategy(stock.get("strategy"))
        stats[strategy]["total"] += 1
        if stock.get("signal") in {"BUY", "STRONG BUY"}:
            stats[strategy]["buy_like"] += 1

    return [stats[strategy] for strategy in STRATEGY_DISPLAY_ORDER]


@login_required
@require_POST
def save_trade_ajax(request):
    selected_stock = (
        (request.POST.get("stock") or request.POST.get("selected_stock") or "")
        .strip()
        .upper()
    )
    if not selected_stock:
        return JsonResponse({"success": False, "error": "Stock is required."}, status=400)

    date_raw = (request.POST.get("buy_date") or "").strip()
    qty_raw = (request.POST.get("buy_qty") or "").strip()
    price_raw = (request.POST.get("buy_price") or "").strip()
    strategy_val = _normalize_strategy(request.POST.get("strategy"))

    qty_val = pd.to_numeric(qty_raw, errors="coerce")
    price_val = pd.to_numeric(price_raw, errors="coerce")
    date_val = pd.to_datetime(date_raw, errors="coerce")

    trade_df = load_trade_inputs()
    merged = _upsert_trade_row(
        trade_df,
        {
            "TickerRaw": selected_stock,
            "Buy Date": date_val.strftime("%Y-%m-%d") if pd.notna(date_val) else "",
            "Buy Quantity": float(qty_val) if pd.notna(qty_val) else "",
            "Buy Price": float(price_val) if pd.notna(price_val) else "",
            "Strategy": strategy_val,
        },
    )
    save_trade_inputs(merged)

    buy_value = ""
    pnl = ""
    pnl_pct = ""

    if pd.notna(qty_val) and pd.notna(price_val):
        buy_value = round(float(qty_val) * float(price_val), 2)
        latest_close = _latest_close_from_cache(selected_stock)
        if latest_close is not None:
            pnl = round((latest_close - float(price_val)) * float(qty_val), 2)
            pnl_pct = round((pnl / buy_value) * 100, 2) if buy_value else 0.0

    return JsonResponse(
        {
            "success": True,
            "stock": selected_stock,
            "buy_date": date_val.strftime("%Y-%m-%d") if pd.notna(date_val) else "",
            "buy_qty": float(qty_val) if pd.notna(qty_val) else "",
            "buy_price": float(price_val) if pd.notna(price_val) else "",
            "strategy": strategy_val,
            "buy_value": buy_value,
            "pnl": pnl,
            "pnl_pct": pnl_pct,
        }
    )


def public_home(request):
    tickers = load_tickers_from_excel()
    if not tickers:
        tickers = [{"ticker": "RELIANCE.NS", "sector": "Unknown"}]

    snapshot = _compute_market_snapshot(tickers, force_refresh=False)
    stocks = snapshot.get("stocks", [])

    return render(
        request,
        "signals/public_home.html",
        {
            "stocks": stocks,
            "strategy_tiles": _build_public_strategy_tiles(stocks),
            "adv": snapshot.get("adv", 0),
            "dec": snapshot.get("dec", 0),
            "adr": snapshot.get("adr", 0.0),
            "reg": snapshot.get("reg", "VOLATILE"),
            "reg_reason": snapshot.get("reg_reason", "Mixed Data"),
            "n_200": snapshot.get("n_200"),
            "vix": snapshot.get("vix"),
            "autoroc": snapshot.get("autoroc"),
        },
    )


@login_required
@require_POST
def add_stock(request):
    stock_raw = request.POST.get("stock_name") or request.POST.get("stock") or ""
    sector = (request.POST.get("sector") or "").strip()
    strategy = _normalize_strategy(request.POST.get("strategy"))
    metadata = (request.POST.get("initial_metadata") or "").strip()

    stock_code = _normalize_stock_code(stock_raw)
    if not stock_code:
        messages.error(request, "Stock name is required.")
        return redirect("admin_dashboard")

    df, ticker_col, sector_col, strategy_col = _load_alerts_source_df()
    normalized_existing = (
        df[ticker_col]
        .astype(str)
        .str.strip()
        .str.upper()
        .str.replace(r"\.NS$", "", regex=True)
    )
    exists_mask = normalized_existing == stock_code

    if "Metadata" not in df.columns:
        df["Metadata"] = ""

    if exists_mask.any():
        df.loc[exists_mask, sector_col] = sector
        df.loc[exists_mask, strategy_col] = strategy
        if metadata:
            df.loc[exists_mask, "Metadata"] = metadata
        action_msg = f"{stock_code} updated."
    else:
        row_payload = {col: "" for col in df.columns}
        row_payload[ticker_col] = stock_code
        row_payload[sector_col] = sector
        row_payload[strategy_col] = strategy
        row_payload["Metadata"] = metadata
        df = pd.concat([df, pd.DataFrame([row_payload])], ignore_index=True)
        action_msg = f"{stock_code} added."

    _save_alerts_source_df(df)
    _invalidate_market_cache()
    messages.success(request, action_msg)
    return redirect("admin_dashboard")


@login_required
@require_POST
def delete_stock(request):
    stock_raw = request.POST.get("stock_name") or request.POST.get("stock") or ""
    stock_code = _normalize_stock_code(stock_raw)
    if not stock_code:
        messages.error(request, "Select a stock to delete.")
        return redirect("admin_dashboard")

    df, ticker_col, _, _ = _load_alerts_source_df()
    normalized_existing = (
        df[ticker_col]
        .astype(str)
        .str.strip()
        .str.upper()
        .str.replace(r"\.NS$", "", regex=True)
    )
    delete_mask = normalized_existing == stock_code
    if not delete_mask.any():
        messages.error(request, f"{stock_code} not found.")
        return redirect("admin_dashboard")

    df = df.loc[~delete_mask].copy()
    _save_alerts_source_df(df)
    _invalidate_market_cache()
    messages.success(request, f"{stock_code} deleted.")
    return redirect("admin_dashboard")


@login_required
def admin_dashboard(request):
    tickers = load_tickers_from_excel()
    if not tickers:
        tickers = [{"ticker": "RELIANCE.NS", "sector": "Unknown"}]

    trade_df = load_trade_inputs()
    selected_stock = (
        (request.POST.get("selected_stock") if request.method == "POST" else None)
        or request.GET.get("stock")
        or ""
    )
    selected_stock = str(selected_stock).strip().upper()

    if request.method == "POST":
        action = (request.POST.get("form_action") or "save").strip().lower()

        if action == "refresh_market":
            _compute_market_snapshot(tickers, force_refresh=True)
            query = urlencode({"stock": selected_stock}) if selected_stock else ""
            return redirect(f"{request.path}?{query}" if query else request.path)

        if action == "clear":
            # Delete only the selected ticker row and keep all other CSV data intact.
            if selected_stock and not trade_df.empty:
                cleared = trade_df.loc[trade_df["TickerRaw"] != selected_stock].copy()
            else:
                cleared = trade_df.copy()
            save_trade_inputs(cleared)
            query = urlencode({"stock": selected_stock}) if selected_stock else ""
            return redirect(f"{request.path}?{query}" if query else request.path)

        date_raw = (request.POST.get("buy_date") or "").strip()
        qty_raw = (request.POST.get("buy_qty") or "").strip()
        price_raw = (request.POST.get("buy_price") or "").strip()
        strategy_val = _normalize_strategy(request.POST.get("strategy"))

        qty_val = pd.to_numeric(qty_raw, errors="coerce")
        price_val = pd.to_numeric(price_raw, errors="coerce")
        date_val = pd.to_datetime(date_raw, errors="coerce")

        merged = _upsert_trade_row(
            trade_df,
            {
                "TickerRaw": selected_stock,
                "Buy Date": date_val.strftime("%Y-%m-%d") if pd.notna(date_val) else "",
                "Buy Quantity": float(qty_val) if pd.notna(qty_val) else "",
                "Buy Price": float(price_val) if pd.notna(price_val) else "",
                "Strategy": strategy_val,
            },
        )
        save_trade_inputs(merged)
        query = urlencode({"stock": selected_stock}) if selected_stock else ""
        return redirect(f"{request.path}?{query}" if query else request.path)

    snapshot = _compute_market_snapshot(tickers, force_refresh=False)
    base_stocks = snapshot.get("stocks", [])

    # Merge trade inputs into cached market rows with O(1) ticker lookup.
    trade_map = {}
    if not trade_df.empty:
        for _, row in trade_df.iterrows():
            ticker_key = str(row["TickerRaw"]).strip().upper()
            trade_map[ticker_key] = row

    stocks = []
    for base in base_stocks:
        stock_data = dict(base)
        ticker_key = str(stock_data["ticker_raw"]).strip().upper()
        saved_row = trade_map.get(ticker_key)

        if saved_row is not None:
            buy_date = saved_row["Buy Date"] if pd.notna(saved_row["Buy Date"]) else ""
            buy_qty = float(saved_row["Buy Quantity"]) if pd.notna(saved_row["Buy Quantity"]) else ""
            buy_price = float(saved_row["Buy Price"]) if pd.notna(saved_row["Buy Price"]) else ""
            strategy = _normalize_strategy(saved_row.get("Strategy"))
        else:
            buy_date = ""
            buy_qty = ""
            buy_price = ""
            strategy = DEFAULT_STRATEGY

        stock_data["strategy"] = strategy
        if buy_qty != "" and buy_price != "":
            buy_value = float(buy_qty) * float(buy_price)
            pnl = (stock_data["close"] - float(buy_price)) * float(buy_qty)
            pnl_pct = (pnl / buy_value) * 100 if buy_value else 0
            stock_data.update(
                {
                    "buy_date": buy_date,
                    "buy_qty": buy_qty,
                    "buy_price": buy_price,
                    "buy_value": round(buy_value, 2),
                    "pnl": round(pnl, 2),
                    "pnl_pct": round(pnl_pct, 2),
                }
            )
        else:
            stock_data.update(
                {
                    "buy_date": buy_date,
                    "buy_qty": "",
                    "buy_price": "",
                    "buy_value": "",
                    "pnl": "",
                    "pnl_pct": "",
                }
            )
        stocks.append(stock_data)

    available_tickers = {str(s["ticker_raw"]).strip().upper() for s in stocks}
    if selected_stock not in available_tickers:
        selected_stock = stocks[0]["ticker_raw"] if stocks else ""

    # Pre-fill the edit form from saved CSV for the selected stock.
    selected_trade = {
        "buy_date": "",
        "buy_qty": "",
        "buy_price": "",
        "strategy": DEFAULT_STRATEGY,
    }
    if selected_stock:
        saved = trade_df.loc[trade_df["TickerRaw"] == selected_stock]
        if not saved.empty:
            saved_row = saved.iloc[-1]
            selected_strategy = (
                str(saved_row["Strategy"]).strip() if pd.notna(saved_row["Strategy"]) else ""
            )
            selected_trade = {
                "buy_date": saved_row["Buy Date"] if pd.notna(saved_row["Buy Date"]) else "",
                "buy_qty": (
                    float(saved_row["Buy Quantity"])
                    if pd.notna(saved_row["Buy Quantity"])
                    else ""
                ),
                "buy_price": (
                    float(saved_row["Buy Price"]) if pd.notna(saved_row["Buy Price"]) else ""
                ),
                "strategy": (
                    selected_strategy if selected_strategy in STRATEGY_OPTIONS else DEFAULT_STRATEGY
                ),
            }

    return render(
        request,
        "signals/admin_dashboard.html",
        {
            "stocks": stocks,
            "selected_stock": selected_stock,
            "selected_trade": selected_trade,
        },
    )


@login_required
def export_to_excel(request):
    selected_strategy = (request.GET.get("strategy") or "all").strip()
    if selected_strategy.lower() != "all" and selected_strategy not in STRATEGY_OPTIONS:
        selected_strategy = "all"

    tickers = load_tickers_from_excel()
    if not tickers:
        tickers = [{"ticker": "RELIANCE.NS", "sector": "Unknown"}]

    snapshot = _compute_market_snapshot(tickers, force_refresh=False)
    base_stocks = snapshot.get("stocks", [])
    trade_df = load_trade_inputs()
    trade_map = {}
    if not trade_df.empty:
        for _, row in trade_df.iterrows():
            ticker_key = str(row["TickerRaw"]).strip().upper()
            trade_map[ticker_key] = row

    stocks = []
    for base in base_stocks:
        stock_data = {
            "stock": base.get("stock", ""),
            "signal": base.get("signal", ""),
            "strategy": DEFAULT_STRATEGY,
            "buy_qty": "",
            "buy_price": "",
            "buy_value": "",
            "pnl": "",
            "pnl_pct": "",
        }
        ticker_key = str(base.get("ticker_raw", "")).strip().upper()
        saved_row = trade_map.get(ticker_key)

        if saved_row is not None:
            buy_qty = float(saved_row["Buy Quantity"]) if pd.notna(saved_row["Buy Quantity"]) else ""
            buy_price = float(saved_row["Buy Price"]) if pd.notna(saved_row["Buy Price"]) else ""
            strategy = _normalize_strategy(saved_row.get("Strategy"))
        else:
            buy_qty = ""
            buy_price = ""
            strategy = DEFAULT_STRATEGY

        stock_data["strategy"] = strategy
        if buy_qty != "" and buy_price != "":
            buy_value = float(buy_qty) * float(buy_price)
            pnl = (float(base.get("close", 0)) - float(buy_price)) * float(buy_qty)
            pnl_pct = (pnl / buy_value) * 100 if buy_value else 0
            stock_data.update(
                {
                    "buy_qty": buy_qty,
                    "buy_price": buy_price,
                    "buy_value": round(buy_value, 2),
                    "pnl": round(pnl, 2),
                    "pnl_pct": round(pnl_pct, 2),
                }
            )

        if selected_strategy.lower() == "all" or stock_data["strategy"] == selected_strategy:
            stocks.append(stock_data)

    export_rows = [
        {
            "Strategy": s.get("strategy", DEFAULT_STRATEGY),
            "Stock": s.get("stock", ""),
            "Signal": s.get("signal", ""),
            "Buy Qty": s.get("buy_qty", ""),
            "Buy Price": s.get("buy_price", ""),
            "Buy Value": s.get("buy_value", ""),
            "% P&L": s.get("pnl_pct", ""),
            "P & L": s.get("pnl", ""),
        }
        for s in stocks
    ]

    export_df = pd.DataFrame(
        export_rows,
        columns=["Strategy", "Stock", "Signal", "Buy Qty", "Buy Price", "Buy Value", "% P&L", "P & L"],
    )

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="Signals")
    output.seek(0)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    response = HttpResponse(
        output.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response["Content-Disposition"] = f'attachment; filename="stock_signals_{stamp}.xlsx"'
    return response
