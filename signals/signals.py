import numpy as np
import pandas as pd


def get_tech(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["TR"] = np.maximum(
        df["High"] - df["Low"],
        np.maximum(abs(df["High"] - df["Close"].shift(1)), abs(df["Low"] - df["Close"].shift(1))),
    )
    df["+DM"] = np.where(
        (df["High"] - df["High"].shift(1)) > (df["Low"].shift(1) - df["Low"]),
        np.maximum(df["High"] - df["High"].shift(1), 0),
        0,
    )
    df["-DM"] = np.where(
        (df["Low"].shift(1) - df["Low"]) > (df["High"] - df["High"].shift(1)),
        np.maximum(df["Low"].shift(1) - df["Low"], 0),
        0,
    )
    alpha = 1 / 14
    tr_s = df["TR"].ewm(alpha=alpha, adjust=False).mean()
    dm_p_s = df["+DM"].ewm(alpha=alpha, adjust=False).mean()
    dm_m_s = df["-DM"].ewm(alpha=alpha, adjust=False).mean()
    df["+DI"] = 100 * (dm_p_s / tr_s)
    df["-DI"] = 100 * (dm_m_s / tr_s)
    dx = 100 * abs(df["+DI"] - df["-DI"]) / (df["+DI"] + df["-DI"])
    df["ADX"] = dx.ewm(alpha=alpha, adjust=False).mean()
    df["EMA15"] = df["Close"].ewm(span=15, adjust=False).mean()
    return df


def compute_market_regime_from_data(
    adv: int, dec: int, n_df: pd.DataFrame, vix_close: float
) -> tuple[str, str, float, float, float, float]:
    n_cl = float(n_df["Close"].iloc[-1])
    n_200 = float(n_df["Close"].rolling(200).mean().iloc[-1])
    n_prev = float(n_df["Close"].iloc[-22])
    autoroc = round(((n_cl - n_prev) / n_prev) * 100, 3)
    vix = float(vix_close)
    adr = round(adv / dec, 3) if dec != 0 else float("inf")

    if n_cl > n_200 and adr > 1 and vix < 20 and autoroc > 2:
        reg, reason = "BULL", "Positive Metrics"
    elif n_cl < n_200 and adr < 0.8 and vix > 30 and autoroc < -3:
        reg, reason = "BEAR", "Weakness"
    elif n_cl > n_200 * 0.99 and adr > 0.9 and vix < 25 and autoroc > -1:
        reg, reason = "RECOVERY", "Stabilizing"
    else:
        reg, reason = "VOLATILE", "Mixed Data"

    return reg, reason, n_200, vix, autoroc, adr


def compute_signal(
    l: pd.Series,
    p: pd.Series,
    reg: str,
    s_rank: int,
    adx_threshold: float,
    roc_threshold: float,
    vr_threshold: float,
) -> str:
    up = bool(l["Close"] > l["EMA15"])
    positive_direction = bool(l["+DI"] > l["-DI"])
    adx_val = float(l["ADX"])
    trend_strength_ok = bool(adx_val >= adx_threshold and adx_val >= float(p["ADX"]))
    weak_trend_exit = bool(adx_val < adx_threshold)

    vr = float(l["Volume"] / l["Vol_MA20"])
    roc10 = float(l["ROC10"])

    if up and positive_direction and trend_strength_ok and 1 <= s_rank <= 5:
        if roc10 > roc_threshold and vr > vr_threshold and reg in ["BULL", "RECOVERY"]:
            return "STRONG BUY"
        return "BUY"
    if (not up) or reg == "BEAR" or weak_trend_exit:
        return "EXIT"
    return "HOLD"


def backtest_signals(
    df: pd.DataFrame,
    reg: str,
    s_rank: int,
    adx_threshold: float,
    roc_threshold: float,
    vr_threshold: float,
    horizon: int,
) -> dict:
    df = df.copy()
    if len(df) < 40:
        return {"trades": 0, "win_rate": 0.0, "avg_return": 0.0, "max_dd": 0.0}

    df["Vol_MA20"] = df["Volume"].rolling(20).mean()
    df["ROC10"] = (df["Close"] - df["Close"].shift(10)) / df["Close"].shift(10) * 100
    df = get_tech(df)

    trades = []
    start_idx = 30
    end_idx = len(df) - horizon - 1
    for i in range(start_idx, end_idx + 1):
        l = df.iloc[i]
        p = df.iloc[i - 1]
        sig = compute_signal(l, p, reg, s_rank, adx_threshold, roc_threshold, vr_threshold)
        if sig in ["BUY", "STRONG BUY"]:
            entry = float(l["Close"])
            exit_price = float(df.iloc[i + horizon]["Close"])
            ret = (exit_price / entry) - 1.0
            trades.append(ret)

    if not trades:
        return {"trades": 0, "win_rate": 0.0, "avg_return": 0.0, "max_dd": 0.0}

    wins = sum(1 for r in trades if r > 0)
    avg_return = float(np.mean(trades))

    equity = 1.0
    peak = 1.0
    max_dd = 0.0
    for r in trades:
        equity *= (1.0 + r)
        if equity > peak:
            peak = equity
        drawdown = (peak - equity) / peak if peak > 0 else 0.0
        if drawdown > max_dd:
            max_dd = drawdown

    return {
        "trades": len(trades),
        "win_rate": wins / len(trades),
        "avg_return": avg_return,
        "max_dd": max_dd,
    }
