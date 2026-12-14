"""
D Capital Traders — Institutional Quantitative Analytics Engine (quant.py)
Pure-Python, zero-dependency mathematical engine computing:
- Net P/L, Gross Profit/Loss, Win Rate, Profit Factor, Expectancy
- Peak-to-Trough Max Drawdown ($ and %), Consistency Score, Recovery Factor
- Sharpe Ratio, Sortino Ratio, Win/Loss Streaks, Average Realized R:R
- Multi-dimensional Attribution (Instrument, Session, Market Class, Weekday, Setup, Psychology)
"""

from __future__ import annotations

import math
from collections import defaultdict
from datetime import datetime
from typing import Any, Dict, List


WEEKDAY_NAMES = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def _safe_float(value: Any, default: float = 0.0) -> float:
    try:
        num = float(value)
        return num if math.isfinite(num) else default
    except (TypeError, ValueError):
        return default


def compute_portfolio_metrics(
    trades: List[Dict[str, Any]],
    starting_capital: float = 0.0,
    risk_pct: float = 1.0,
) -> Dict[str, Any]:
    """Compute complete quantitative metrics and attribution tables for a list of trades."""
    start_cap = _safe_float(starting_capital, 0.0)
    sorted_trades = sorted(
        trades or [],
        key=lambda t: f"{t.get('date', '1970-01-01')} {t.get('time', '00:00')}",
    )

    total_trades = len(sorted_trades)
    if total_trades == 0:
        return {
            "total_trades": 0,
            "win_count": 0,
            "loss_count": 0,
            "be_count": 0,
            "net_pnl": 0.0,
            "gross_profit": 0.0,
            "gross_loss": 0.0,
            "win_rate": 0.0,
            "profit_factor": 0.0,
            "expectancy": 0.0,
            "avg_win": 0.0,
            "avg_loss": 0.0,
            "payoff_ratio": 0.0,
            "avg_rr": 0.0,
            "max_drawdown_abs": 0.0,
            "max_drawdown_pct": 0.0,
            "current_equity": round(start_cap, 2),
            "growth_pct": 0.0,
            "consistency_score": 0.0,
            "sharpe_ratio": 0.0,
            "sortino_ratio": 0.0,
            "recovery_factor": 0.0,
            "max_win_streak": 0,
            "max_loss_streak": 0,
            "equity_curve": [],
            "daily_pnl_series": [],
            "by_instrument": [],
            "by_session": [],
            "by_market_class": [],
            "by_weekday": [],
            "by_setup": [],
            "by_psychology": [],
        }

    net_pnl = 0.0
    gross_profit = 0.0
    gross_loss = 0.0
    win_count = 0
    loss_count = 0
    be_count = 0
    rr_sum = 0.0

    # Equity & Drawdown tracking
    running_pnl = 0.0
    peak_equity = start_cap
    max_dd_abs = 0.0
    max_dd_pct = 0.0

    # Streaks
    cur_win_streak = 0
    cur_loss_streak = 0
    max_win_streak = 0
    max_loss_streak = 0

    pnl_list: List[float] = []
    equity_curve: List[Dict[str, Any]] = []
    daily_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})
    inst_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})
    sess_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})
    mkt_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})
    wday_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})
    setup_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})
    psych_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"pnl": 0.0, "trades": 0, "wins": 0})

    for tr in sorted_trades:
        pnl = _safe_float(tr.get("pnl"), 0.0)
        rr = _safe_float(tr.get("rr"), 0.0)
        date_str = str(tr.get("date") or "1970-01-01")
        time_str = str(tr.get("time") or "09:30")
        symbol = str(tr.get("symbol") or "UNKNOWN").upper()
        session = str(tr.get("session") or "New York AM")
        market_cls = str(tr.get("marketClass") or "Forex")
        psychology = str(tr.get("psychology") or "Disciplined")
        setups = tr.get("setups") if isinstance(tr.get("setups"), list) else ["Price Action"]

        net_pnl += pnl
        rr_sum += rr
        pnl_list.append(pnl)

        is_win = pnl > 0
        is_loss = pnl < 0
        if is_win:
            win_count += 1
            gross_profit += pnl
            cur_win_streak += 1
            cur_loss_streak = 0
            max_win_streak = max(max_win_streak, cur_win_streak)
        elif is_loss:
            loss_count += 1
            gross_loss += abs(pnl)
            cur_loss_streak += 1
            cur_win_streak = 0
            max_loss_streak = max(max_loss_streak, cur_loss_streak)
        else:
            be_count += 1
            cur_win_streak = 0
            cur_loss_streak = 0

        running_pnl += pnl
        cur_eq = start_cap + running_pnl
        if cur_eq > peak_equity:
            peak_equity = cur_eq

        dd_abs = max(0.0, peak_equity - cur_eq)
        if dd_abs > max_dd_abs:
            max_dd_abs = dd_abs

        denom = peak_equity if peak_equity > 0 else max(start_cap, gross_profit, 1.0)
        dd_pct = (dd_abs / denom) * 100.0
        if dd_pct > max_dd_pct:
            max_dd_pct = dd_pct

        equity_curve.append({
            "date": date_str,
            "time": time_str,
            "symbol": symbol,
            "pnl": round(pnl, 2),
            "cumulative_pnl": round(running_pnl, 2),
            "equity": round(cur_eq, 2),
            "drawdown": round(dd_abs, 2),
        })

        # Daily bucket
        daily_map[date_str]["pnl"] += pnl
        daily_map[date_str]["trades"] += 1
        if is_win:
            daily_map[date_str]["wins"] += 1

        # Instrument bucket
        inst_map[symbol]["pnl"] += pnl
        inst_map[symbol]["trades"] += 1
        if is_win:
            inst_map[symbol]["wins"] += 1

        # Session bucket
        sess_map[session]["pnl"] += pnl
        sess_map[session]["trades"] += 1
        if is_win:
            sess_map[session]["wins"] += 1

        # Market class bucket
        mkt_map[market_cls]["pnl"] += pnl
        mkt_map[market_cls]["trades"] += 1
        if is_win:
            mkt_map[market_cls]["wins"] += 1

        # Weekday bucket
        try:
            dt_obj = datetime.strptime(date_str[:10], "%Y-%m-%d")
            wday = WEEKDAY_NAMES[dt_obj.weekday()]
        except ValueError:
            wday = "Monday"
        wday_map[wday]["pnl"] += pnl
        wday_map[wday]["trades"] += 1
        if is_win:
            wday_map[wday]["wins"] += 1

        # Setups bucket
        for st in setups:
            tag = str(st).strip() or "Price Action"
            setup_map[tag]["pnl"] += pnl
            setup_map[tag]["trades"] += 1
            if is_win:
                setup_map[tag]["wins"] += 1

        # Psychology bucket
        psych_map[psychology]["pnl"] += pnl
        psych_map[psychology]["trades"] += 1
        if is_win:
            psych_map[psychology]["wins"] += 1

    win_rate = (win_count / total_trades) * 100.0
    profit_factor = (gross_profit / gross_loss) if gross_loss > 0 else (99.99 if gross_profit > 0 else 0.0)
    expectancy = net_pnl / total_trades
    avg_win = (gross_profit / win_count) if win_count > 0 else 0.0
    avg_loss = (gross_loss / loss_count) if loss_count > 0 else 0.0
    payoff_ratio = (avg_win / avg_loss) if avg_loss > 0 else (avg_win if avg_win > 0 else 0.0)
    avg_rr = rr_sum / total_trades
    current_equity = start_cap + net_pnl
    growth_pct = ((net_pnl / start_cap) * 100.0) if start_cap > 0 else 0.0

    # Prop-firm style consistency score: penalizes single-day profit concentration
    best_day_pnl = max((v["pnl"] for v in daily_map.values()), default=0.0)
    if gross_profit > 0 and best_day_pnl > 0:
        concentration = (best_day_pnl / gross_profit) * 100.0
        consistency_score = max(0.0, min(100.0, 100.0 - concentration))
    else:
        consistency_score = 0.0

    # Sharpe & Sortino Ratios per trade
    mean_pnl = net_pnl / total_trades
    variance = sum((x - mean_pnl) ** 2 for x in pnl_list) / max(1, total_trades - 1)
    std_dev = math.sqrt(variance)
    sharpe_ratio = (mean_pnl / std_dev) if std_dev > 0 else 0.0

    downside_sq = [min(0.0, x) ** 2 for x in pnl_list]
    downside_dev = math.sqrt(sum(downside_sq) / max(1, total_trades))
    sortino_ratio = (mean_pnl / downside_dev) if downside_dev > 0 else 0.0

    recovery_factor = (net_pnl / max_dd_abs) if max_dd_abs > 0 else (net_pnl if net_pnl > 0 else 0.0)

    def finalize_buckets(bucket_dict: Dict[str, Dict[str, Any]], sort_by_pnl: bool = True) -> List[Dict[str, Any]]:
        rows: List[Dict[str, Any]] = []
        for k, v in bucket_dict.items():
            cnt = v["trades"]
            wr = (v["wins"] / cnt * 100.0) if cnt > 0 else 0.0
            rows.append({
                "name": k,
                "pnl": round(v["pnl"], 2),
                "trades": cnt,
                "wins": v["wins"],
                "win_rate": round(wr, 1),
                "avg_pnl": round(v["pnl"] / cnt, 2) if cnt > 0 else 0.0,
            })
        if sort_by_pnl:
            rows.sort(key=lambda r: r["pnl"], reverse=True)
        return rows

    daily_series = [
        {
            "date": d,
            "pnl": round(v["pnl"], 2),
            "trades": v["trades"],
            "win_rate": round((v["wins"] / v["trades"] * 100.0), 1) if v["trades"] > 0 else 0.0,
        }
        for d, v in sorted(daily_map.items())
    ]

    return {
        "total_trades": total_trades,
        "win_count": win_count,
        "loss_count": loss_count,
        "be_count": be_count,
        "net_pnl": round(net_pnl, 2),
        "gross_profit": round(gross_profit, 2),
        "gross_loss": round(gross_loss, 2),
        "win_rate": round(win_rate, 2),
        "profit_factor": round(profit_factor, 2),
        "expectancy": round(expectancy, 2),
        "avg_win": round(avg_win, 2),
        "avg_loss": round(avg_loss, 2),
        "payoff_ratio": round(payoff_ratio, 2),
        "avg_rr": round(avg_rr, 2),
        "max_drawdown_abs": round(max_dd_abs, 2),
        "max_drawdown_pct": round(max_dd_pct, 2),
        "current_equity": round(current_equity, 2),
        "growth_pct": round(growth_pct, 2),
        "consistency_score": round(consistency_score, 1),
        "sharpe_ratio": round(sharpe_ratio, 2),
        "sortino_ratio": round(sortino_ratio, 2),
        "recovery_factor": round(recovery_factor, 2),
        "max_win_streak": max_win_streak,
        "max_loss_streak": max_loss_streak,
        "equity_curve": equity_curve,
        "daily_pnl_series": daily_series,
        "by_instrument": finalize_buckets(inst_map, True),
        "by_session": finalize_buckets(sess_map, True),
        "by_market_class": finalize_buckets(mkt_map, True),
        "by_weekday": finalize_buckets(wday_map, False),
        "by_setup": finalize_buckets(setup_map, True),
        "by_psychology": finalize_buckets(psych_map, True),
    }
