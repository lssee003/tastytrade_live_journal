"""Pure performance computations over journal_data rows (no Excel, no I/O).

Row indices follow build_journal_from_api: 0=Date, 12=Closing Date, 14=Closing P&L.
"""

import logging
import math
from collections import Counter, defaultdict
from datetime import date as dt_date, datetime, timedelta

log = logging.getLogger("journal")

TRADING_DAYS = 252
MIN_DAYS_FOR_RATIOS = 10   # Sharpe/Sortino are noise below this many trading days


def closed_trades(journal_data) -> list[list]:
    return [r for r in journal_data[1:] if r[12] is not None and r[14] is not None]


def kpis(journal_data) -> dict:
    """Headline numbers: P&L, win/loss counts, win rate, profit factor, payoff."""
    closed = closed_trades(journal_data)
    wins = [r[14] for r in closed if r[14] > 0]
    losses = [r[14] for r in closed if r[14] < 0]
    gross_win, gross_loss = sum(wins), abs(sum(losses))
    avg_win = gross_win / len(wins) if wins else 0.0
    avg_loss = gross_loss / len(losses) if losses else 0.0
    return {
        "total_pnl": round(sum(r[14] for r in closed), 2),
        "trades": len(closed),
        "wins": len(wins),
        "losses": len(losses),
        "breakeven": len(closed) - len(wins) - len(losses),
        "win_rate": len(wins) / len(closed) if closed else 0.0,
        "profit_factor": gross_win / gross_loss if gross_loss else 0.0,
        "payoff": avg_win / avg_loss if avg_loss else 0.0,
    }


def streaks(journal_data) -> dict:
    """Current / max win and loss streaks, scanned by closing date."""
    closed = sorted(closed_trades(journal_data), key=lambda r: r[12])
    max_win = max_loss = current = 0
    for r in closed:
        pnl = r[14]
        if pnl > 0:
            current = current + 1 if current > 0 else 1
        elif pnl < 0:
            current = current - 1 if current < 0 else -1
        else:
            current = 0
        max_win = max(max_win, current)
        max_loss = min(max_loss, current)
    return {"current": current, "max_win": max_win, "max_loss": abs(max_loss)}


def equity_curve(journal_data) -> list[tuple[str, float]]:
    """(date_label, cumulative realized P&L) with a $0 baseline the day before."""
    daily = daily_pnl(journal_data)
    if not daily:
        log.warning("No closed trades — equity chart will be empty")
        return []
    dates = sorted(daily)
    points = [((dates[0] - timedelta(days=1)).strftime("%d %b"), 0.0)]
    cumulative = 0.0
    for d in dates:
        cumulative += daily[d]
        points.append((d.strftime("%d %b"), round(cumulative, 2)))
    return points


def drawdown(equity_points, starting_capital: float) -> dict:
    """Peak-to-trough drawdown of account equity (capital + realized P&L)."""
    peak = starting_capital
    max_dd = max_dd_pct = current = 0.0
    for _, cum in equity_points:
        equity = starting_capital + cum
        peak = max(peak, equity)
        current = peak - equity
        if current > max_dd:
            max_dd = current
            max_dd_pct = current / peak if peak > 0 else 0.0
    return {"max": round(max_dd, 2), "max_pct": max_dd_pct, "current": round(current, 2)}


def monthly_pnl(journal_data) -> list[tuple[str, float]]:
    monthly = defaultdict(float)
    for r in closed_trades(journal_data):
        monthly[(r[12].year, r[12].month)] += r[14]
    return [(datetime(y, m, 1).strftime("%b %y"), round(v, 2))
            for (y, m), v in sorted(monthly.items())]


def daily_pnl(journal_data) -> dict[dt_date, float]:
    daily = defaultdict(float)
    for r in closed_trades(journal_data):
        daily[r[12].date()] += r[14]
    return dict(daily)


def risk_adjusted(journal_data, starting_capital: float, start_date: str | None) -> dict:
    """Sharpe, Sortino, volatility and annualized return from daily realized returns.

    Every weekday from the journal start to today counts as a period, so flat
    days dilute the mean like they do in real life. Returns None ratios until
    MIN_DAYS_FOR_RATIOS trading days have elapsed.
    """
    daily = daily_pnl(journal_data)
    first = dt_date.fromisoformat(start_date) if start_date else min(daily, default=None)
    result = {"sharpe": None, "sortino": None, "volatility": None,
              "days": 0, "ann_return": None}
    if first is None or starting_capital <= 0:
        return result

    days = [first + timedelta(d) for d in range((dt_date.today() - first).days + 1)]
    days = [d for d in days if d.weekday() < 5]
    result["days"] = len(days)
    if len(days) < MIN_DAYS_FOR_RATIOS:
        return result

    rets = [daily.get(d, 0.0) / starting_capital for d in days]
    mean = sum(rets) / len(rets)
    std = math.sqrt(sum((r - mean) ** 2 for r in rets) / (len(rets) - 1))
    downside = math.sqrt(sum(min(r, 0.0) ** 2 for r in rets) / len(rets))
    ann = math.sqrt(TRADING_DAYS)

    result["sharpe"] = mean / std * ann if std else None
    result["sortino"] = mean / downside * ann if downside else None
    result["volatility"] = std * ann
    result["ann_return"] = mean * TRADING_DAYS
    return result


def activity(journal_data, start_date: str | None) -> dict:
    """Overtrading signals: entries per active day and the busiest day."""
    entries = Counter(r[0].date() for r in journal_data[1:] if r[0] is not None)
    first = dt_date.fromisoformat(start_date) if start_date else min(entries, default=dt_date.today())
    return {
        "day_number": (dt_date.today() - first).days + 1,
        "avg_per_day": sum(entries.values()) / len(entries) if entries else 0.0,
        "max_per_day": max(entries.values(), default=0),
    }
