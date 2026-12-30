"""Pure performance computations over Trades (no Excel, no I/O)."""

import logging
import math
from collections import Counter, defaultdict
from dataclasses import replace
from datetime import date as dt_date, datetime, timedelta

from app.core.models import Trade

log = logging.getLogger("journal")

TRADING_DAYS = 252
MIN_DAYS_FOR_RATIOS = 10   # Sharpe/Sortino are noise below this many trading days


def closed_trades(trades: list[Trade]) -> list[Trade]:
    return [t for t in trades if t.is_closed]


def round_trips(trades: list[Trade]) -> list[Trade]:
    """Fully closed entries, one Trade each: partial closes of an entry (same
    trade key) are summed, closing on the last exit at the size-weighted exit
    price. Entries with shares still open are left out — the trade isn't done."""
    groups: dict[str, list[Trade]] = defaultdict(list)
    for t in trades:
        groups[t.key].append(t)
    trips = []
    for rows in groups.values():
        if not all(t.is_closed for t in rows):
            continue
        qty = sum(t.qty for t in rows)
        trips.append(replace(
            rows[0], qty=qty, pnl=round(sum(t.pnl for t in rows), 2),
            close_date=max(t.close_date for t in rows),
            close_price=round(sum(t.close_price * t.qty for t in rows) / qty, 4) if qty else None,
            settlement=next((t.settlement for t in rows if t.settlement), None)))
    return trips


def kpis(trades: list[Trade]) -> dict:
    """Headline numbers. P&L counts every realized piece; win/loss counts,
    win rate, profit factor and payoff are per round trip."""
    trips = round_trips(trades)
    wins = [t.pnl for t in trips if t.pnl > 0]
    losses = [t.pnl for t in trips if t.pnl < 0]
    gross_win, gross_loss = sum(wins), abs(sum(losses))
    avg_win = gross_win / len(wins) if wins else 0.0
    avg_loss = gross_loss / len(losses) if losses else 0.0
    return {
        "total_pnl": round(sum(t.pnl for t in closed_trades(trades)), 2),
        "trades": len(trips),
        "wins": len(wins),
        "losses": len(losses),
        "breakeven": len(trips) - len(wins) - len(losses),
        "win_rate": len(wins) / len(trips) if trips else 0.0,
        "profit_factor": gross_win / gross_loss if gross_loss else 0.0,
        "payoff": avg_win / avg_loss if avg_loss else 0.0,
    }


def streaks(trades: list[Trade]) -> dict:
    """Current / max win and loss streaks over round trips, by final close."""
    closed = sorted(round_trips(trades), key=lambda t: t.close_date)
    max_win = max_loss = current = 0
    for t in closed:
        pnl = t.pnl
        if pnl > 0:
            current = current + 1 if current > 0 else 1
        elif pnl < 0:
            current = current - 1 if current < 0 else -1
        else:
            current = 0
        max_win = max(max_win, current)
        max_loss = min(max_loss, current)
    return {"current": current, "max_win": max_win, "max_loss": abs(max_loss)}


def equity_curve(trades: list[Trade], today: dt_date | None = None) -> list[tuple[str, float]]:
    """(date_label, cumulative realized P&L), one point per weekday from a $0
    baseline the trading day before the first close through today, so the
    x-axis is proportional to time and quiet stretches show as flat."""
    daily = daily_pnl(trades)
    if not daily:
        log.info("No closed trades — equity chart will be empty")
        return []
    day = _prev_weekday(min(daily))
    last = max(today or dt_date.today(), max(daily))
    points, cumulative = [], 0.0
    while day <= last:
        if day.weekday() < 5 or day in daily:   # a weekend close still gets its point
            cumulative += daily.get(day, 0.0)
            points.append((day.strftime("%d %b"), round(cumulative, 2)))
        day += timedelta(days=1)
    return points


def _prev_weekday(d: dt_date) -> dt_date:
    d -= timedelta(days=1)
    while d.weekday() >= 5:
        d -= timedelta(days=1)
    return d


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


def monthly_pnl(trades: list[Trade]) -> list[tuple[str, float]]:
    monthly = defaultdict(float)
    for t in closed_trades(trades):
        monthly[(t.close_date.year, t.close_date.month)] += t.pnl
    return [(datetime(y, m, 1).strftime("%b %y"), round(v, 2))
            for (y, m), v in sorted(monthly.items())]


def daily_pnl(trades: list[Trade]) -> dict[dt_date, float]:
    daily = defaultdict(float)
    for t in closed_trades(trades):
        daily[t.close_date.date()] += t.pnl
    return dict(daily)


def risk_adjusted(trades: list[Trade], starting_capital: float, start_date: str | None) -> dict:
    """Sharpe, Sortino, volatility and annualized return from daily realized returns.

    Every weekday from the journal start to today counts as a period, so flat
    days dilute the mean like they do in real life. Returns None ratios until
    MIN_DAYS_FOR_RATIOS trading days have elapsed.
    """
    daily = daily_pnl(trades)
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


def activity(trades: list[Trade], start_date: str | None) -> dict:
    """Overtrading signals: entries per active day and the busiest day."""
    entries = Counter(t.entry_date.date() for t in trades)
    first = dt_date.fromisoformat(start_date) if start_date else min(entries, default=dt_date.today())
    return {
        "day_number": (dt_date.today() - first).days + 1,
        "avg_per_day": sum(entries.values()) / len(entries) if entries else 0.0,
        "max_per_day": max(entries.values(), default=0),
    }
