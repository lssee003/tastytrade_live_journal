"""Plain data types shared by the fetcher, the journal store and the workbook.

No Excel or API types in here, so these map one-to-one onto the native app's models.
"""

from dataclasses import asdict, dataclass
from datetime import datetime

_DATE_FIELDS = ("entry_date", "expiry", "close_date")


def trade_key(entry_date: datetime, ticker: str, option: str | None) -> str:
    """Stable id for a trade: entry day + ticker (+ option contract).

    Entry price is left out because the API can average multiple fills slightly
    differently across runs. Partial closes of one entry share a key, and with
    it one journal entry.
    """
    key = f"{entry_date:%Y-%m-%d}|{ticker}"
    return f"{key}|{option}" if option else key


@dataclass
class Trade:
    """One FIFO-matched trade: an open position, or an entry matched to its close."""
    entry_date: datetime
    ticker: str                      # underlying symbol, for options too
    entry_price: float
    qty: int                         # negative for shorts
    option: str | None = None        # e.g. "Call $370.00"
    dte: int | None = None           # days from entry to expiry
    expiry: datetime | None = None
    close_date: datetime | None = None
    close_price: float | None = None
    pnl: float | None = None         # realized; ×100 for options
    settlement: str | None = None    # "exercised" / "assigned" option legs

    @property
    def key(self) -> str:
        return trade_key(self.entry_date, self.ticker, self.option)

    @property
    def is_open(self) -> bool:
        return self.close_date is None

    @property
    def is_closed(self) -> bool:
        return self.close_date is not None and self.pnl is not None

    def to_json(self) -> dict:
        d = asdict(self)
        for f in _DATE_FIELDS:
            if d[f] is not None:
                d[f] = d[f].isoformat()
        return d

    @classmethod
    def from_json(cls, d: dict) -> "Trade":
        d = dict(d)
        for f in _DATE_FIELDS:
            if d.get(f):
                d[f] = datetime.fromisoformat(d[f])
        return cls(**d)


@dataclass
class Snapshot:
    """Everything one refresh fetched, so the workbook can be rebuilt offline."""
    trades: list[Trade]
    account: dict                    # nlv (starting capital), current_nlv, cash, start_date
    stop_orders: dict[str, float]    # underlying → live stop price
    market: dict[str, dict]          # open symbol → yfinance quote
    fetched_at: str

    def to_json(self) -> dict:
        return {**asdict(self), "trades": [t.to_json() for t in self.trades]}

    @classmethod
    def from_json(cls, d: dict) -> "Snapshot":
        return cls(**{**d, "trades": [Trade.from_json(t) for t in d["trades"]]})
