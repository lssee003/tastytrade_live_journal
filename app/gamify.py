"""Journal gamification: XP per entry, levels, badges and a journaling streak.

The streak counts trades, not days — you don't trade every day, so quiet days
never break it. Every trade journaled extends it; skipping one resets it.

State lives in logs/journal_stats.json. The scoring rewards the behaviours
that keep a journal honest: setting a stop, writing an after-action review,
and above all journaling losing trades (double XP).
"""

import json
from pathlib import Path

_STATS_FILE = Path(__file__).resolve().parent.parent / "logs" / "journal_stats.json"

# field → base XP. "aar" only applies to closed trades.
FIELD_XP = {
    "strategy": 10,
    "rationale": 15,
    "stars": 5,
    "sl": 20,
    "notes": 10,
    "aar": 20,
}
# Optional fields still earn XP but don't count toward grade / full card.
OPTIONAL_FIELDS = {"notes"}
FULL_CARD_BONUS = 25
LOSS_MULTIPLIER = 2

LEVELS = [
    (0, "Rookie"),
    (100, "Note Taker"),
    (250, "Apprentice"),
    (500, "Disciplined"),
    (900, "Process Trader"),
    (1400, "Risk Manager"),
    (2000, "Edge Hunter"),
    (3000, "Professional"),
    (4500, "Market Wizard"),
    (6500, "Legend"),
]

BADGES = {
    "FIRST_ENTRY":  ("First Entry",   "Journaled your first trade"),
    "FULL_CARD":    ("Full Card",     "Filled every field on a trade"),
    "HONEST_LOSS":  ("Honest Loss",   "Journaled a losing trade with an after-action review"),
    "IRON_WILL":    ("Iron Will",     "Journaled 10 losing trades"),
    "STOP_SNIPER":  ("Stop Sniper",   "Logged a stop on 10 trades"),
    "ON_FIRE":      ("On Fire",       "Journaled 10 trades in a row"),
    "UNBREAKABLE":  ("Unbreakable",   "Journaled 50 trades in a row"),
    "CENTURION":    ("Centurion",     "100 trades journaled"),
}


def applicable_fields(is_closed: bool) -> list[str]:
    """Fields that make up the grade (optional fields excluded)."""
    return [f for f in FIELD_XP
            if f not in OPTIONAL_FIELDS and (is_closed or f != "aar")]


def score_entry(filled: set[str], is_closed: bool, is_loss: bool) -> dict:
    """XP and grade for one journal card. `filled` = names of non-empty fields."""
    fields = applicable_fields(is_closed)
    done = [f for f in fields if f in filled]
    completeness = len(done) / len(fields)
    xp = sum(FIELD_XP[f] for f in done) + sum(FIELD_XP[f] for f in OPTIONAL_FIELDS & filled)
    full = len(done) == len(fields)
    if full:
        xp += FULL_CARD_BONUS
    if is_loss:
        xp *= LOSS_MULTIPLIER
    return {
        "xp": xp,
        "completeness": completeness,
        "grade": _grade(completeness),
        "full": full,
    }


def _grade(completeness: float) -> str:
    for threshold, grade in ((1.0, "S"), (0.8, "A"), (0.6, "B"), (0.4, "C")):
        if completeness >= threshold:
            return grade
    return "D"


def level_for(xp: int) -> dict:
    """Current level, its title, and progress toward the next one."""
    idx = max(i for i, (floor, _) in enumerate(LEVELS) if xp >= floor)
    floor, title = LEVELS[idx]
    nxt = LEVELS[idx + 1][0] if idx + 1 < len(LEVELS) else None
    progress = 1.0 if nxt is None else (xp - floor) / (nxt - floor)
    return {"level": idx + 1, "title": title, "floor": floor, "next": nxt, "progress": progress}


def load_stats() -> dict:
    stats = {"xp": 0, "entries": 0, "losses_journaled": 0, "stops_logged": 0,
             "full_cards": 0, "streak": None, "best_streak": 0, "badges": []}
    if _STATS_FILE.exists():
        try:
            stats.update(json.loads(_STATS_FILE.read_text()))
        except Exception:
            pass
    if stats["streak"] is None:  # pre-trade-streak stats file: no skip history, start from entries
        stats["streak"] = stats["entries"]
        stats["best_streak"] = max(stats["best_streak"], stats["streak"])
    stats.pop("days", None)
    return stats


def _save_stats(stats: dict):
    _STATS_FILE.parent.mkdir(exist_ok=True)
    _STATS_FILE.write_text(json.dumps(stats, indent=2))


def streak(stats: dict) -> int:
    """Trades journaled in a row since the last skip."""
    return stats.get("streak") or 0


def record_session(cards: list[dict], skipped: int) -> dict:
    """Persist a finished prompt session and return a summary for the UI.

    cards: [{"xp", "full", "is_loss", "has_sl", "has_aar"}] for each saved trade.
    Saved trades extend the streak; any skip (or closing with trades left) resets it.
    """
    stats = load_stats()
    before = level_for(stats["xp"])

    gained = sum(c["xp"] for c in cards)
    stats["xp"] += gained
    stats["entries"] += len(cards)
    stats["full_cards"] += sum(c["full"] for c in cards)
    stats["stops_logged"] += sum(c["has_sl"] for c in cards)
    stats["losses_journaled"] += sum(c["is_loss"] for c in cards)

    stats["streak"] = 0 if skipped else stats["streak"] + len(cards)
    stats["best_streak"] = max(stats["best_streak"], stats["streak"])

    current_streak = streak(stats)
    earned = {
        "FIRST_ENTRY": stats["entries"] >= 1,
        "FULL_CARD": stats["full_cards"] >= 1,
        "HONEST_LOSS": any(c["is_loss"] and c["has_aar"] for c in cards),
        "IRON_WILL": stats["losses_journaled"] >= 10,
        "STOP_SNIPER": stats["stops_logged"] >= 10,
        "ON_FIRE": current_streak >= 10,
        "UNBREAKABLE": current_streak >= 50,
        "CENTURION": stats["entries"] >= 100,
    }
    new_badges = [b for b, ok in earned.items() if ok and b not in stats["badges"]]
    stats["badges"].extend(new_badges)
    _save_stats(stats)

    after = level_for(stats["xp"])
    return {
        "gained": gained,
        "xp": stats["xp"],
        "level": after,
        "leveled_up": after["level"] > before["level"],
        "streak": current_streak,
        "new_badges": [BADGES[b] for b in new_badges],
        "skipped": skipped,
    }
