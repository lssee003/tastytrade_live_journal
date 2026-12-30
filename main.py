#!/usr/bin/env python3
"""Tastytrade Live Trade Journal — CLI entry point."""

import argparse
import asyncio
import logging
import sys

import httpx

from app.core.settings import LIVE_JOURNAL_FILE, load_config, create_session, setup_logging

log = logging.getLogger("journal")


async def refresh(sandbox: bool = False, rebuild: bool = False):
    """One-shot refresh: fetch, snapshot, rebuild the workbook, prompt for journaling."""
    from app.refresh import refresh as run_refresh

    config = load_config()

    if rebuild and LIVE_JOURNAL_FILE.exists():
        LIVE_JOURNAL_FILE.unlink()
        log.info("Deleted %s for rebuild", LIVE_JOURNAL_FILE)

    try:
        await run_refresh(create_session(config, is_sandbox=sandbox), config)
    except httpx.TransportError as e:
        log.warning("Network unavailable (%s) — skipping this refresh", type(e).__name__)
        sys.exit(1)
    except Exception as e:
        log.error("Tastytrade API failed: %s: %s", type(e).__name__, e)
        log.error("If this persists, re-run get_token.py or check config/config.json")
        sys.exit(1)


def main():
    parser = argparse.ArgumentParser(description="Tastytrade Live Trade Journal")
    parser.add_argument("--sandbox", action="store_true",
                        help="Use Tastytrade sandbox/certification environment")
    parser.add_argument("--rebuild", action="store_true",
                        help="Delete the workbook and regenerate it (journal entries are kept)")
    parser.add_argument("--journal", action="store_true",
                        help="Open the journal form for every unjournaled trade (ignores snoozes)")
    parser.add_argument("--stream", action="store_true",
                        help="Stay connected and refresh as orders fill (runs until stopped)")
    parser.add_argument("--dry-run", action="store_true",
                        help="With --stream: log order events only, never refresh")
    args = parser.parse_args()
    setup_logging()

    if args.journal:
        from app.journaling.prompt import journal_backlog
        journal_backlog()
    elif args.stream:
        from app.broker import stream
        try:
            asyncio.run(stream.run(sandbox=args.sandbox, dry_run=args.dry_run))
        except KeyboardInterrupt:
            log.info("Streaming stopped")
    else:
        asyncio.run(refresh(sandbox=args.sandbox, rebuild=args.rebuild))


if __name__ == "__main__":
    main()
