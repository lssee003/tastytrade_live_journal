#!/bin/sh
# Install the two launchd jobs for this checkout (macOS). Fills in the project
# path, so the plists in the repo never carry a personal one. Safe to re-run.
#   sh scripts/install_launchd.sh            install / update
#   sh scripts/install_launchd.sh uninstall  stop and remove
set -e
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
AGENTS="$HOME/Library/LaunchAgents"
[ "$1" = uninstall ] || [ -x "$ROOT/.venv/bin/python3" ] || { echo "No .venv found: create it first (see GETTING_STARTED.md)"; exit 1; }
mkdir -p "$AGENTS" "$ROOT/logs"
for job in stream refresh; do
  label="com.tastytrade.journal-$job"
  launchctl bootout "gui/$(id -u)/$label" 2>/dev/null || true
  if [ "$1" = uninstall ]; then
    rm -f "$AGENTS/$label.plist"; echo "removed $label"; continue
  fi
  sed "s|__PROJECT_DIR__|$ROOT|g" "$ROOT/launchd/$label.plist" > "$AGENTS/$label.plist"
  # bootout finishes in the background, so give the old job a moment to go
  launchctl bootstrap "gui/$(id -u)" "$AGENTS/$label.plist" 2>/dev/null ||
    { sleep 3; launchctl bootstrap "gui/$(id -u)" "$AGENTS/$label.plist"; }
  echo "installed $label"
done
