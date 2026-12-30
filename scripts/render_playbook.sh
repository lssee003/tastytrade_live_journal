#!/bin/sh
# Render the 3-stop playbook SVG to a 2x PNG for embedding in the Risk_Calc sheet.
# Requires Google Chrome. Run from anywhere: sh scripts/render_playbook.sh
set -e
DIR="$(cd "$(dirname "$0")/../assets" && pwd)"
CHROME="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
TMP="$(mktemp -d)"
printf '<html><body style="margin:0;background:#1B1B1E">%s</body></html>' \
  "$(cat "$DIR/three_stop_playbook.svg")" > "$TMP/page.html"
"$CHROME" --headless=new --disable-gpu --hide-scrollbars --force-device-scale-factor=2 \
  --window-size=860,560 --screenshot="$DIR/three_stop_playbook.png" "file://$TMP/page.html" 2>/dev/null
rm -rf "$TMP"
echo "wrote $DIR/three_stop_playbook.png"
