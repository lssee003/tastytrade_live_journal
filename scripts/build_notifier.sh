#!/bin/sh
# Build ~/Applications/Trade Journal.app — a tiny AppleScript applet that posts
# notifications, so banners carry the custom icon instead of Script Editor's.
# app/journaling/prompt.py writes logs/notify.txt then launches it. Clicking the banner
# relaunches the app with no message file, which opens the journal window.
# Requires Google Chrome. Run from anywhere: sh scripts/build_notifier.sh
set -e
DIR="$(cd "$(dirname "$0")" && pwd)"
ROOT="$(dirname "$DIR")"
ASSETS="$ROOT/assets"
MSG="$ROOT/logs/notify.txt"
PY="$ROOT/.venv/bin/python"
[ -x "$PY" ] || PY="$(command -v python3)"
APP="$HOME/Applications/Trade Journal.app"
CHROME="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
TMP="$(mktemp -d)"

# 1. Icon: SVG -> 1024px PNG -> .icns
printf '<html><body style="margin:0;background:transparent">%s</body></html>' \
  "$(cat "$ASSETS/notify_icon.svg")" > "$TMP/page.html"
"$CHROME" --headless=new --disable-gpu --hide-scrollbars --default-background-color=00000000 \
  --window-size=1024,1024 --screenshot="$TMP/icon.png" "file://$TMP/page.html" 2>/dev/null
mkdir "$TMP/icon.iconset"
for s in 16 32 128 256 512; do
  sips -z $s $s "$TMP/icon.png" --out "$TMP/icon.iconset/icon_${s}x${s}.png" >/dev/null
  d=$((s * 2))
  sips -z $d $d "$TMP/icon.png" --out "$TMP/icon.iconset/icon_${s}x${s}@2x.png" >/dev/null
done
iconutil -c icns "$TMP/icon.iconset" -o "$TMP/applet.icns"

# 2. Applet: post the banner from logs/notify.txt, or (on click) open the journal
cat > "$TMP/notifier.applescript" <<EOF
on run
	set msgFile to "$MSG"
	try
		set parts to paragraphs of (read POSIX file msgFile as «class utf8»)
	on error
		openJournal()
		return
	end try
	do shell script "rm -f " & quoted form of msgFile
	display notification (item 3 of parts) with title (item 1 of parts) subtitle (item 2 of parts) sound name (item 4 of parts)
	delay 1
end run

on reopen
	openJournal()
end reopen

on openJournal()
	do shell script "cd " & quoted form of "$ROOT" & " && " & quoted form of "$PY" & " main.py --journal >/dev/null 2>&1 &"
end openJournal
EOF
rm -rf "$APP"
mkdir -p "$HOME/Applications"
osacompile -o "$APP" "$TMP/notifier.applescript"
cp "$TMP/applet.icns" "$APP/Contents/Resources/applet.icns"
/usr/libexec/PlistBuddy -c "Add :CFBundleIdentifier string com.tastytrade.journal-notifier" "$APP/Contents/Info.plist"
/usr/libexec/PlistBuddy -c "Add :LSUIElement bool true" "$APP/Contents/Info.plist"
codesign --force --deep -s - "$APP"
touch "$APP"
cp "$TMP/icon.png" "$ASSETS/notify_icon.png"
rm -rf "$TMP"
echo "built $APP"
