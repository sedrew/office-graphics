#!/bin/sh
# run.sh — refresh every cases/<g>/<c>/reference.json from PowerPoint (macOS).
#
#   sh packages/shapes/tests/powerpoint/run.sh      (bun run gen:shapes:reference)
#
# Builds _deck.pptm, opens it in PowerPoint, runs the DumpShapes macro, closes
# it without saving, imports the dump. Other open presentations are left alone.
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
OUT="$HOME/Library/Containers/com.microsoft.Powerpoint/Data"
python3 "$HERE/reference.py" deck
rm -f "$OUT/shapes-dump.tsv" "$OUT/shapes-freeform.pptm"
osascript <<APPLESCRIPT
with timeout of 600 seconds
  tell application "Microsoft PowerPoint"
    open POSIX file "$HERE/_deck.pptm"
    delay 3
    run VB macro macro name "DumpShapes"
    close presentation "_deck.pptm" saving no
  end tell
end timeout
APPLESCRIPT
python3 "$HERE/reference.py" import "$OUT"
