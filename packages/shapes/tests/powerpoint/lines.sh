#!/bin/sh
# lines.sh — PowerPoint references for line properties + pattern fills (macOS).
#
#   sh packages/shapes/tests/powerpoint/lines.sh   → packages/shapes/tests/.out/lines/{lines.pdf,pages/}
#
# lines.py builds the probe deck (python-pptx + hand-written a:ln XML) inside
# PowerPoint's sandbox container; PowerPoint saves it as PDF (no macros, one run).
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
OUT="$HERE/../.out/lines"
DATA="$HOME/Library/Containers/com.microsoft.Powerpoint/Data"
mkdir -p "$OUT"
python3 "$HERE/lines.py" deck "$OUT/lines.pptx"
cp "$OUT/lines.pptx" "$DATA/og-lines.pptx"
rm -f "$DATA/og-lines.pdf"
osascript <<APPLESCRIPT
with timeout of 300 seconds
  tell application "Microsoft PowerPoint"
    set n0 to count of presentations
    open POSIX file "$DATA/og-lines.pptx"
    repeat 60 times
      if (count of presentations) > n0 then exit repeat
      delay 1
    end repeat
    if (count of presentations) = n0 then error "PowerPoint did not open the deck"
    save presentation "og-lines.pptx" in (POSIX file "$DATA/og-lines.pdf") as save as PDF
  end tell
end timeout
APPLESCRIPT
i=0; until [ -s "$DATA/og-lines.pdf" ] || [ $i -ge 120 ]; do sleep 1; i=$((i+1)); done
[ -s "$DATA/og-lines.pdf" ] || { echo "no PDF from PowerPoint"; exit 1; }
sleep 2
osascript -e 'tell application "Microsoft PowerPoint" to close presentation "og-lines.pptx" saving no'
mv "$DATA/og-lines.pdf" "$OUT/lines.pdf"
rm -f "$DATA/og-lines.pptx"
rm -rf "$OUT/pages" && mkdir -p "$OUT/pages"
pdftoppm -r "${DPI:-288}" -png "$OUT/lines.pdf" "$OUT/pages/p"
echo "done: $(ls "$OUT/pages" | wc -l | tr -d ' ') pages"
