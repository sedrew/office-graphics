#!/bin/sh
# compare.sh — PowerPoint's render of our DrawingML export vs our SVG render (macOS).
#
#   sh packages/shapes/tests/powerpoint/compare.sh   → packages/shapes/tests/.out/compare/compare.pdf
#
# compare.ts build → compare.py deck (python-pptx; preflight stops before
# PowerPoint on any avLst mismatch) → PowerPoint saves the deck as PDF →
# pdftoppm (2 px/pt) → compare.ts score → compare.py pdf.
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
OUT="$HERE/../.out/compare"
# PowerPoint is sandboxed: it reads and writes reliably only inside its container
DATA="$HOME/Library/Containers/com.microsoft.Powerpoint/Data"
bun --conditions=@office-graphics/source "$HERE/compare.ts" build
python3 "$HERE/compare.py" deck "$OUT"
cp "$OUT/compare.pptx" "$DATA/og-compare.pptx"
rm -f "$DATA/og-compare.pdf"
osascript <<APPLESCRIPT
with timeout of 900 seconds
  tell application "Microsoft PowerPoint"
    set n0 to count of presentations
    open POSIX file "$DATA/og-compare.pptx"
    repeat 60 times
      if (count of presentations) > n0 then exit repeat
      delay 1
    end repeat
    if (count of presentations) = n0 then error "PowerPoint did not open the deck"
    save presentation "og-compare.pptx" in (POSIX file "$DATA/og-compare.pdf") as save as PDF
  end tell
end timeout
APPLESCRIPT
i=0; until [ -s "$DATA/og-compare.pdf" ] || [ $i -ge 300 ]; do sleep 1; i=$((i+1)); done
[ -s "$DATA/og-compare.pdf" ] || { echo "no PDF from PowerPoint"; exit 1; }
sleep 3
osascript -e 'tell application "Microsoft PowerPoint" to close presentation "og-compare.pptx" saving no'
mv "$DATA/og-compare.pdf" "$OUT/pptx.pdf"
rm -f "$DATA/og-compare.pptx"
rm -rf "$OUT/pages" && mkdir -p "$OUT/pages"
pdftoppm -r 144 -png "$OUT/pptx.pdf" "$OUT/pages/p"
bun --conditions=@office-graphics/source "$HERE/compare.ts" score
python3 "$HERE/compare.py" pdf "$OUT"
