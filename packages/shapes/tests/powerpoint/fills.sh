#!/bin/sh
# fills.sh — PowerPoint references for fills: path gradients, linear options,
# picture fills + their 17 effects (macOS).
#
#   sh packages/shapes/tests/powerpoint/fills.sh   → packages/shapes/tests/.out/fills/{fills.pdf,pages/,png/}
#
# fills.py builds the deck; one PowerPoint run exports each shape as a PNG from
# its own renderer (ExportShapes.bas — no PDF colour profile) and saves the PDF.
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
OUT="$HERE/../.out/fills"
DATA="$HOME/Library/Containers/com.microsoft.Powerpoint/Data"
mkdir -p "$OUT"
python3 "$HERE/fills.py" deck "$OUT/fills.pptx"
python3 - "$OUT/fills.pptx" "$DATA/og-fills.pptm" "$HERE/ExportShapes.bas" <<'PY'
import sys, zipfile
from pyopenvba import PowerPointFile
src, out, bas = sys.argv[1:4]
a = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
m = b"application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
with zipfile.ZipFile(src) as zi, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        d = zi.read(it.filename)
        zo.writestr(it, d.replace(a, m) if it.filename == '[Content_Types].xml' else d)
with PowerPointFile(out) as pf:
    pf.add_vba_project().add_module('ExportShapes', open(bas, encoding='utf-8').read().split('\n', 1)[1])
    pf.save(out)
PY
rm -rf "$DATA/og-fills" "$DATA/og-fills.log" "$DATA/og-fills.pdf"
osascript <<APPLESCRIPT
with timeout of 300 seconds
  tell application "Microsoft PowerPoint"
    set n0 to count of presentations
    open POSIX file "$DATA/og-fills.pptm"
    repeat 60 times
      if (count of presentations) > n0 then exit repeat
      delay 1
    end repeat
    if (count of presentations) = n0 then error "PowerPoint did not open the deck"
    try
      run VB macro macro name "ExportShapes"
    end try
    save presentation "og-fills.pptm" in (POSIX file "$DATA/og-fills.pdf") as save as PDF
  end tell
end timeout
APPLESCRIPT
i=0; until [ -s "$DATA/og-fills.pdf" ] || [ $i -ge 120 ]; do sleep 1; i=$((i+1)); done
[ -s "$DATA/og-fills.pdf" ] || { echo "no PDF from PowerPoint"; exit 1; }
sleep 2
osascript -e 'tell application "Microsoft PowerPoint" to close presentation "og-fills.pptm" saving no'
mv "$DATA/og-fills.pdf" "$OUT/fills.pdf"
rm -rf "$OUT/png" && mv "$DATA/og-fills" "$OUT/png"
[ -s "$DATA/og-fills.log" ] && cat "$DATA/og-fills.log"
rm -f "$DATA/og-fills.pptm" "$DATA/og-fills.log"
rm -rf "$OUT/pages" && mkdir -p "$OUT/pages"
pdftoppm -r "${DPI:-288}" -png "$OUT/fills.pdf" "$OUT/pages/p"
echo "done: $(ls "$OUT/pages" | wc -l | tr -d ' ') pages, $(ls "$OUT/png" | wc -l | tr -d ' ') shape PNGs"
