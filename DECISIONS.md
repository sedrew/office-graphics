# Decision log

Newest first. Each entry: what was decided, why, what else was on the table.

---

## 029 — Animation-ready SVG (`animatable`) + `buildSteps`

For slide animations (pptx build, HTML with Web Animations, odp) a chart or
shape must be addressable by series / point / background, in the order
PowerPoint reveals a chart build.

1. **Grouping through `Surface.scope`, not a second renderer.** Painters wrap
   each point / series part in `scope({ role, series, category, hints })`
   (via `paint/anim.ts`); an animatable `SvgSurface` turns that into
   `<g data-og-role>` and opens a `series` container around consecutive
   scopes of one series. `scope` is optional on `Surface`, and without
   `animatable` the surface does not have it, so the painters call `fn`
   directly: output and work are unchanged. *Alternative:* post-process the
   debug SVG (`data-series` on leaves) — rejected: most marks carried no
   meta, and a regex pass over SVG is fragile.
2. **Paint order wins over one-group-per-series.** Moving a series' labels
   into its marks group would put series 0's labels under series 1's bars
   (clustered / overlapping columns) — a visible change. So a series may
   have several `series` containers (marks, then labels; 3-D bars sorted
   back to front interleave series), each label its own `point` group with
   `data-series` / `data-category`. Selectors match all containers of a
   series. Checked: unwrapping the `data-og` groups gives the plain SVG
   byte for byte (every golden, every chart kind in the tests).
3. **Series index = position across all plots** of the spec (a combo's
   line after its bars), the order PowerPoint builds series in. Pie:
   the one series; doughnut: a series per ring.
4. **What is a point.** Bar / slice / marker / bubble with its data label
   and drop line. A line is a series part (`series-line`, one per unbroken
   run, with cumulative lengths per category), an area `series-area` (x per
   category); in a category build they are drawn up to the step's category
   (`drawTo`). Trendlines, error bars, bar series lines, a pie-of-pie's
   combined slice are `series-extra` (with the last category). High-low
   lines / up-down bars are `group-line` per category. A surface chart is
   one `plot`.
5. **Background** = chart area, plot frame, gridlines, axes, data table,
   title, legend (PowerPoint's "start by drawing the chart background",
   `animBg`, default on → step 0; `{ background: false }` → static).
6. **Hints:** bbox on every group; bars: the base edge's middle + grow
   direction; lines: lengths; areas: xs; 2-D slices: apex after explosion,
   angles (degrees clockwise from 12 o'clock), radii. Shapes: bbox without
   and with effects (clip to the latter), the box centre as the rotation /
   zoom origin (PowerPoint turns a shape about its own centre), rotation,
   flip. Shapes draws no text and no `grpSp`, so it has no `text` /
   `paragraph` groups.
7. **Not checked in PowerPoint:** the step order (series in spec order;
   points of a category across all series; lines growing per category) is
   PowerPoint's documented build semantics, not yet compared against a
   PowerPoint-saved `bldSub` / a recorded show. Stock series without markers
   draw nothing of their own, so their `series` steps are empty; the high-low
   lines / up-down bars come with the last series.

---

## 028 — PowerPoint chart parity pass (areas, bubbles, markers, bands, legend keys, labels, explosion) + preset guide / handle API

The first pass ran without PowerPoint (it did not answer AppleEvents); a
second pass probed it (16.x, macOS: python-pptx decks with synthetic data, a
VBA dump of the object model — plot / legend / title / axis / point / label
boxes — and the PDF export). Each decision says what it rests on;
**"not checked in PowerPoint"** marks what still rests on a hypothesis.

1. **Area outline.** No `a:ln` → no outline; with one (or a chart style's) the
   whole polygon is stroked, baseline included. `drawArea` keeps its legacy
   `lineWidth` top-edge stroke for direct callers (the chart passes 0 and
   `line`). *Basis:* PowerPoint PDF comparison; `area/area-stacked` reference
   moved slightly closer. *Alternative:* stroke only the top edge with
   `spPr.line` — rejected, PowerPoint outlines the polygon.
2. **Bubbles.** The series' resolved fill (alpha, gradient, `none`) and its
   `spPr.line` (0.75 pt default width — a shape outline, not a series line),
   `c:dPt` per point; no default outline. Largest diameter at `bubbleScale`
   100 = **3/13 × (min(outer plot w, h) + 12)** (`bubbleMaxDiameter`; the
   outer plot = the plot box with the axis-label gutters), checked on wide,
   tall and square plots (600×250, 250×380, 350×350, 180×380: `Point.Width`
   within 0.1 pt); bubble sizes do not move the axes. `BUBBLE_MAX_D` (0.245)
   stays exported, deprecated. **Bubble axes** autoscale from the data ±
   10 % of the largest magnitude, then the usual nice bounds, a zero floor
   given up when the padded minimum goes negative (`BUBBLE_AXIS_PAD`):
   46 of 48 measured axes match (`scatter/bubble` reference 85.8 → 98.3 %).
3. **Automatic markers / colours by `c:idx`.** Symbol and colour from the
   series' `c:idx` over the whole chart; in a combo a missing `idx` defaults
   to the running series number (it restarted at 0 per plot). The automatic
   marker is filled / outlined in the accent of `c:idx` even when the series
   has its own line / fill colour; `marker.line` is honoured. *Basis:*
   `line/line-basic` reference (green line, blue markers).
4. **Text bands and tick labels from the font's metrics** (`font-metrics.ts`,
   hhea ascent `a` / descent `d` / line gap of the files PowerPoint ships;
   unknown families fall back to Unifont's). Measured with Unifont,
   Calibri, Aptos, Arial and Times New Roman at 8–24 pt — the plot,
   legend, title and value-label x land within 0.1 pt:
   - legend row = `a + d`; title line = `a + d + gap` (Unifont 1.3), title
     band = line × size + 3; the top value label overhangs by half its
     `a + d` line, minus 6;
   - label unit `u = 5/6·a + 1/2·d` (Unifont 19/24): a category-label band
     is `u·fs` + (`u·fs − 4.5`); vertical-axis labels (value or category)
     start `u·fs` from the axis;
   - unrotated labels under a horizontal axis put their first baseline
     **5/3 · a · fs** below it (within 0.6 pt; we were up to 6.4 pt off);
   - tick marks (`none` / `out`) move no label.
   This replaces the first pass's GDI win-metrics guess, which PowerPoint
   disproved (Calibri titles are *shorter* than Unifont's). *Open:* the
   vertical centring of value-axis labels and legend text is off by ~1 pt
   for non-Unifont fonts (Unifont within 0.3); fonts outside the table
   (Corbel, Candara, Consolas …) use their hhea numbers unverified; a
   horizontal value axis picks denser steps than PowerPoint (0–50 by 5 vs
   by 10 at 538 pt).
5. **Legend keys.** Sharp squares (the 1 pt corner radius read as a dot at
   4.5–5.4 pt) in the series' own paint (gradient, outline; per point for
   pies); bubble series key a circle; a combo's line series keys line +
   marker. *Basis:* references (sharp, pixel-aligned squares; bubble
   circles). Our squares sit off the pixel grid, so per-case pixel match
   moves by ~25 px — accepted, the shape is right.
6. **inEnd / ctr / inBase bar labels.** The label's box — text + the default
   insets (3 pt across, 1.5 pt along; unframed labels too) — sits 3 pt
   inside the bar's end / base. A label that does not fit (`box + 2 × 3 pt
   > bar`) starts at the base and runs out past the end — for `inEnd` and,
   on clustered bars, `ctr`. Checked in PowerPoint on columns and bars,
   short and long labels: within 0.5 pt. *Not checked in PowerPoint:*
   stacked `ctr` (kept centred), `outEnd` gap (kept at 2 pt).
7. **Pie explosion.** `c:ser/c:explosion` shrinks the pie by 1 + that
   explosion (automatic or manual layout); a point's `dPt` explosion keeps
   the radius, and each is cut to the largest whole percent at which the
   pulled-out slice (apex + outer arc) stays inside the chart (100 / 200 /
   400 % all stop at 15 % against the top edge; 20 % on every slice gives
   9 / 10 / 15 %). Pies and doughnuts, automatic and manual layout: every
   slice's object-model box matches to 0.01 pt. The first pass's rule
   (keep the size, shrink only to fit; manual ÷ (1 + explosion)) is gone.
8. **`presetAdjFromOoxml` / `presetGuideSlots` / `HAND_BUILT_GUIDES`** public
   (core + shapes): the inverse of `presetAdjToOoxml` and the slot → guide
   table, so an ODF exporter needs no copy. New kind `deg` names the
   definition-driven polar angles. *Alternative:* export only the table —
   the inverse function avoids re-implementing the five conversions.
9. **`presetHandles(name, { w, h, adj })`** — `a:ahLst` with symbolic and
   evaluated position / ranges, `avIndex` (= ODF `$n`) and public `slot`.
   Data for hand-built presets is generated from the ECMA XML into
   `preset-handles-data.ts` (handles only, 43 presets). Polar pole = shape
   centre (LibreOffice's import) — *not checked in PowerPoint:* neither its
   object model nor its export exposes a handle's pole (only a manual drag
   would show it). Default box
   21600 × 21600 (ODF's default `draw:viewBox`).

---

## 027 — Shape IR is the source of truth; render targets → `shapes`

**Decision.** `resolvePreset(name)` now returns `{ ir, path, textRect, … }`.
`ir` is the declarative `Shape` (`rect` / `ellipse` / `polygon` / `arc` /
`path` / `group`); `path` is `shapeToPath(ir)`, kept for `PathCmd[]`-only
consumers. Render targets switch on `ir.kind` instead of re-deriving structure
from a flat path.

Package split:

- **`core`** keeps only the lowering: `shape/render/path.ts` (`shapeToPath`) +
  `shape/render/polygon.ts` (`shapeToPolygon` / `shapeToRings`). Zero output
  strings.
- **`shapes`** owns the encoders: **`shapes/src/render/svg.ts`**
  (`shapeToD`) + **`shapes/src/render/css.ts`** (`shapeToCss` — direct
  `switch`; `pathToCss` folded in as the `path`-node branch, still exported).
  Independent modules — importing `css` doesn't pull `svg`.
- **`shape/render/canvas.ts` deleted** (no canvas target for now).
- CSS example generators → `packages/shapes/examples/`.

Explicit IR from the helpers: rect family (`rectFamily` → `kind:'rect'` →
`border-radius`), `ellipse` / `ellipseShape` (→ `kind:'ellipse'`),
`regularPolygon` / `star` / `arrow` (→ `polygon`), `pie` / `donut` /
`blockArc` / `arc2` (→ `arc` with `cx,cy,rOuter,rInner,angles`).

**`irFromPath` at resolve** covers the rest without touching a single builder:
a straight-edged `PathCmd[]` is *unwrapped* (M/L → points, lossless) to
`polygon` (1 contour) or `group` of polygons (≥2, `evenodd`); anything with
`C` / `A` stays an opaque `path`. Done once here, not re-analysed per target.

IR kinds across 179 presets: **polygon 87 · path 48 · group 28 · rect 12 ·
arc 4 · ellipse 2**. The 48 `path` are genuine curves — `clip-path: path()` is
the right CSS for them anyway.

Gallery: **9 `border-radius`, 87 exact `polygon()`, 83 `path()`**. Golden
`expected.svg` unchanged (lowering identical). `core` 71 / `charts` 102 /
`shapes` 708 green.

Hand-migrating the 87 `polygon` builders to declare `polyR(...)` explicitly
would only skip the one-pass `irFromPath` unwrap — not worth 87 edits; can
trickle in.

---

## 026 — `pathToCss` + full CSS gallery

**Decision.** The CSS render target only reached the 11 Shape-IR seed shapes
(`shapeToCss(shape(name))`). Added **`pathToCss(cmds, w, h)`** to
`core/shape/render/css.ts` — a resolved `PathCmd[]` → `CssShape`:

- one straight-edged contour → exact, size-independent
  `clip-path: polygon(% %)`
- curves (`C` / `A`) or > 1 sub-path → `clip-path: path([evenodd, ]'<d>')`
  fallback, sized to `basis` w×h (holes kept via `evenodd`)

New `packages/core/examples/gen-css-all.ts` (`bun run gen:shapes:css`) bakes
every `PRESET_NAMES` entry into `css-all-shapes.html` — one `<div>` per shape,
no SVG/canvas. 179 shapes: **91 exact `polygon()`**, 88 `path()` fallback.

`gen-css-shapes.ts` / `css-shapes.html` (the 11-seed IR demo) stay — different
purpose (shows the `shape()` IR + border-radius/polygon/path decision).

`core` 80 / `charts` 102 / `shapes` 698 green.

---

## 025 — batch 6: the last 12 — every `python-pptx` preset now builds (177/177)

**Decision.** Implemented every remaining `prstGeom` `python-pptx` exposes:

- `accentBorderCallout3` — `lineCallout(i, 3, true)` (the `_1_/_2_` variants
  already existed).
- `gear9` — `gear6` refactored into shared `gearShape(i, n)`.
- `leftCircularArrow` / `leftRightCircularArrow` — `circularArrowShape(i, ends)`
  (`'r'` mirrored for left, `'lr'` = head at both ends).
- `funnel` — top ellipse rim + walls converging to a small bottom rim
  (+ a light top-rim `shade`).
- `leftRightRibbon` — symmetric banner, raised centre panel, notched ends.
- `lineInv` — DrawingML's degenerate diagonal line → a hairline filled ribbon
  corner-to-corner so it has area.
- `nonIsoscelesTrapezoid` — trapezoid with independent left / right top insets
  (`adj1` / `adj2`).
- `snip2SameRect` — `rectFamily` with the two top corners snipped.
- `plaqueTabs` / `squareTabs` — concave quarter-circle / square tabs in each
  corner (`cornerTabs` sibling).
- `swooshArrow` — a comet arrow: tapered band along a quadratic curve, thin
  tail → thick head + triangular tip.

Skipped: `funnel`/`gear9` etc. from the DrawingML spec's 187 that `python-pptx`
can't emit — 10 presets with no reference to compare against.

**Coverage now: 177 / 177.** `SHAPES.md` — every row has a `preset` and an
inline `ours` (`expected.svg`); `ref` fills in per shape as `reference.png`
crops are exported. `core` 80 / `charts` 102 / `shapes` **699** green.

Every new batch-4/5/6 builder is a plausible parametric approximation, **not
yet parity-tuned** — `fuzz.py` + the parity corpus drive that once the
PowerPoint references exist.

---

## 024 — batch 5: line callouts — every catalogued preset now builds (142/142)

**Decision.** Implemented the last 11 gaps — the `LINE_CALLOUT_*` family
(`callout1/2/3`, `borderCallout1/2/3`, `accentCallout1/2/3`,
`accentBorderCallout1/2`) via one `lineCallout(i, segs, accent)` helper:

- text box = a plain rect in the lower-right ~⅔ of the bounds.
- leader = a `segs`-segment polyline (1 straight / 2 one bend / 3 two bends)
  from the box to a point near the top-left corner, emitted as a **thin filled
  ribbon** (offset quads) so a fill-only surface still shows it — DrawingML
  strokes it.
- accent bar = a thin filled rect on the box's left edge (`accent` variants).
- "border" variants share the geometry; the border is a render-time `stroke`.

`borderCallout1/2/3` and `accentCallout1/2/3` map to their MSO shapes;
`accentBorderCallout` has only 1/2 (no `_3_` in `MSO_ENUM_NAMES`). `balloon`
resolves to `wedgeRoundRectCallout` (same `xml_value`).

**Result:** all **142** catalogued presets build in `core/shape/presets.ts`;
`SHAPES.md` shows 144/144 rows with a preset. `core` 80 / `charts` 102 /
`shapes` 581 green. Parametric fidelity of the callouts / batch-4 curves is
un-tuned — parity + `fuzz.py` drive that once references are exported.

**`packages/shapes/SHAPES.md`** — hand-maintained coverage checklist: 9 group
headers, one row per shape with `preset`, inline `ours` (`expected.svg`) + `ref`
(`reference.png`) thumbnails, and `[ ] form / [ ] fuzz / [ ] styles` boxes the
owner ticks. Regenerate rows only when adding shapes; keep the ticks.

---

## 023 — batch 4 presets: +26 shapes (renderer 105 → 131 of 142)

**Decision.** Hand-authored parametric builders in `core/shape/presets.ts` for
26 of the 37 catalogue gaps:

- action-button glyphs: `actionButtonBeginning` / `End` / `Return` / `Help` /
  `Document` / `Sound` / `Movie` (reuse `actionButton()` + glyph point sets).
- remaining arrow callouts: `leftArrowCallout` (mirror), `upArrowCallout` /
  `upDownArrowCallout` (transpose), `quadArrowCallout` (quad arms + centre box).
- block arrows: `bentUpArrow` (transposed `bentArrow`), `leftUpArrow`,
  `leftRightUpArrow` (2-/3-head polygons).
- curved arrows: `curvedRightArrow` / `Left` / `Up` / `Down` and `circularArrow`
  via a shared `curvedArrow()` (arc band sampled from `pAt` + triangular head).
- `cornerTabs`, `flowChartOfflineStorage`, `ellipseRibbon` / `ellipseRibbon2`
  (alias `ribbonShape`), `chartPlus` / `chartX` / `chartStar` (via
  `chartFrame()` — thin square ring + internal bars).

All resolve within the `core` bbox gate (`circularArrow` needed `rO` pulled in
by `0.75·t` to keep the head inside the box). `core` 80 / `charts` 102 /
`shapes` 570 green.

**Deferred (11):** the line-callout family (`callout1/2/3`, `borderCallout*`,
`accentCallout*`, `accentBorderCallout*`) — their geometry is a text box plus a
1–3 segment leader *line*; needs a stroking surface, not fill.

Parametric accuracy of the new curved / multi-head shapes is un-tuned (no
golden yet) — `fuzz.py` / parity will drive that once references are exported.

---

## 022 — one shared python deck builder (`_deck.py`)

**Decision.** `all-shapes.py`'s curated `SHAPE_RATIO` + full `MSO_ENUM_NAMES`
list, `gen-reference.py`'s `MAP` / `forward_adj` / `mappable` / `discover`, and
the grid math all move into **`packages/shapes/tests/_deck.py`**. The three
generators collapse to two thin scripts that import it:

- `preset.py` (`gen:shapes:reference`) — `cases/_reference.pptx` +
  `_manifest.json`; `--emit-catalog` also writes `tests/catalog/` (142
  `input.json`, `catalog.json`, `all_autoshapes.pptx`).
- `fuzz.py` (`fuzz:shapes:gen`) — the adj-sweep deck.

`all-shapes.py`, `gen-reference.py`, `fuzz-adj-reference.py` deleted.

**Canon settled** (the three decks disagreed — that was the "bug"): 16:9 slide
(13.333×7.5), 4×3 grid with 0.35 in cell padding, fill `#4472C4`, **no line**,
empty `<a:effectLst/>`. This is what the committed `cases/*/reference.png` were
cropped against, so the grid math is byte-identical to the old
`gen-reference.py` — existing crops stay valid. `all-shapes.py`'s 10×7.5 (4:3)
+ green outline survives only as the `line=` option for the human-facing
`all_autoshapes.pptx` index.

---

## 021 — `all-shapes.py` — full MSO_SHAPE catalogue

**Decision.** `packages/shapes/tests/all-shapes.py` (`bun run gen:shapes:catalog`)
emits, for **all 142** `MSO_SHAPE` presets python-pptx exposes:

- `tests/catalog/<group>/<case>/input.json` — a minimal `{ spec: { preset, w, h } }`
  per shape, `w`/`h` normalised to a 200 pt long side using a curated
  aspect-ratio table ( arrows 2:1, brackets ~0.39, flowchart 1.45, …).
- `tests/catalog/catalog.json` — manifest with `{ group, name, mso, preset, w,
  h, ratio, inCases, inRenderer }` per shape.
- `tests/catalog/all_autoshapes.pptx` — one template deck, 4×3 grid, solid
  fill + thin outline (a visual index of every preset).

`tests/catalog/` is **separate from `tests/cases/`** — the corpus tests never
touch it. It's the coverage map: 142 presets, **105** implemented in
`core/shape/presets.ts`, **102** with a `cases/` golden; 37 still unimplemented
(curved / bent-up arrows, circular-arrow, line callouts, the rest of the
action-button glyphs, corner-tabs).

Tracked (inputs + a presentation, per policy). Fixed the script to save the
deck under `tests/catalog/` instead of the repo root.

---

## 020 — `packages/shapes/tests/` de-duplicated against `parity-analyze`

**Decision.** `parity-analyze` is now the single home for the scoring engine;
`packages/shapes/tests/` keeps only the tests plus the thin shapes-specific
glue, and imports the engine (`"parity-analyze": "workspace:*"` devDep).

Removed (duplicated / superseded):

- `tests/shape-diff.ts` — byte-identical to `parity-analyze/src/shape-diff.ts`.
  `cases.test.ts` / `fit-adj.ts` / `fuzz-adj-report.ts` now
  `import { analyzeShapeDiff, formatShapeDiff } from '@office-graphics/parity-analyze'`.
- `tests/render-png.ts` — replaced by a 3-line local `svgToPng` over
  `renderSvg` + `encodePng` from `parity-analyze` (shapes carry no text, so no
  font pinning).
- `tests/parity-sheet.py` + the `parity:shapes:sheet` script — the old
  `_parity-sheet.png` montage, long superseded by `parity-report.md`.

Kept in `tests/` (glue that is coupled to `cases/` or to the preset→MSO map):
`smoke/shapes/cases.test.ts`, `gen-reference.py`, `import-reference.ts`,
`fuzz-adj-reference.py`, and the thin CLI wrappers `vectorize-reference.ts` /
`fit-adj.ts` / `fuzz-adj-{render,import,report}.ts`.

**Reports & diffs are not tracked.** They are regenerated every run from files
that *are* tracked (`input.json`, `expected.*`, `reference.png`) plus a
PowerPoint export. New homes, both git-ignored via `tests/.gitignore` (`.out/`):

- `tests/.out/parity-report.md` (was `tests/parity-report.md`, which had been
  committed — fixed). Its `![]` refs became `../cases/<case>/__diffs__/…`.
- `tests/fuzz/` — tracked `_fuzz.pptx` + `_fuzz_manifest.json`; everything the
  render/import/report steps produce goes to `tests/fuzz/.out/`
  (was the flat `tests/.fuzz/`).

The durable record of what the reports *found* stays where it belongs — this
log.

Verified: `typecheck` clean (4 pkgs), `test` green (core 80 / charts 102 /
shapes 544), full fuzz pipeline re-runs in the new layout.

---

## 019 — adj fuzz test (separate from the parity corpus)

**Decision.** New standalone fuzz harness for adjust-value geometry, in
`packages/shapes/tests/`:

- `fuzz-adj-reference.py` (`bun run fuzz:shapes:gen`) — reuses `gen-reference.py`'s
  `MAP` / `forward_adj` / `mappable`. Picks every preset whose golden case
  already clears a parity threshold (`FUZZ_MIN_PARITY`, default 98 %) **and**
  has a `frac` adjust slot. One ROW per preset = that preset swept across its
  first `frac` slot at **0 / 25 / 75 / 100 %**; 4 cells per row, 3 rows per
  slide (same grid as the parity generator). Other adj slots stay at the preset
  default → exactly one knob varies per row. Emits `.fuzz/_fuzz.pptx` +
  `_fuzz_manifest.json` (per-cell `{slide,row,col,preset,case,adjSlot,adjValue,box}`).
- `fuzz-adj-render.ts` (`fuzz:shapes:render`) — our SVG → `.fuzz/<preset>__aNNN.png`.
- `fuzz-adj-import.ts` (`fuzz:shapes:import <png-dir>`) — crops the exported
  slides → `.fuzz/<preset>__aNNN__ref.png`.

All artefacts land **flat** in `packages/shapes/tests/.fuzz/` (git-ignored) —
no per-shape subdirs, on purpose (one glance at the whole adjust range).

**PowerPoint-safety.** Only presets whose *first* adjust is a plain `frac` are
swept (drops `blockArc` `[ang,ang,frac]` — its slot-2 is ring thickness, and
0 there is a degenerate guide PowerPoint won't open). The nominal endpoints
stay 0 / 1 in the manifest (`adjValue`) but the value written to the deck and
rendered on our side (`adjValuePptx`) is pinned to `[0.02, 0.98]`, so no cell
hits a fully-collapsed shape and the deck opens without a repair prompt.

**Why.** The parity corpus checks geometry at *one* adj value per shape; this
checks the *guide formulas* hold across the whole 0→1 range against PowerPoint.
First run: 34 presets × 4 = 136 cells / 12 slides. Correctly surfaces clamp
behaviour (`roundRect` a075 ≡ a100, radius pinned at h/2) and degenerate ends
(`star5` a000 → inner radius 0).

**Not chosen:** folding this into `cases.test.ts`. It's a different question
(range correctness vs. point fidelity), needs its own PowerPoint export, and
produces ~4× the images — kept separate and flat.

**First real run** (`fuzz:shapes:import` on the exported slides, then
`fuzz:shapes:report` → `.fuzz/_fuzz-report.md`). Natural-sorted the slide PNGs
(`Слайд10` after `Слайд2`). 33 presets; clean across the whole range:
`cube, leftRightArrow, chevron, parallelogram, triangle, plaque, homePlate,
roundRect`. 15 cells are `PP-n/a` — PowerPoint renders nothing when an adj is
past the shape's own max (`CROSS`/`mathPlus` > 0.5, `upDownArrow` entirely,
several `*Rect` at 0). Genuine adj-mapping bugs the point-fidelity corpus
missed:

- **stars (all 5–16 pt)** — `star()` uses `adj` as the inner-radius ratio
  directly; DrawingML maps it through guide formulas, so area is ~0.5× ours at
  adj 0.25 and the curve only meets PowerPoint near the tuned default.
- **octagon / hexagon** — non-monotonic / unclamped past adj 0.5 (octagon
  area 1.83× at adj 1).
- **halfFrame** — thickness slope wrong (0.39× → 1.80× vs PowerPoint's flat).
- **mathMultiply / mathPlus / teardrop** — adj→dimension rate doesn't track.
- **snip1Rect / snip2DiagRect / round1Rect / round2*Rect** — clamp behaviour
  past 0.5 differs (IoU 0.77–0.96 at adj 0.75/1).

Left for a later pass — this entry is the punch list.

---

## 018 — Parity batch 3 + cross-check vs `packages/parity-analyze`

**Fixed** (match %, before → after), all hand-authored in `core/shape/presets.ts`
from analysis (`candidate.json`, row/column fill profiles, `shape-diff` flags):

- `mathPlus` 91 → 99 (glyph fills 73 % of the box, arm ratio 0.33, was 0.06 margin / 0.24)
- `mathDivide` 88 → 97 (bar was 0.11·h, should be ~0.24·h)
- `mathNotEqual` 85 → 93 (bars 0.13 → 0.20·h, gap 0.12 → 0.09·h)
- `flowChartMultidocument` 86 → 96 (stack offset was down-right, should be up-left; killed `MIRRORED`)
- `verticalScroll` / `horizontalScroll` 78 / 88 → 94 / 94 (body was edge-anchored → centred; curls repositioned; killed `SHIFTED` / `MIRRORED`)
- `flowChartMagneticDisk` 87 → 97 (`cylinderShape` 'v' — the decorative front-rim sub-path was cancelling fill area under nonzero winding; moved to `shades`)
- `noSmoking` 79 → 86 (clean `annularSector` ring + full-width bar; still ring-thin)
- `can` silhouette IoU 0.87 → **0.998** — but match % stuck at 85: PowerPoint's `MSO_SHAPE.CAN` reference has 3-D rim shading our flat `shades` tone doesn't match. Same bucket as `bevel` / action-button glyphs: geometry solved, raster-tone gap.

**Reverted:** `cylinderShape` 'h' cleanup — the front-rim sub-path there *adds*
fill (opposite winding outcome to 'v'), so removing it dropped `magneticDrum`
86 → 79. Restored verbatim.

**Corpus ≥ 99 %: 53 (session start) → 57 of 126.** `<92`: 33 → 24. Full suite
green (core 80 / charts 102 / shapes 544); `charts` untouched.

**Cross-check.** Ran the sibling `packages/parity-analyze` CLI (`analyze:parity
compare`) on all 126 cases against the in-house harness: mean Δ **−0.02 pp**,
median 0.00, 115/126 within 0.5 pp, 0 cases diverge > 2 pp, IoU + structural
flags identical everywhere. The two scorers agree; the small spread is the
in-house ±2 px registration that `parity-analyze` omits. Side-by-side written to
`packages/shapes/tests/parity-compare.md`. Caveat: `analyze:parity aggregate`
*overwrites* its `<report.md>` argument — run it against a throwaway path.

---

## 017 — `fit:adj` — advisory adj auto-fit (analysis tool #2)

**Decision.** New `bun run fit:adj [<case>]`
(`packages/shapes/tests/fit-adj.ts`, ANALYSIS ONLY, alongside
`vectorize:shapes`). For each case with a `reference.png` it finds the live
`adj` slots of the preset (a slot is live if changing it changes the rendered
path), then coordinate-descends each slot (11 steps × 2 passes) to maximise
silhouette IoU vs the PowerPoint export, and writes a git-ignored advisory
`cases/<g>/<n>/adj-fit.json` (`baseline` vs `best` adj + per-slot sweep).
"no live adj slots" is itself reported — it means the builder ignores its
adjustments.

`best.adj` is a **hint**: which knob, and roughly where its optimum sits. It's
fitted to one export and blind to every other case on the same builder, so it
is never auto-written — a human reads it and decides.

**First run found** (IoU, baseline → best): `leftRightArrow` 0.77 → 0.99
(head default was 0.25·ss, should be 0.5), `upDownArrow` 0.77 → 0.98 (inherits),
`sun` 0.67 → 0.89 (disc 0.42·R → 0.5·R), `star7` 0.96 → 0.99 (inner 0.66 →
0.70), `gear6` 0.93 → 0.95. All five applied by hand as new builder defaults.
66 of 126 cases have no adjustable geometry (correct for most flowchart nodes;
a real gap for the wedge callouts, whose tail is hardcoded).

Corpus ≥ 99 %: 55 → 57 of 126.

**Alternative considered:** feature #1 (localised XOR-region decomposition of
the silhouette diff). Deferred — auto-fit closes the tighter loop (tune → rerun
→ read) that was the bigger manual cost this session.

---

## 016 — Parity batch: 9 shapes fixed from analysis alone (no machine vision)

**Decision.** Fixed `arc2`, `bentArrow`, `gear6`, `leftBracket` / `rightBracket`
/ `bracketPair`, `leftBrace` / `rightBrace` / `bracePair`, `cloud` /
`cloudCallout` by hand-rewriting the parametric builders in
`core/shape/presets.ts`, driven only by the analysis outputs — `candidate.json`
outlines from `vectorize:shapes`, `shape-diff` flags, and numeric row/column
fill profiles from the reference PNGs. No rendered image was inspected visually
(deliberate test of the analysis tooling).

Results (match %, before → after):

| shape | before | after |
| --- | --- | --- |
| `arc2` | 73.4 (IoU 0.16) | 100.0 |
| `bracketPair` | 74.6 | 99.7 |
| `left/rightBracket` | 89.0 | 99.0 |
| `bentArrow` | 54.5 | 98.9 |
| `bracePair` | 53.9 | 98.8 |
| `left/rightBrace` | 70.8 | 97.4 |
| `gear6` | 69.7 | 96.8 |
| `cloud` | 75.8 | 90.4 |
| `cloudCallout` | 60.4 | 79.0 |

Corpus ≥ 99 %: 53 → 55 of 126. `core` 80 / `charts` 102 / `shapes` 544 green.

**What the analysis tooling got right.** The flags were enough to reconstruct
correct geometry blind: `AREA(0.52×)` → braces were half-width slivers, not
half-width *bars*; `ROTATED180` on `bentArrow` → shaft/arrowhead axis wrong;
`MIRRORED(flipV)` on `cloudCallout` → tail on the wrong side; `SHIFTED(±15,0)`
on the braces → bar on the wrong half. `candidate.json` + the numeric fill
profile per row pinned the actual proportions (bar thickness ≈ w/2, pinch tip
at ≈ 0.13w, bracket corner radius ≈ 0.083·ss, `arc` = a centre pie wedge not a
thin ring).

**Where it bit back (and self-corrected).** First `arc2` rewrite used the wrong
angle origin — `annularSector` is `0 = 12 o'clock` (per `annular.ts`), not
DrawingML's `0 = 3 o'clock`. The harness caught it instantly: IoU 0.000 +
`SHIFTED(-147,0)` + `MIRRORED(flipH)`. Fixed to `startAngle 0 → endAngle 90°`.
Lesson: trust the numeric convention in the code, don't assume DrawingML's.

**Still open (AREA, no vision):** `cloud` 0.91× and `cloudCallout` 0.77× — lobe
placement needs finer tuning but the `core` bbox test (120×80, +1px tol) caps
how far the arc bulges can be pushed. `gear6` MISALIGNED? at 96.8 — tooth phase
slightly off. Left for a later pass.

---

## 015 — Vectorizer is an ANALYSIS tool, not a preset source

**Decision.** `@neplex/vectorizer` (vtracer) is wired in as a
`packages/shapes` devDependency, used **only** to see the target geometry when
a shape is far off parity:

```
reference.png  ──▶  vectorize (polygon mode)  ──▶  candidate.svg  (raw outline, for eyeball / AI analysis)
   ──▶  parse + simplifyPath (RDP)  ──▶  normalise to the unit box
   ──▶  cases/<g>/<n>/candidate.json  (git-ignored, advisory)
```

`bun run vectorize:shapes` writes those candidates; nothing imports them. The
loop is: **trace → read the SVG (AI / eyeball) → hand-tune the parametric
builder → re-check parity**. `core` never contains a traced path — traced
outlines are polygonal, bound to one raster export, and not adjustable. When a
candidate shows a builder is wrong, the fix is a **hand-authored parametric
builder** in `core/shape/presets.ts` (as the owner did from sketches for
`lightningBolt`, `diagStripe`, `flowChartPunchedTape`).

**Rejected:** an earlier pass baked 44 candidates into
`core/src/shape/vectorized.ts` and overrode the builders (corpus jumped
53 → 73 ≥ 99 %). Reverted — it put machine-traced, export-specific,
non-parametric geometry into the zero-dep core. The `%` gain isn't worth that.

**On "should the LLM diff the SVGs instead of pixelmatch?"** No. The reference
is a PNG; two `d` strings that render identically look nothing alike; per-run
LLM cost over 126 cases is enormous and non-deterministic. pixelmatch +
`shape-diff` (µs, zero tokens, exact) does the diff; the LLM only reads the
flagged `reference-diff.png` to interpret *why*.

---

## 014 — Shape IR: a declarative core with independent render targets

**Checkpoint (state before this change).** `core/shape` is **130** imperative
preset builders — `Record<PresetName, (input) => ResolvedShape>` — each
producing `PathCmd[]` directly. Output is SVG-path-shaped (`M/L/C/A/Z`). Case
corpus: 126 golden + parity cases, 53 at ≥ 99 % vs a real PowerPoint export.
`shapes` renders SVG only; `charts` does not import `core/shape`. This is
tagged as the fallback if the IR direction stalls.

**Decision.** Introduce a declarative, serialisable **Shape IR** as the real
core, with **render targets as independent modules** that never import each
other, so a CSS-only consumer doesn't pull the canvas path:

```
core/shape/ir.ts            Shape = rect | ellipse | polygon | arc | path | group  (pure data)
core/shape/library.ts       shape(name, { w, h, adj }) → Shape   (the OOXML-name adapter)
core/shape/render/path.ts   shapeToPath(Shape) → PathCmd[]        (shared realiser)
core/shape/render/svg.ts    shapeToD / shapeToSvgPath             (→ path.ts + path/to-d)
core/shape/render/canvas.ts traceShape(sink, Shape)               (→ path.ts only)
core/shape/render/css.ts    shapeToCss(Shape) → border-radius | clip-path(polygon|path)
core/shape/render/polygon.ts shapeToPolygon(Shape, tol) → Vec2[]  (hit-test, shape-outside)
```

**Why.** The stated goal is a universal geometry lib (1:1 with PowerPoint) that
plugs into any renderer. Preset *names* aren't a format; `PathCmd[]` maps to
SVG/canvas but not CSS (`border-radius`, `clip-path: polygon()/path()`).
Structured kinds let `css` emit `border-radius` for a rounded rect and exact
`polygon()` for a star, falling back to `path()` only for real curves. 130
builders collapse toward ~6 kinds + parameter tables. Everything already built
(corner math, arc↔endpoint, parity corpus) stays.

**Migration.** Incremental and back-compat: `{ kind: 'path', d }` exists from
day one, so `library.shape()` can wrap existing `PathCmd[]`; `resolvePreset`
and the 126 cases are untouched. Lift `rect` / `polygon` / `arc` / `group` out
of the imperative builders as the `css` / `polygon` targets need them.

**Alternatives.** Keep the preset-function core and bolt a `toCss` onto
`ResolvedShape` — rejected: `ResolvedShape` is a flattened `PathCmd[]`, so
`toCss` could only ever emit `path()`, losing `border-radius` / `polygon()`.

---

## 013 — Preset catalogue batch 3: +71 shapes (59 → 130 of ~187)

**Decision.** Added every remaining preset that fits `poly` / arcs / cubics:
the full **flowchart** set (28), straight **block arrows** + arrow callouts
(10), **cylinders** (`can` + magnetic disk/drum), **brackets / braces** (6),
**cloud / wave / doubleWave / scroll / seal** banners (8), **wedge callouts**
(4), **action-button** frames + a few glyphs (5), `mathDivide` / `mathNotEqual`,
`gear6`, `foldedCorner`, `smileyFace`, `noSmoking`, `arc`. All have golden
SVG + PNG and an `MSO_SHAPE` mapping (`_reference.pptx` → 126 shapes / 11
slides). New case groups `flowchart/` `banner/` `callout/` `action/`.

**Left for a batch 4** (~57): curved / bent-with-radius arrows
(`curved*Arrow`, `circularArrow`, `bentUpArrow`, `leftUpArrow`,
`leftRightUpArrow`, `uturnArrow` is rough), `gear9`, `funnel`, the
leader-line callouts (`lineCallout*`, `borderCallout*`, `accentCallout*` —
need a stroke-only sub-element), the rest of the action-button glyphs, and
`irregular`/`chart*` odds. Shapes with **inner detail lines**
(`flowChartPredefinedProcess`, `flowChartInternalStorage`,
`flowChartSummingJunction`, `flowChartOr`, `flowChartSort`, `cube`/`bevel`
folds) emit those lines as open subpaths — invisible under a fill-only
Surface; a stroking Surface picks them up.

**Rough approximations flagged** (recognisable, not pixel-accurate — parity
against the export will rank them): `flowChartMultidocument`,
`bentArrow` (ROTATED180), `uturnArrow`, `ribbon`/`ribbon2` (thin),
`gear6`, `cloud`, the wedge callouts (tail proportions), action-button glyphs
(frame is exact; the glyph is a lighter-shade fill vs PowerPoint's outline
style), `bracketPair`/`bracePair`.

**Owner-supplied reference paths** land near-exact: `diagStripe` → 100 %,
`lightningBolt` → 99 %, `flowChartPunchedTape` → 98 %. The workflow for the
remaining sub-92 shapes: the owner sketches the outline, we normalise it into
the preset.

---

## 012 — Preset catalogue batch 2: +30 shapes (29 → 59), cases grouped

**Decision.** Added 30 presets that fit the existing primitives (`poly`,
`emitRoundedRectPath` corner profiles, `annularSector`, `regularPolygon`,
`star`): `octagon` `heptagon` `decagon` `dodecagon`; `star7/8/10/12/16/24/32`;
`plaque` (scoop corners) `snip1Rect` `frame` `halfFrame` `corner` `diagStripe`
`cube` `bevel` `lightningBolt` `heart` `sun` `moon` `teardrop`; `chord`
`pieWedge`; `mathPlus` `mathMinus` `mathMultiply` `mathEqual`. Each has a golden
(SVG + PNG) and an `MSO_SHAPE` mapping in `gen-reference.py`
(`_reference.pptx` → 56 shapes / 5 slides).

Test cases are now grouped one level deep — `cases/<group>/<name>/` — with
`rect` `basic` `star` `arc` `arrow` `math` `effect` `style` (and reserved
`flowchart` `callout` `banner`). Discovery in `cases.test.ts` and
`gen-reference.py` walks that one level; ids are `group/name` everywhere.

**Parity outcome (after PowerPoint export + several tuning rounds): 36 of 56
cases ≥ 99 %.** Still below 92 %, all fidelity (no structural flag):
`diag-stripe` (band geometry — needs the DrawingML formula), `bevel` (IoU 1.0 —
silhouette exact; the facet shade widths/lightness differ), `moon` / `sun`
(crescent / ray proportions), `math-plus` (arm thickness). `lightning-bolt`
uses the owner's hand-drawn path → 99.1 %.

**Face shading.** `cube` / `bevel` / `can` are 3-D: `ResolvedShape.shades` is a
list of `{ path, k }` regions painted over the base fill, `k` a lightness
multiplier. `renderShapeSVG` emits them as extra `<path fill>` (a shade of the
solid fill) — real parallelogram faces, not a filter. `cube` reaches 99.4 %.

**Not in this batch** (need freeform Bézier or a stroke-only sub-element):
`cloud`, ribbons, scrolls, waves, braces, `smileyFace`, explosions, every
`*Callout` with a leader line, action buttons, curved / bent arrows.

---

## 011 — Shape parity closed: 26/26 cases ≥ 97.6 % against PowerPoint

**Outcome.** After three export/measure cycles all mapped preset cases match a
real PowerPoint export: **24 of 26 at 99.5–100 %**, `right-arrow` 98.8 % and
`up-arrow` 98.5 % (geometry verified row-by-row — the shaft rasterises exactly
one device pixel wider than PowerPoint's at crop scale; resvg vs PowerPoint
edge rounding, not a shape defect). All 26 gated (`minMatch` 98–99 +
`structural: true`).

Two further adjustments landed after the first close:
- `hexagon` — PowerPoint's `hexagon` is **not regular**; the angled cut is
  ≈ 0.22·w, not 0.25·w. Dedicated builder → 97.6 → 99.9 %.
- parity test — register `ours` to the reference with a ±2 px integer
  translation before scoring (PowerPoint's slide-export crop isn't
  pixel-exact); the structural analysis still runs on the raw buffers. Lifted
  the whole cluster ~99.6 → 99.9 %.

**Fixes it forced out.**
- *core* `presets.ts`: `snipRoundRect` corners were H-mirrored;
  `chevron`/`homePlate`/`parallelogram`/`trapezoid`/`arrow` adjustments are a
  fraction of `min(w,h)` (DrawingML `*/ ss adj`), not of `w`; `arrow` rebuilt
  per-direction (head = `adj · min(w,h)`); `hexagon` is flat-top;
  `regularPolygon` + `star` fill the bbox; star inner ratios 0.42 / 0.38 / 0.58;
  `blockArc` sweeps start→end clockwise adding a full turn when `end ≤ start`
  (DrawingML never takes the short way) instead of letting `annularSector` swap.
- *generator* `gen-reference.py`: skip `fill:null` / `stroke` cases; `donut`
  adj = our hole-fraction → PowerPoint ring-thickness `(1 − v) · 0.5`;
  `pie` / `blockArc` angle adj = `((deg − 90) mod 360) · 0.6` — python-pptx's
  angle unit is degrees × 0.6 and its `pie`/`blockArc` adj clamps negatives to
  0, so normalise first.

**Method.** `shape-diff.ts` (fill IoU + contour Chamfer/Hausdorff + area ratio
+ structural flags: orientation probe, hole count, centroid shift) told
mirror-vs-fidelity apart where pixel-% could not (`snipRoundRect` was a bug at
98.8 %). Non-90° rotations it can only flag as `MISALIGNED?` — those were
confirmed from the stitched `_parity-sheet.png` by eye. Bitmap rotation in the
probe was tried and dropped (lossy NN resampling; the analyzer only ever sees
two rasters, by design).

---

## 010 — Shapes PowerPoint-parity harness: many shapes per slide, cropped per shape

**Decision.** Mirror charts' parity pipeline for `shapes`:
`gen-reference.py` (python-pptx) reads the golden `cases/*/input.json`, maps
each `spec` onto an `MSO_SHAPE`, lays **several shapes per slide** on a 4×3
grid, and writes `_reference.pptx` + `_manifest.json` (`{slide, case, box}` in
inches). The owner exports the slides to PNG in PowerPoint and sends them;
`import-reference.ts` crops each shape's `box` out of its slide PNG (via
`sharp`) into a tight `cases/<name>/reference.png`. `cases.test.ts` gains the
same PNG self-regression (`resvg` + `looks-same`) and pixelmatch parity `%`
that charts has. `packages/shapes` picks up the same test devDeps
(`@resvg/resvg-js`, `looks-same`, `pixelmatch`, `pngjs`, `sharp`); a local
`render-png.ts` (no font pinning — shapes carry no text).

**Why.** Reuses a proven pipeline. Many-per-slide keeps the export step to a
few slides; python-pptx gives exact EMU positions, so each crop rectangle is
exact, not eyeballed.

**Alternatives.**
- *One shape per slide (like charts).* Rejected — 27+ slides to export by hand;
  no upside now that crop boxes are exact.
- *Crop at test time from a full-slide PNG kept in each case dir.* Rejected —
  duplicates a big PNG into every case; cropping at import gives a tight
  `reference.png` and `crop = [0,0,1,1]`.
- *Per-element diff analyzer (charts `diff-analyze.ts`).* Not ported — it keys
  off charts' `debug` layer groups; a single-shape pixelmatch + `reference-diff.png`
  is enough here.

**Skipped for parity** (listed by `gen-reference.py`): `cornerStyle`
smooth/squircle/scoop/sharp (no PowerPoint equivalent), `effects`, gradient
fill, `rotation`, and presets with no `MSO_SHAPE` (`snipRect`). 27 of 37 cases
map.

---

## 009 — Geometry hygiene baked into `core/path`; stroke-offset explicitly deferred

**Decision.** Codify the common SVG-path pitfalls as invariants of `core/path`
(doc'd in `path/index.ts`): y-down always, closed regions always `Z`
(`ensureClosed` enforces), absolute commands only, cubic `C` / `A` only (never
`Q`), opposite winding for holes + an opt-in `fill-rule="evenodd"` on the
Surface (`ShapeSpec.fillRule`), serialise-time rounding (`toD`) plus a
command-list `roundPath`. Added `pointAtLength` (arc-length LUT),
`simplifyPolyline` (Ramer–Douglas–Peucker).

**Why.** The mistakes are cheap to prevent structurally and expensive to debug
later; the algorithms (arc-length param, RDP) are settled and small.

**Alternatives / deferred.**
- *True parallel-curve (stroke) offset of cubic Béziers.* Not attempted — no
  exact form exists; Tiller–Hanson / Yang–Huang / Levien (kurbo) approximations
  are a TODO. Callers that need a thick outline use SVG `stroke` for now.
- *Bézier curve fitting (Schneider / kurbo `fit_to_bezpath`).* Out of scope
  until something produces dense point clouds to fit.
- Refs: W3C SVG "Paths" §9; Pomax "A Primer on Bézier Curves"; Raph Levien
  blog / kurbo; svgpathtools.

---

## 008 — Layout-as-data is a first-class output: `computeChartLayout(spec, opts)`

**Decision.** `charts` exports `computeChartLayout(spec, opts) → LayoutDump`
alongside `renderChartSVG`. It runs the same resolve + paint pipeline and
returns the plot area, axis domain / ticks / tick coordinates, category
anchors, legend / title boxes and bar rects as plain data — the seam for a
pptx-assembly engine that wants to place native chart parts, not an SVG.

**Why.** The stated purpose of the library is two-pronged: render Office-looking
graphics *and* let JS/TS pptx builders compute layout for seamless integration.
That second use needs a render-free data path.

**Alternatives.**
- *Leave it as the `{ debug: true }` side effect of `renderChartSVG`.* Rejected — it should be a named, documented entry point.
- *Add a null Surface so it skips building the SVG string.* Deferred (TODO in the doc); today it renders and discards. Correct, just not yet optimal.

---

## 007 — `charts` marks NOT rewired onto `core/shape` in this pass

**Decision.** `core/shape` primitives (`emitRoundedRectPath`, `annularSector`,
preset table) are added but `charts/src/paint/marks/{bar,pie,line}.ts` keep
their existing hand-rolled path math for now.

**Why.** `slide01-stacked-col` sits at 98.6% pixel parity against a real
PowerPoint export. Re-plumbing bar/slice path emission risks sub-pixel drift
that would burn the golden budget with no user-visible gain. The primitives are
additive; marks can adopt them one at a time, each behind its own golden
re-verification.

**Alternatives.**
- *Rewire now* — one code path for rounded rects everywhere. Rejected: parity risk now, low payoff.
- *Rewire bar only* (its rounded-corner story is the weakest). Deferred to a focused follow-up.

---

## 006 — `shapes` input is a friendly struct with PowerPoint defaults, not raw DrawingML

**Decision.** `shapes` public API takes ergonomic specs
(`roundedRect({ w, h, radius?, corners?, cornerStyle? })`, `donut({ w, h, hole? })`,
…) whose omitted values default to PowerPoint's (`roundRect` adj
`16667/100000·min(w,h)`, doughnut hole `0.5`, …). A lower-level
`shape({ preset, w, h, adj })` escape hatch maps straight onto
`core/shape/resolve`.

**Why.** Mirrors how `charts` takes a `ChartSpec` (a *struct*, not chart XML).
No XML parser in the hot path; the OOXML mapping is a future layer on top.

**Alternatives.**
- *Parse `prstGeom` XML directly.* Deferred — belongs above `core`, not in it.
- *Neutral defaults (radius 0, hole 0).* Rejected: the point is Office-looking output out of the box.

---

## 005 — Effects (shadow / glow / reflection) modelled in `core`, rasterised in the renderer

**Decision.** `core/effect` holds the effect *model* + the *math*
(`dir`/`dist` → `dx`/`dy`, `blurRad` → SVG `stdDev = blurRad / 2`). The
`<filter>` element itself is built in `shapes` (`effect-svg.ts`), never in
`core`. Effects never touch `PathCmd[]`.

**Why.** Same boundary as the rest of `core`: it computes, the Surface paints.
A canvas backend would map the same resolved numbers onto
`shadowBlur`/`shadowOffset*`.

**Alternatives.**
- *Emit `<filter>` strings from `core`.* Rejected — puts SVG in the pure layer.
- *Skip effects for v1.* Rejected — drop shadow is table-stakes for "looks like Office".

---

## 004 — Rounded corners: one primitive, five profiles, `arc`/`snip`/`scoop`/`smooth` implemented now

**Decision.** `core/shape/corner.ts` exposes
`emitRoundedRectPath(w, h, [tl, tr, br, bl])` where each corner is
`{ profile, radius, n?, smoothing? }` and
`profile ∈ 'arc' | 'snip' | 'scoop' | 'superellipse' | 'smooth'`.
`arc` (PowerPoint quarter-circle), `snip` (straight chamfer), `scoop` (concave
arc) and `smooth` (Figma/iOS-style Bézier corner smoothing, `smoothing ∈ [0,1]`)
ship now; `superellipse` (true Lamé squircle) is in the type but falls back to
`arc` with a TODO. CSS `border-radius` overlap-shrink clamp is applied.

**Why.** This axis (profile × per-corner × radius) covers PowerPoint's
`roundRect` / `round1Rect` / `round2SameRect` / `round2DiagRect` / `snip*Rect`
*and* the macOS squircle look from a single function — the payoff of doing the
geometry properly. `smooth` is closed-form and well-documented; `superellipse`
needs a Bézier fit pass and can wait.

**Alternatives.**
- *Only PowerPoint `arc`.* Rejected — the "2 corner designs" (macOS vs PP) was an explicit requirement.
- *`superellipse` now too.* Deferred — extra fitting code, `smooth` already gives the rounded-continuous look.
- *`<rect rx>` for the arc case.* Rejected — a Surface may special-case it, but the model always emits path (morph/dash/canvas parity).
- *Byte-exact `figma-squircle` port for `smooth`.* Not done — our `smooth` is an
  independent construction (central shrunk arc + two tangent-matched cubic
  easings, `KB = 0.5`) that collapses to `arc` at s = 0 and visibly softens the
  curvature ramp as s → 1. A pixel-exact Figma match, if ever needed, is a
  follow-up.

**Science.** Corner κ (curvature): `arc` is G1 (tangent-continuous, curvature
jumps 0→1/r); `smooth`/`superellipse` aim for G2 (curvature-continuous) — that
is the visible difference. `smooth` splits the corner into a shrunk central
arc plus two Bézier "easing" segments that spread the curvature ~`(1+s)·r`
along each edge. Refs: ECMA-376 §20.1.9 (preset geometry + guide grammar);
SVG 1.1 Appendix F.6 (arc endpoint↔center); CSS Backgrounds §5.1 (radius
clamp); Lamé / superellipse (Piet Hein); `figma-squircle` / Nate Parrott
(smooth-corner closed form).

---

## 003 — `PathCmd` stays defined in `core/geometry/types.ts`; `core/path` re-exports it

**Decision.** The canonical `PathCmd` union is left where the verbatim move put
it (`core/geometry/types.ts`). `core/path/types.ts` re-exports it.

**Why.** Minimise churn and golden-parity risk from moving a widely-imported
type. `path/` and `geometry/` are siblings; where the type physically sits is
cosmetic.

**Alternatives.**
- *Move `PathCmd` to `core/path/types.ts`, geometry re-exports.* Marginally cleaner layering, not worth re-touching ~40 import sites and the verbatim-moved file.

---

## 002 — `core` is the shared math base; geometry moved out of `charts` verbatim

**Decision.** New `packages/core` (workspace `core`, zero deps, renders
nothing). `charts/src/geometry/*` moved into `core/src/geometry/*` byte-for-byte;
`charts` now `import`s `core/geometry/*.js` and depends on `core` via
`workspace:*`. Planned `core` layers: `math/`, `path/`, `shape/`, `effect/`.

**Why.** `shapes` needs the same arc/Bézier/transform/partition math `charts`
already has — one home, not a copy. And a pptx-assembly engine can then depend
on `core` alone to *compute layout* without pulling in a renderer.

**Alternatives.**
- *Leave geometry in `charts`, have `shapes` depend on `charts`.* Rejected — `shapes` would inherit the SVG renderer and text-measurement machinery.
- *Duplicate the math into `shapes`.* Rejected — drift.
- *tsconfig paths / vite alias instead of a real package.* Rejected — `workspace:*` is the idiomatic bun-monorepo wiring and needs no per-tool config.

---

## 001 — `@vyaz/core` is an optional peer dependency of `charts` (rich-text mode)

**Decision.** `@vyaz/core` is declared in `charts` `peerDependencies` with
`peerDependenciesMeta.optional`. It is loaded lazily by
`createRichTextMeasure()` (`measure/text.ts`, the only importer) for real
proportional text layout. Default measurement is `mockMeasure`; rich-text mode is
opt-in, like echarts' SSR mode. No `file:` link is committed.

**Why.** Real font-metric layout is needed for parity work and precise output,
but most consumers (and geometry-only pptx engines) shouldn't have to install it.

**Alternatives.**
- *Hard `dependencies` entry.* Rejected — forces every consumer to install it.
- *Reimplement a minimal fontkit measurer in `core`.* Rejected — large surface, golden-parity risk.
- *Mock measurement only.* Rejected — parity harness would lose its point.
