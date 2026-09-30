# CLAUDE.md

## Repo

Monorepo (`bun`, `packages/{core,charts,shapes}`).

- `core` — framework-agnostic math + geometry base, zero dependencies, renders
  nothing. Layers: `geometry/` (value→coordinate scales, bar/band subdivision,
  nice domains, tick lists, pie/arc + spline path math, radar polar geometry,
  box partitioning — moved here verbatim from `charts`); `math/` (units,
  vec/mat2d, arc center↔endpoint, cubic Bézier); `path/` (`PathCmd[]` contract,
  `PathBuilder`, ops, `toD`); `shape/` (DrawingML-style preset geometry —
  `guides` formula evaluator, `emitRoundedRectPath` with 5 corner profiles,
  `annularSector`, an essential preset table + `resolvePreset`); `effect/`
  (shadow/glow model + math). `PathCmd` / `Pt` / `Box` / `Insets` are the
  shared contracts. A pptx-building engine can depend on `core` alone to
  compute layout.
- `charts` — SVG chart renderer for DrawingML-style charts (`ChartSpec` mirrors
  the chart XML part; output is self-contained SVG). Depends on `core`
  (`workspace:*`) for all geometry, and optionally on the peer `@vyaz/core` (rich-text
  mode, `createRichTextMeasure()`) in `measure/text.ts` only, for proportional
  text; `paint/` and `surface/` never import it. `computeChartLayout(spec, opts)` returns the layout as
  plain data (no SVG) for pptx-assembly consumers.
- `shapes` — MS Office auto-shape geometry → SVG. `ShapeSpec` (preset +
  PowerPoint-style `adj` fractions + fill/stroke/effects) → `core/shape` →
  `PathCmd[]` → SVG, plus friendly builders (`roundedRect`, `squircle`,
  `donut`, `arrow`, …) and effects as `<filter>`. Depends on `core`.
  `core/shape` covers **130 of ~187** `MSO_SHAPE` presets (rect family,
  polygons, stars 4–32, block arrows, arc family, the full flowchart set,
  cylinders, brackets/braces, cloud/wave/scroll/seal banners, wedge callouts,
  action-button frames+glyphs, math signs). `ResolvedShape.shades` carries 3-D
  face regions (cube / bevel / can) as `{ path, k }` (lightness multiplier).
  Remaining ~57: curved / bent arrows, gears≥9, leader-line callouts, and
  shapes whose inner detail lines need a stroking surface
  (`flowChartPredefinedProcess` / `InternalStorage` render as their silhouette).

Commands:

- Typecheck: `bun run typecheck` · build: `bun run build`
- Full test suite: `bun run test` (core math + charts unit/golden + shapes unit/golden)
- Per package: `bun run test:core` · `bun run test:charts` · `bun run test:shapes`
- Golden cases: charts `bun run test:cases[:update]` · shapes `bun run test:shapes:cases[:update]`

## Charts parity testing

`packages/charts/tests/cases/<case>/` is a golden corpus:
`input.json` (a `ChartSpec` + size) → `expected.svg` (string gate) + `expected.png`
(resvg raster, `looks-same` gate). `bun run test:cases` verifies,
`bun run test:cases:update` regenerates the goldens.

Generating the reference: `bun run gen:reference` runs
`packages/charts/tests/gen-reference.py` — **python-pptx** (the reference OOXML
implementation; PowerPoint opens it with no repair prompt — pptxgenjs 3.x/4.x
both emit schema-invalid chart XML). ONE full-slide chart per `input.json` +
`_manifest.json`. `ChartSpec → python-pptx` is the only library coupling; swap
it and only that file changes. Combo / multi-plot charts are skipped
(python-pptx has no native combo) — a roadmap gap, ~30%. Export the slides to
PNG, then `bun run import:reference <png-dir>` drops each into
`cases/<name>/reference.png` and sets `reference.crop`. Cases use **Unifont**
(`theme.fontFamily:"Unifont"`,
`packages/charts/tests/fixtures/unifont-17.0.05.otf`) — fixed-advance, no
hinting → text contributes ~nothing to the pixel diff when the export also uses
Unifont.

If a case has `reference.png` (a real PowerPoint export) it is cropped to the
chart via `reference.crop` and compared with `pixelmatch` → a **match %**
(`looks-same` gives pass/fail + regions but no score). Below
`reference.analyzeBelow` (default 99%) the **per-element diff analyzer**
(`packages/charts/tests/diff-analyze.ts`) runs: `renderChartSVG(spec,
{ debug: true })` emits `<g data-layer>` + per-element `id`/`data-*`; the
analyzer isolates each layer, then each element (`display="none"` on the rest,
re-raster), and scores its own painted-pixel mask vs the reference →
`analysis.md` with `match% · %ofDiff · shift(px) · ΔE · MOVED`. Debug
annotations are off by default with zero output/CPU change.

**Status:** harness works; `slide01-stacked-col` at **98.6%** pixel parity.

## Shapes golden corpus + parity

`packages/shapes/tests/cases/<case>/` — `input.json` (`{ spec: ShapeSpec, opts?, reference? }`)
→ `expected.svg` (string gate) + `expected.png` (resvg raster, `looks-same`).
`bun run test:shapes:cases[:update]`. 37 cases covering the five rect corner
profiles, per-corner rect presets, polygons, the arc family, gradient / dashed
styling, rotation and the shadow / glow `<filter>` paths.

PowerPoint parity mirrors the charts flow: `bun run gen:shapes:reference`
(`packages/shapes/tests/preset.py`, python-pptx) lays several preset
auto-shapes per slide on a 4×3 grid → `cases/_reference.pptx` +
`_manifest.json` (`{slide, case, box}` inches). Export the slides to PNG, then
`bun run import:shapes:reference <png-dir>` crops each shape's box into
`cases/<name>/reference.png`. When a case has `reference.png`, `cases.test.ts`
runs a `pixelmatch` parity `%` (informational unless `reference.gate`). Cases
with no PowerPoint equivalent (cornerStyle smooth/squircle/scoop, effects,
gradient, rotation, `snipRect`) are skipped by the generator — 27 of 37 map.

Analyzer-surfaced bugs — FIXED:

1. ✅ per-axis `txPr` colour/size now applies to tick labels
   (`ResolvedValueAxis.tickLabel` / `ResolvedCategoryAxis.tickLabel`)
2. ✅ chart title: `Title.align` + `Title.layout {x,y}` (= `c:title/c:manualLayout`)

Remaining gaps (fidelity, not bugs — need more work before this section is
finalised):

- title glyphs differ when the spec font isn't available (e.g. "Helvetica Neue
  Thin" → Arial substitution)
- legend `pos:'r'`: PowerPoint reserves a much wider right band; our block is
  sized to its own content — needs PowerPoint's legend-area heuristic
- value-axis gridlines extend ~70px past PowerPoint's right edge; fine-tune the
  plot-width / `crossBetween` interaction
