# CLAUDE.md

## Repo

Monorepo (`bun`, `packages/{core,charts,shapes}`), published to npm as
`@office-graphics/{core,charts,shapes}` (`dist/` only; `parity-analyze` and
`docs` are private). In the repo `exports` point at `src/` (no build needed
for tests, the docs site, scripts or `file:` consumers); `prepack` builds
`dist/` and `scripts/pack-manifest.mjs` swaps in the `publishConfig` dist
mapping + real versions for the tarball, `postpack` restores. Release steps
and `file:` usage: `CONTRIBUTING.md`; publishing is `.github/workflows/release.yml` on a `v<version>` tag (`scripts/release-check.mjs` guards).

- `core` — framework-agnostic math + geometry base, zero dependencies, renders
  nothing. Layers: `geometry/` (value→coordinate scales, bar/band subdivision,
  nice domains, tick lists, pie/arc + spline path math, radar polar geometry,
  box partitioning — moved here verbatim from `charts`); `math/` (units,
  vec/mat2d, arc center↔endpoint, cubic Bézier); `path/` (`PathCmd[]` contract,
  `PathBuilder`, ops, `toD`); `shape/` (DrawingML-style preset geometry —
  `guides` formula evaluator, `emitRoundedRectPath` with 5 corner profiles,
  `annularSector`, an essential preset table + `resolvePreset`; `fill.ts` —
  path-gradient / linear / picture-tile geometry and `a:blip` effect math,
  measured on PowerPoint); `effect/`
  (`a:effectLst` / `a:effectDag` model + math: shadows with perspective,
  20 preset shadows, glow, soft edge, blur, reflection, fill overlay —
  measured on PowerPoint); `color/` (DrawingML colour: the six colour
  elements, all 28 transforms, theme + colour map + `phClr`, preset / system
  colour tables — checked colour by colour against PowerPoint). `PathCmd` / `Pt` / `Box` / `Insets` are the
  shared contracts. A pptx-building engine can depend on `core` alone to
  compute layout.
- `charts` — SVG chart renderer for DrawingML-style charts (`ChartSpec` mirrors
  the chart XML part; output is self-contained SVG). Depends on `core`
  (`workspace:^`) for all geometry, and optionally on the peer `@vyaz/core` (rich-text
  mode, `createRichTextMeasure()`) in `measure/text.ts` only, for proportional
  text; `paint/` and `surface/` never import it. The peer is also a
  devDependency (from npm), so typecheck and tests work on a fresh clone. `computeChartLayout(spec, opts)` returns the layout as
  plain data (no SVG) for pptx-assembly consumers. Data labels share one
  pipeline (`paint/parts/{label-content,label-look,data-labels}.ts`) for bars,
  lines / scatter, areas, radar and per-point pie labels: `c:dLbl` overrides,
  `a:fld` fields / `strRef` / `c15:tx`, manual offsets + leader lines,
  `c15:layout` size, `c15:spPr` shapes (callout tails) — measured on PowerPoint.
  `animatable: true` wraps every mark in stable `<g data-og-role>` groups
  (`Surface.scope`, `paint/anim.ts`; DECISIONS 029) and `buildSteps(spec,
  mode)` gives PowerPoint's chart-build order; without it the output is byte
  for byte the plain one (`tests/anim/`).
- `shapes` — MS Office auto-shape geometry → SVG. `ShapeSpec` (preset +
  PowerPoint-style `adj` fractions + fill/stroke/effects) → `core/shape` →
  `PathCmd[]` → SVG, plus friendly builders (`roundedRect`, `squircle`,
  `donut`, `arrow`, …) and every effect: the shape once in `<defs>`, shadows /
  reflection as transformed `<use>` copies, glow / soft edge / blur / inner
  shadow / `effectDag` as `<filter>`s, `fillOverlay` via `mix-blend-mode`.
  `RenderOpts.effects: 'vector'` draws glow / outer / inner shadows without
  filters (stepped-outline `<mask>`s, `effect-vector.ts`, same matrices and
  extent) for svg-to-pdfkit / PDF; blur / soft edge / dag stay filters.
  Depends on `core`.
  `core/shape` covers **all 187** ECMA-376 presets plus three aliases
  (`snipRect`, `cube2`, `arc2` — written to DrawingML as `octagon`, `cube`,
  `arc`): 110 are evaluated from the standard's definitions (`DEF_DRIVEN`,
  generated `preset-defs-data.ts`), the rest are hand-built.
  `ResolvedShape.shades` carries 3-D face regions (cube / bevel / can) as
  `{ path, k }` (lightness multiplier), `details` stroke-only inner lines
  (a line callout's leader too — the SVG viewBox and `presetVisualBox`
  include them).
  `toDrawingML(spec)` is the native-object twin of the SVG render: preset +
  the full `avLst` (`presetAdjToOoxml`; PowerPoint rejects a partial list for
  presets with hidden guides), else `custGeom`; fill, line, and every effect.
  Fills: solid, linear (`scaled` / `tile` / `rotWithShape`), path gradients
  (`circle` / `rect` / `shape`), patterns, pictures (stretch / crop / tile +
  the 17 blip effects as an SVG filter — `hsl` / `tint` approximated by a
  fitted colour matrix) and `grpFill` (`RenderOpts.groupFill`); charts take
  the same paints except blip effects (`surface/paint-svg.ts`).

Commands:

- Typecheck: `bun run typecheck` · build: `bun run build`
- Full test suite: `bun run test` (core math + charts unit/golden + shapes unit/golden, incl. the shapes PowerPoint-geometry parity; `parity-analyze`'s own tests are `bun run test:parity`)
- Per package: `bun run test:core` · `bun run test:charts` · `bun run test:shapes`
- Golden cases: charts `bun run test:cases[:update]` · shapes `bun run test:shapes:cases[:update]`
- Shapes PowerPoint reference: `bun run gen:shapes:reference` (needs PowerPoint)
- Shapes export vs PowerPoint: `sh packages/shapes/tests/powerpoint/compare.sh` (needs PowerPoint) → `packages/shapes/tests/.out/compare/compare.pdf`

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

`packages/shapes/tests/` is the whole harness: `shapes.test.ts` (unit) +
`cases.test.ts` (golden) + `powerpoint/` (reference extraction).
`cases/<group>/<case>/` — `input.json` (`{ spec: ShapeSpec, opts?, minMatch? }`)
→ `expected.svg` (string gate) + `reference.json` (PowerPoint's outline).
`bun run test:shapes:cases[:update]`.

`reference.json` is vector geometry from PowerPoint itself: `bun run
gen:shapes:reference` (`powerpoint/run.sh`, macOS) builds `_deck.pptm`
(python-pptx, one preset per case, shape name = case id, +`DumpShapes.bas`),
runs the `DumpShapes` macro — dumps `AutoShapeType` + effective `Adjustments`,
converts every auto-shape to a freeform, saves a copy — and imports each
`a:custGeom` (paths with `fill`/`stroke` flags, pt in the nominal box). The
parity test renders it through our renderer as `spec.custom` with the case's
own paint, so only geometry differs: pixel match % + IoU / Chamfer / structural
flags, ranking in `tests/.out/parity-report.md`; gated when `minMatch` is set.
261 of 265 cases map (cornerStyle smooth/squircle/scoop/sharp have no preset).
Codegen from the ECMA-376 definitions lives in `packages/core/scripts/`
(`bun run gen:preset-defs`).

`compare.sh` checks the other direction — our DrawingML export. Every case
plus an `adj` sweep (non-default values for each preset with a guide mapping)
goes through `toDrawingML` into a deck (python-pptx builds the preset
geometry; a preflight stops before PowerPoint if our `avLst` names or values
differ from python-pptx's table), PowerPoint saves it as PDF, and each page is
pixel-matched against our SVG → `compare.pdf` (PowerPoint · ours · diff, worst
first). PowerPoint reads files reliably only inside its sandbox container, so
the deck is opened from there. Measured this way: glow = full colour for
`rad/2` past the edge then an erf falloff (σ ≈ `rad/6`); the inner shadow
darkens the edge `dir` points to; dash lengths include the line caps.
Shadows on any silhouette (`effects.sh deck3` ellipses, `deck4` other presets
+ custGeom): `algn` anchors on the silhouette's own bounds (turned: the turned
outline's bounds), not the shape box; the inner shadow's offset is mirrored /
turned with the shape, cast by the fill alone, the line drawn over it.
OOXML's `rotWithShape` defaults to true; ours to false — a DrawingML reader
must map an absent attribute to `true`.

Analyzer-surfaced bugs — FIXED:

1. ✅ per-axis `txPr` colour/size now applies to tick labels
   (`ResolvedValueAxis.tickLabel` / `ResolvedCategoryAxis.tickLabel`)
2. ✅ chart title: `Title.align` + `Title.layout {x,y}` (= `c:title/c:manualLayout`)

Remaining gaps (fidelity, not bugs):

- title glyphs differ when the spec font isn't available (e.g. "Helvetica Neue
  Thin" → Arial substitution)
- the test rasterizer (resvg + Unifont regular) does not synthesize bold /
  italic — the SVG carries them, PNG goldens show regular weight
- (resolved) legend `pos:'r'` band width and value gridlines past the right
  edge no longer reproduce on `column/stacked-column/full-slide-example`

PowerPoint probes beyond 3-D (`packages/charts/tests/three-d/`, same
`run.sh <set>` flow, macro ops in `To3D.bas`): `chartparts` / `styles`
(legend, title, chart area, `c:style`), `axes` (crossings, log, display units,
skips, date + multi-level categories), `labels` (data labels: `c:dLbl`, frames,
keys, names), `trend` (trendlines, error bars), `text` (rich title text).
Shapes: `packages/shapes/tests/powerpoint/lines.sh` (+ `lines-ours.ts`) — `a:ln` (dashes, compound, align, joins, arrow ends, gradient / pattern lines) and the 54 `pattFill` presets.
Coverage status lives in `SPEC-COVERAGE.md`.
