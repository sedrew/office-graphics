# tests/cases — golden corpus

One folder per case (same idea as `vyaz/packages/renderers/tests/cases/`), grouped
into category folders matching PowerPoint's own chart-type categories (and the
OOXML element each renders): `column/` (`c:barChart` `barDir="col"`), `bar/`
(`c:barChart` `barDir="bar"`), `pie/` (`c:pieChart` + `c:doughnutChart`), `line/`
(`c:lineChart`), `area/` (`c:areaChart`), `scatter/` (`c:scatterChart` +
`c:bubbleChart`), `radar/` (`c:radarChart`), `combo/` (multi-plot cartesian
charts). No `hierarchy/`/`statistical/`/`waterfall/`/`maps/` yet — those are
`cx:` chartEx types, a different OOXML schema this repo doesn't target.

```
<category>/<case>/
  input.json      { width, height, theme?, pngScale?, spec: ChartSpec, reference? }
  expected.svg     golden — exact string compare      (hard gate)
  expected.png     golden — resvg raster, looks-same  (hard gate, our own regression)
  reference.png    optional — a real PowerPoint/pptx export
  __diffs__/       generated, git-ignored: actual*.png, *-diff.png, reference-crop.png
```

The test runner (`cases.test.ts`) discovers cases recursively to arbitrary
depth (whichever folder holds `input.json` is a case), so a case's `name` in
test output is its full path under `cases/` (e.g. `bar/hbar-clustered`, or
`pie/doughnut/multi-ring/three-series` — see below) — this also keeps names
unique across categories.

## Deeper taxonomy (category / chart type / element / variant)

`pie/`, `column/` and `bar/` are restructured this way; `line/`, `area/`,
`scatter/`, `radar/`, `combo/` are still flat `<category>/<case>/` and are the
next candidates for the same treatment. The shape mirrors exactly
where you'd find the same thing in PowerPoint's own UI: Insert ▸ Chart
(category → chart type) and Chart Design ▸ Add Chart Element (element →
variant). `cases.test.ts`'s discovery is recursive to arbitrary depth, so
adding more levels never needs a code change — it's just folders.

```
<category>/<chart-type>/<element>/<variant>/
  input.json
  expected.svg
  expected.png
```

- **category** — PowerPoint's "Insert Chart" top-level groups: `column`,
  `bar`, `pie`, `line`, `area`, `scatter`, `radar`, `combo`.
- **chart-type** — the specific subtype within that category, e.g. under
  `pie/`: `pie` (2-D Pie, `c:pieChart`), `doughnut` (`c:doughnutChart`); under
  `column/`: `clustered-column`, `stacked-column`, `percent-stacked-column`;
  under `bar/`: `clustered-bar` (same three groupings, `barDir="bar"`). 3-D
  subtypes and `of-pie` (Pie of Pie / Bar of Pie, `c:ofPieChart`) aren't
  implemented, so no folders for them yet.
- **element** — one of the 11 items in PowerPoint's "Add Chart Element" menu
  (Chart Design tab): `axes`, `axis-titles`, `chart-title`, `data-labels`,
  `data-table`, `error-bars`, `gridlines`, `legend`, `lines`, `trendline`,
  `up-down-bars`. Not every element applies to every chart type — confirmed
  from the menu itself, which greys out inapplicable ones per chart type:
  pie/doughnut only really use `chart-title`, `data-labels`, `legend`,
  `lines` (leader lines); bar/column grey out `lines` and `up-down-bars`
  (those are line-chart-only) but use the rest. A few folders are **not**
  from that 11-item menu — they're properties of the chart type itself, not
  an add-on element, so they sit alongside the element folders rather than
  under one: `pie/doughnut/hole-size/`, `pie/doughnut/multi-ring/` (hole
  size, concentric rings), `*/clustered-*/series-fill/` (per-series/per-point
  fill — solid color or gradient).
- **variant** — one case per meaningfully-different configuration (e.g. under
  `data-labels/`: which fields show — category/value/percent). Group
  closely-related options into one `input.json` where that stays legible (as
  `bar/clustered-bar/series-fill/gradient-comparison` does for several bar
  params at once) rather than minting a folder per single dropdown option —
  only split further when a variant genuinely needs its own render to verify.
  A type with no standout element/property yet just gets a `basic/` variant.

Current tree:

```
pie/
  pie/
    data-labels/percent/              — pie, dLbls.showPercent, legend left
  doughnut/
    hole-size/center-text/            — holeSize 62 + centerText overlay
    multi-ring/three-series/          — 3 concentric rings (3 series)
    data-labels/category-and-percent/ — showCatName + showPercent, no legend
    legend/right/                     — legend only, no data labels
column/
  clustered-column/
    series-fill/custom-colors/        — per-series solid fill colors
    axis-titles/quarter-and-revenue/  — category + value axis titles
  stacked-column/
    basic/                            — plain 3-series stacked column
    full-slide-example/               — full styled slide (CLAUDE.md's 98.6%-parity case)
  percent-stacked-column/
    basic/                            — plain 100%-stacked column
bar/
  clustered-bar/
    data-labels/basic/                — showVal labels, legend bottom
    series-fill/gradient-comparison/  — flat + gradient series, overlap, outer frame
```

Sources: [Add Chart Element menu — Microsoft Support](https://support.microsoft.com/en-us/powerpoint/change-the-layout-or-style-of-a-chart), [Available chart types in Office — Microsoft Support](https://support.microsoft.com/en-us/excel/available-chart-types-in-office).

## Run

```bash
bun run test:cases            # verify
bun run test:cases:update     # (re)generate expected.svg + expected.png
```

## What each test does

1. **SVG snapshot** — `renderChartSVG(spec, {width,height,theme})` string-compared to `expected.svg`.
2. **PNG self-regression** — that SVG → PNG via `@resvg/resvg-js` (Arial pinned to the
   same TTFs the vyaz measurer uses → deterministic), `looks-same` vs `expected.png`.
   On mismatch writes `__diffs__/self-diff.png`.
3. **PowerPoint parity** *(only if `reference.png` exists — informational unless
   `reference.gate: true`)* — `input.json.reference.crop` = `[x,y,w,h]` fractions of
   `reference.png` isolating the chart; the crop and our render are matched to the
   same pixel size and `looks-same`d with a loose tolerance. Always writes
   `__diffs__/reference-diff.png` and logs the changed-area %.

## Adding a case

1. `mkdir tests/cases/<category>/<name>` and write `input.json` (a `ChartSpec` + size).
2. `bun run test:cases:update` to mint the goldens.
3. Eyeball `expected.svg` / `expected.png`; commit them.
4. Optional: drop a `reference.png` and set `reference.crop`.

Deriving `input.json` from a `.pptx`: unzip it, read `ppt/charts/chartN.xml`, map
`c:barChart`/`c:ser`/`c:cat`/`c:val`/`c:catAx`/`c:valAx`/`c:legend` onto the spec.
The chart's on-slide pixel box comes from `ppt/slides/slideN.xml`
`<p:graphicFrame>/<p:xfrm>` (EMU ÷ 12700 = pt) — that's `width`/`height`, and the
same offsets give `reference.crop` fractions against a full-slide PNG export.

## Fonts

`render-png.ts` pins macOS `Arial*.ttf`. On another OS set `CHART_TEST_FONTS`
(colon-separated TTF paths) or the PNG tests fall back to system fonts (less
deterministic) — a "(fonts NOT pinned)" note is logged.
