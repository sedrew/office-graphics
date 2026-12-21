# Changelog — @office-graphics/charts

## 0.2.1 — 2026-12-21

No package changes; 0.2.0 was tagged but not published (a charts test
failed on CI). Use 0.2.1.

## 0.2.0 — 2026-12-21 — tagged, not published

New: animation-ready SVG (minor bump for 0.x).

- `renderChartSVG(…, { animatable: true })`: animation-ready SVG — stable
  `data-og-role` groups (background parts, series containers, points, series
  lines / areas) with geometry hints, and `groups` returned as data. Output
  without the option is unchanged byte for byte.
- `buildSteps(spec, 'whole' | 'series' | 'category')`: PowerPoint's chart
  build order as selectors over those groups.
- `Surface.scope` (optional): the grouping hook custom surfaces may implement.
- Fix: a zero-value bar / column gets its data label ("0", "0%") at the
  baseline, as in Office; a number format with an empty zero section
  (`0;-0;;`) still hides it.
- Fix: `buildSteps(…, 'series')` on a stock chart: series that draw nothing
  (no line, no marker) get no empty step; the last series' step carries the
  high-low lines and up/down bars.

## 0.1.2 — 2026-12-19

Use this version: same contents as 0.1.1, published with correct registry
metadata. 0.1.1 is deprecated — it was published from the package directory
with npm, so its registry metadata pointed at `src/` and depended on
`@office-graphics/core@workspace:^`, which npm and bun cannot install (the
tarball itself was correct).

- Packages refuse `npm publish` from their directory (`prepublishOnly`
  guard); releases publish the packed tarball.

## 0.1.1 — 2026-12-19

First release published to npm. The package contents are those of 0.1.0
below: 0.1.0 was tagged but never published, because its release run failed
in CI (a charts golden test depended on a font installed only locally).

- Tests: charts golden cases rendered with a font installed only locally
  (Roboto, macOS Arial) are skipped where that font is missing.

## 0.1.0 — tagged, not published

First public release (see 0.1.1).

- `renderChartSVG(spec, opts)` — `ChartSpec` (a mirror of the OOXML chart
  part) → self-contained SVG; `computeChartLayout(spec, opts)` → the layout as
  plain data (plot area, axis ticks and coordinates, legend / title boxes,
  bar rects).
- Chart types: column / bar (clustered, stacked, 100 %; 3-D), line, area
  (2-D / 3-D), pie, multi-ring doughnut, pie-of-pie / bar-of-pie, 3-D pie,
  scatter, bubble, radar, stock, surface; combo charts with a secondary axis.
- Axes: category, value, date, log, display units, crossings, multi-level
  categories. Data labels with `c:dLbl` overrides, fields, leader lines and
  callout shapes; trendlines, error bars, data tables; theme colours,
  gradient / pattern / picture fills.
- PowerPoint parity pass (measured on PowerPoint 16.x):
  - text bands and tick labels from each font's `hhea` metrics —
    `fontMetrics`, `fontLineHeight`, `registerFontMetrics`, `labelUnit`,
    `titleLine`;
  - legend keys in the series' own paint: `LegendEntry.fill` / `.line`
    (gradient, outline), `.round` for bubble series;
  - bubbles: series fill / outline, per-point `ScatterSeries.dPt`, PowerPoint's
    largest-bubble size and bubble-axis autoscale;
  - area outlines, automatic markers / colours by `c:idx`, `inEnd` / `ctr` /
    `inBase` bar labels, pie explosion.
- Optional peer `@vyaz/core` (≥ 0.7) for proportional text:
  `createRichTextMeasure()`.

### Known limitations

- Value-axis tick labels and legend text are vertically off by ~1 pt for
  fonts other than Unifont.
- A horizontal value axis picks denser steps than PowerPoint (0–50 by 5 where
  PowerPoint uses 10).
- Stacked-bar `ctr` labels and the `outEnd` label gap are not yet measured in
  PowerPoint.
- Fonts outside the built-in metrics table use their `hhea` numbers
  unverified.
