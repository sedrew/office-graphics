# Changelog — @office-graphics/shapes

## 0.2.1 — 2026-12-21

No package changes; 0.2.0 was tagged but not published (a charts test
failed on CI). Use 0.2.1.

## 0.2.0 — 2026-12-21 — tagged, not published

New: animation-ready SVG (minor bump for 0.x).

- `renderShapeSVG(…, { animatable: true, name })`: the drawing in
  `<g data-og-role="shape">` › `<g data-og-role="body">` with bbox (with /
  without effects), rotation-origin and flip hints; `RenderResult.anim`.
  Output without the option is unchanged byte for byte.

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

## 0.1.0 — tagged, not published

First public release (see 0.1.1).

- `renderShapeSVG(spec)` — `ShapeSpec` (any of the 187 presets + aliases,
  adjust values, rotation / flips, custom geometry) → self-contained SVG.
- Friendly builders: `rect`, `roundedRect`, `squircle`, `ellipse`, `triangle`,
  `chevron`, `arrow`, `donut`, `pie`, `star`, `polygon`; corner styles
  `round` / `snip` / `scoop` / `smooth` / `squircle` / `sharp`.
- Fills: solid, linear and path gradients, 54 patterns, pictures (stretch /
  crop / tile + 17 `a:blip` effects), group fill.
- Lines: preset / custom dashes, compound lines, alignment, joins, caps,
  arrow ends, gradient / pattern lines.
- Effects: outer / inner / preset shadows, glow, soft edge, blur, reflection,
  fill overlay, `effectDag`; `RenderOpts.effects: 'vector'` for filter-free
  glow and shadows (PDF pipelines).
- `toDrawingML(spec)` — the native DrawingML twin of the render (preset + full
  `a:avLst`, or `a:custGeom`; fill, line, effects).
- `resolveGeometry` / `toPath` / `textRectOf` — geometry without SVG;
  `shapeToCss` / `pathToCss` — CSS targets.
- Re-exports the preset guide / handle API from core: `presetAdjToOoxml`,
  `presetAdjFromOoxml`, `presetGuideSlots`, `HAND_BUILT_GUIDES`,
  `presetHandles`.

### Known limitations

- Polar handles use the shape centre as the pole (not verified in
  PowerPoint).
- Blur, soft edge and `effectDag` are always SVG filters.
