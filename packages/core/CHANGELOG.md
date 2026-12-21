# Changelog — @office-graphics/core

## 0.2.1 — 2026-12-21

No package changes; 0.2.0 was tagged but not published (a charts test
failed on CI). Use 0.2.1.

## 0.2.0 — 2026-12-21 — tagged, not published

No changes; versioned together with charts and shapes.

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

- `geometry` — scales (linear / log / band), bar / column subdivision, nice
  domains, tick lists, date slots, pie / doughnut / 3-D pie arcs, splines,
  radar geometry, chart-box partitioning, trendlines, 3-D view projection.
- `math` — units, `vec2` / `mat2d`, elliptical arcs, cubic Bézier.
- `path` — the `PathCmd[]` contract, `PathBuilder`, path ops, `toD` / `fromD`.
- `shape` — all 187 ECMA-376 preset geometries (110 evaluated from the
  standard's definitions, the rest hand-built) plus `snipRect` / `cube2` /
  `arc2` aliases; rounded-corner profiles; dashes, line ends, the 54 pattern
  presets, fill geometry (path gradients, tiles, `a:blip` effects).
- Preset guide / handle API: `presetAdjToOoxml`, `presetAdjFromOoxml`,
  `presetGuideSlots`, `HAND_BUILT_GUIDES` (read-only), `presetHandles`
  (`a:ahLst` with evaluated positions, `avIndex`, public `slot`); guide kind
  `deg` for definition-driven polar angles.
- `effect` — `a:effectLst` / `a:effectDag` model and math: shadows (incl. 20
  preset shadows and perspective), glow, soft edge, blur, reflection, fill
  overlay.
- `color` — the six DrawingML colour elements, all 28 transforms, theme +
  colour map + `phClr`, preset / system colour tables.

### Known limitations

- Polar handles use the shape centre as the pole (not verified in
  PowerPoint).
