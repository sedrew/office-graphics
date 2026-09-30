# core

The framework-agnostic math + geometry base for the `office-graphics`
workspace. Both `charts` and `shapes` build on it; it renders nothing itself.

```
structural spec / numbers ─▶ core ─▶ coordinates + PathCmd[]
```

`core` has **zero dependencies** and never imports a renderer, the DOM or a
font file. That is deliberate: a JS/TS engine that assembles `.pptx` can depend
on `core` alone to *compute layout* — plot area, axis gutters, tick positions,
legend box, shape outlines — without pulling in SVG output.

## Layers

| Dir | What | Status |
| --- | --- | --- |
| `geometry/` | linear/log/band scales, bar/column subdivision (`computeBars`), nice auto-domains, major/minor tick lists, pie/doughnut + spline path math, radar polar geometry, chart-box partitioning | **moved here from `charts` verbatim** |
| `math/` | units (EMU/pt/px, 60000ths of a degree), `vec2` / `mat2d`, elliptical-arc center↔endpoint conversion, bézier utilities | planned |
| `path/` | `PathCmd` builder, path ops (bbox, length, transform, flatten, reverse), `PathCmd[] → "d"` serializer | planned |
| `shape/` | DrawingML-style preset geometry: guide-formula evaluator, rounded-corner profiles (`arc` / `superellipse` / `smooth` / `snip` / `scoop`), annular sector, an essential preset table shared with `charts` | planned |
| `effect/` | shadow / glow / soft-edge model + math (`dir`/`dist` → `dx`/`dy`, `blurRad` → `stdDev`) — the SVG `<filter>` itself stays in the renderer | planned |

## Contract

`PathCmd` is the single path representation the whole workspace shares:

```ts
type PathCmd =
  | ['M', x, y]
  | ['L', x, y]
  | ['C', x1, y1, x2, y2, x, y]
  | ['A', rx, ry, rot, largeArc: 0 | 1, sweep: 0 | 1, x, y]
  | ['Z']
```

A Surface (SVG today, canvas / pdf later) serializes it; `core` only produces it.
