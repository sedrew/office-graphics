# shapes

MS Office auto-shape geometry rendered to SVG / path data. The shape-side twin
of `charts`: a `ShapeSpec` struct in, a self-contained SVG string out.

```
ShapeSpec ─▶ core/shape (resolvePreset / emitRoundedRectPath / annularSector)
          ─▶ PathCmd[]  ─▶ core/path/to-d  ─▶ <svg><path d="…"/></svg>
```

No OOXML parsing — `ShapeSpec` is a *struct*, the same relationship `charts`
has with `ChartSpec`. Field names and defaults track PowerPoint.

## Use

```ts
import { renderShapeSVG, roundedRect, squircle, donut } from '@office-graphics/shapes'

// PowerPoint-default rounded rectangle (radius = 1/6 of the short side)
renderShapeSVG(roundedRect({ w: 200, h: 120 })).svg

// macOS / Figma continuous-corner look
renderShapeSVG(squircle({ w: 200, h: 120, radius: 28 })).svg

// drop shadow
renderShapeSVG(roundedRect({
  w: 160, h: 100, radius: 20,
  effects: [{ kind: 'outerShadow', blurRad: 10, dist: 6, dir: 55, color: '#000', alpha: 0.35 }],
})).svg
```

Bring your own surface — these never touch SVG, so a pptx-assembly or canvas
consumer can use them for layout only:

```ts
import { resolveGeometry, toPath } from '@office-graphics/shapes'
const { path, textRect, effects } = resolveGeometry(spec)
```

## Corner styles (rect family)

| `cornerStyle` | Geometry | Notes |
| --- | --- | --- |
| `round` (default) | quarter-circle | PowerPoint `roundRect`. G1. |
| `snip` | straight chamfer | PowerPoint `snipRect`. G0. |
| `scoop` | concave quarter-circle | PowerPoint `round1Rect` dish. |
| `smooth` | Bézier corner smoothing (`cornerSmoothing`, default 0.6) | Figma / iOS look. G2-ish. |
| `squircle` | `smooth` at smoothing 1 | heaviest continuous corner. |
| `sharp` | none | forces radius 0. |

`corners: { tl?, tr?, br?, bl? }` selects which corners round; the builder picks
the matching preset (`roundRect` / `round1Rect` / `round2SameRect` /
`round2DiagRect`) so the `adj` semantics stay intact for a future OOXML mapping.

## Presets

Friendly builders: `rect` `roundedRect` `squircle` `ellipse` `triangle`
`chevron` `arrow` `donut` `pie` `star` `polygon`.

The lower-level `resolvePreset(name, { w, h, adj, corner })` (re-exported from
`core/shape`) covers the rest of the essential table — `PRESET_NAMES` lists
them. The full ~187-preset OOXML catalogue is a future layer here.

## Effects

`core/effect` models shadow / glow / soft-edge / reflection and does the math
(`dir`/`dist` → `dx`/`dy`, `blurRad` → `stdDev = blurRad/2`); `effect-svg.ts`
turns the resolved numbers into a `<filter>`. Implemented: outer shadow(s),
inner shadow, glow. `softEdge` / `reflection` are modelled but not yet emitted.

## Test

```bash
bun run test:shapes
```
