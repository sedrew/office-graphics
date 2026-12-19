# @office-graphics/shapes

MS Office auto-shapes rendered to SVG (or CSS), and exported back to
DrawingML. A `ShapeSpec` — preset name + PowerPoint-style adjust values +
fill / line / effects — in, a self-contained SVG string out.

```sh
npm i @office-graphics/shapes
```

ESM-only, TypeScript declarations included, Node ≥ 18 / browsers / Bun / Deno.
Depends on [`@office-graphics/core`](https://www.npmjs.com/package/@office-graphics/core).

## Quick start

```ts
import { renderShapeSVG, roundedRect, squircle, star, type ShapeSpec } from '@office-graphics/shapes'

// PowerPoint-default rounded rectangle (radius = 1/6 of the short side)
renderShapeSVG(roundedRect({ w: 200, h: 120 })).svg

// macOS / Figma continuous-corner look
renderShapeSVG(squircle({ w: 200, h: 120, radius: 28 })).svg

// any of the 187 presets, with adjust values, fill, line and a drop shadow
const spec: ShapeSpec = {
  preset: 'rightArrow',
  w: 240,
  h: 120,
  adj: [0.5, 0.5],
  fill: { type: 'linearGradient', angle: 90, stops: [{ offset: 0, color: '#4472C4' }, { offset: 1, color: '#1F3864' }] },
  stroke: { color: '#1F3864', width: 1.5 },
  effects: [{ kind: 'outerShadow', blurRad: 10, dist: 6, dir: 45, color: '#000', alpha: 0.35 }],
}
const { svg } = renderShapeSVG(spec)

renderShapeSVG(star({ w: 120, h: 120 })).svg
```

### Geometry only

These never touch SVG, so a pptx-assembly or canvas consumer can use them for
layout:

```ts
import { resolveGeometry, toPath, roundedRect } from '@office-graphics/shapes'

const geom = resolveGeometry(roundedRect({ w: 200, h: 120 }))
geom.path      // PathCmd[]
geom.textRect  // the text box, shape-local
```

### Back to DrawingML

`toDrawingML(spec)` is the native-object twin of the SVG render: preset + the
full `a:avLst` (or `a:custGeom`), fill, line and every effect, as a plain
object ready to serialise into a slide.

```ts
import { toDrawingML, roundedRect } from '@office-graphics/shapes'

const sp = toDrawingML(roundedRect({ w: 200, h: 120, radius: 20 }))
```

## Features

- **Presets** — all 187 ECMA-376 presets plus `snipRect` / `cube2` / `arc2`
  aliases. Friendly builders: `rect`, `roundedRect`, `squircle`, `ellipse`,
  `triangle`, `chevron`, `arrow`, `donut`, `pie`, `star`, `polygon`;
  `resolvePreset` / `PRESET_NAMES` for the rest.
- **Corner styles** for the rect family: `round` (PowerPoint `roundRect`),
  `snip`, `scoop`, `smooth` (Bézier corner smoothing), `squircle`, `sharp`;
  `corners: { tl, tr, br, bl }` picks the matching preset.
- **Fills** — solid, linear (`scaled` / `tile` / `rotWithShape`), path
  gradients (`circle` / `rect` / `shape`), the 54 pattern presets, pictures
  (stretch / crop / tile + the 17 `a:blip` effects), group fill.
- **Lines** — dashes (preset + custom), compound lines, alignment, joins, caps,
  arrow ends, gradient / pattern lines.
- **Effects** — outer / inner / preset shadows, glow, soft edge, blur,
  reflection, fill overlay and `effectDag`, measured on PowerPoint.
  `RenderOpts.effects: 'vector'` draws glow and shadows without SVG filters
  (for svg-to-pdfkit / PDF).
- **3-D faces** — cube / bevel / can shading regions.
- **CSS** — `shapeToCss` / `pathToCss`: `border-radius`, exact `polygon()` or
  `path()` clip.

## Preset guide and handle API

Re-exported from `@office-graphics/core`:

| Export | What |
| --- | --- |
| `presetAdjToOoxml(name, adj)` | public `adj[]` → the full `a:avLst` |
| `presetAdjFromOoxml(name, guides)` | `a:avLst` → `adj[]` (the inverse) |
| `presetGuideSlots(name)` | slot → guide name + kind |
| `HAND_BUILT_GUIDES` | the slot table of the hand-built presets (read-only) |
| `presetHandles(name, { w, h, adj })` | `a:ahLst`: position / ranges, `avIndex`, public `slot` |
| `presetAngleSlots`, `adjFromDrawingMLAngles`, `adjToDrawingMLAngles` | angle-slot conversion |

```ts
import { presetAdjFromOoxml, presetHandles } from '@office-graphics/shapes'

presetAdjFromOoxml('roundRect', { adj: 25000 })  // [0.25]
presetHandles('roundRect', { w: 200, h: 120 })    // [{ kind: 'xy', pos: { x: 20, y: 0 }, x: { guide: 'adj', slot: 0, … } }]
```

## Known limitations

- Polar adjust handles use the shape centre as the pole (LibreOffice's
  reading); not verified in PowerPoint.
- `RenderOpts.effects: 'vector'` covers glow and shadows; blur, soft edge and
  `effectDag` stay SVG filters.

## License

Apache-2.0
