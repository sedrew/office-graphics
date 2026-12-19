# @office-graphics/core

Framework-agnostic geometry for Office graphics: all 187 DrawingML preset
shapes, path math, DrawingML colour, effects and chart layout math.
**Zero dependencies, renders nothing** — no SVG, no DOM, no fonts.

It is the base of [`@office-graphics/charts`](https://www.npmjs.com/package/@office-graphics/charts)
and [`@office-graphics/shapes`](https://www.npmjs.com/package/@office-graphics/shapes),
and is meant to be used on its own by a JS/TS engine that assembles `.pptx`
and needs to *compute layout* — shape outlines, adjust handles, axis ticks,
plot partitioning — without rendering.

```sh
npm i @office-graphics/core
```

ESM-only, TypeScript declarations included, Node ≥ 18 / browsers / Bun / Deno.

## Quick start

```ts
import { shape, path, type PathCmd } from '@office-graphics/core'
import { toD } from '@office-graphics/core/path/to-d.js'

// A preset in a 200 × 120 box, PowerPoint-style adjust values (fractions).
const star = shape.resolvePreset('star5', { w: 200, h: 120 })
const d: string = toD(star.path)            // SVG path data

// Adjust handles (a:ahLst), evaluated in the box.
const handles = shape.presetHandles('roundRect', { w: 200, h: 120 })

// Round-trip DrawingML adjust guides ↔ the public adj[] slots.
const av = shape.presetAdjToOoxml('roundRect', [0.25])   // { adj: 25000 }
const adj = shape.presetAdjFromOoxml('roundRect', { adj: 25000 })   // [0.25]

// Build a path by hand.
const tri: PathCmd[] = path.path().moveTo(0, 10).lineTo(5, 0).lineTo(10, 10).close().cmds
```

## Layers

Every layer is a namespace on the root export and a deep import
(`@office-graphics/core/<layer>/index.js`):

| Namespace | What |
| --- | --- |
| `geometry` | value → coordinate scales (linear / log / band), bar / column subdivision, nice domains, tick lists, date axes, pie / doughnut / 3-D pie arcs, splines, radar polar geometry, chart-box partitioning, trendlines, 3-D view projection |
| `math` | units (EMU / pt / px, 60000ths of a degree), `vec2` / `mat2d`, elliptical-arc centre ↔ endpoint, cubic Bézier, arc → cubic |
| `path` | the `PathCmd[]` contract, `PathBuilder`, ops (bbox, length, transform, flatten, reverse), `toD` / `fromD` |
| `shape` | DrawingML preset geometry: the guide-formula evaluator, **all 187 ECMA-376 presets** (+ `snipRect` / `cube2` / `arc2` aliases), rounded-corner profiles, adjust-value mapping, handles, dashes, line ends, pattern fills, fill geometry (path gradients, tiles, `a:blip` effects) |
| `effect` | `a:effectLst` / `a:effectDag` model + math: outer / inner / preset shadows, glow, soft edge, blur, reflection, fill overlay |
| `color` | DrawingML colour: the six colour elements, all 28 transforms, theme + colour map + `phClr`, preset / system colour tables |

### Preset guide and handle API

- `presetAdjToOoxml(name, adj)` — the public `adj[]` → the full `a:avLst`
  (PowerPoint rejects a partial list for presets with hidden guides).
- `presetAdjFromOoxml(name, guides)` — the inverse: `a:avLst` values → `adj[]`.
- `presetGuideSlots(name)` — slot → guide name + kind (`frac`, `deg`, …).
- `HAND_BUILT_GUIDES` — the same table for the hand-built presets (read-only).
- `presetHandles(name, { w, h, adj })` — `a:ahLst`: symbolic and evaluated
  position / ranges, `avIndex` (= ODF `$n`) and the public `slot`.

## Contract

`PathCmd` is the single path representation shared by every package:

```ts
type PathCmd =
  | ['M', x, y]
  | ['L', x, y]
  | ['C', x1, y1, x2, y2, x, y]
  | ['A', rx, ry, rot, largeArc: 0 | 1, sweep: 0 | 1, x, y]
  | ['Z']
```

`Pt`, `Box`, `Insets`, `TextMetrics`, `ColorSpec`, `ColorMod` and
`ColorContext` are exported as types from the root.

## Known limitations

- Polar adjust handles use the shape centre as the pole (as LibreOffice
  imports them); PowerPoint does not expose the pole, so this is not verified.

## License

Apache-2.0
