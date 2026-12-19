# office-graphics

MS Office graphics — DrawingML charts and auto-shapes — rendered to
self-contained SVG, or laid out as plain data, with visual parity to
PowerPoint.

| Package | What | npm |
| --- | --- | --- |
| [`@office-graphics/core`](packages/core) | framework-agnostic geometry: all 187 DrawingML preset shapes, path math, colour transforms, effects, chart layout math. Zero dependencies, renders nothing. | `npm i @office-graphics/core` |
| [`@office-graphics/charts`](packages/charts) | DrawingML-style charts (`ChartSpec` mirrors the OOXML chart part) → SVG, or → layout data | `npm i @office-graphics/charts` |
| [`@office-graphics/shapes`](packages/shapes) | MS Office auto-shapes (presets, fills, lines, effects) → SVG / CSS, and back to DrawingML | `npm i @office-graphics/shapes` |

All three are ESM-only, ship TypeScript declarations and run in the browser,
Node ≥ 18, Bun and Deno — no DOM, no fonts, no native modules.

Two ways to use them:

1. **Render** — draw copies of Office charts / shapes as SVG for the web, PDF
   or an image inside a `.pptx`.
2. **Lay out** — a JS/TS engine that writes `.pptx` depends on `core` (or on
   `charts`' `computeChartLayout`) to *compute* where the plot area, axis
   ticks, legend and shape outlines land, without SVG.

## Quick start

```ts
import { renderChartSVG, type ChartSpec } from '@office-graphics/charts'
import { renderShapeSVG, roundedRect } from '@office-graphics/shapes'

const chart: ChartSpec = {
  title: { text: 'Quarterly revenue' },
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', series: [{ tx: 'Plan', val: [10, 20, 15, 30] }] }],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b' },
      { id: 1, kind: 'val', axPos: 'l' },
    ],
  },
  legend: { position: 'b' },
}
const { svg: chartSvg } = renderChartSVG(chart, { width: 480, height: 300 })

const { svg: shapeSvg } = renderShapeSVG(roundedRect({ w: 200, h: 120 }))
```

The interactive playground (every preset shape, chart catalogue) is at
<https://sedrew.github.io/office-graphics/>.

## Repository

```
packages/
  core/            geometry, paths, preset shapes, colour, effects   (published)
  charts/          ChartSpec → SVG / layout                          (published)
  shapes/          ShapeSpec → SVG / CSS / DrawingML                 (published)
  parity-analyze/  PNG/SVG fidelity harness, CLI + MCP server        (private)
docs/              VitePress playground site                         (private)
```

Development needs [Bun](https://bun.sh):

```sh
bun install
bun run typecheck
bun run test        # core + charts + shapes (unit + golden corpus)
bun run build       # core → charts → shapes, into packages/*/dist
bun run docs:dev    # the playground site
```

Inside the repo each package's `exports` point at its TypeScript source
(`src/`), so tests, the docs site, scripts and `file:` consumers need no
build; packing swaps the manifest to `dist/`, which is all the published
tarballs contain (see [CONTRIBUTING.md](CONTRIBUTING.md#developing-against-a-local-checkout-file)).

See [CONTRIBUTING.md](CONTRIBUTING.md) for the test corpus and the release
process, [DECISIONS.md](DECISIONS.md) for the architecture decision log,
[SPEC-COVERAGE.md](SPEC-COVERAGE.md) for what of the OOXML spec is covered and
[GAPS.md](GAPS.md) for known gaps.

## License

[Apache-2.0](LICENSE)
