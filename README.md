# office-graphics

Bun monorepo for Office-style graphics rendered to SVG / path data — and for
computing their layout without rendering.

```
packages/
  core/     framework-agnostic math + geometry + preset-shape engine (zero deps)
  charts/   SVG renderer for DrawingML-style charts (ChartSpec → SVG)
  shapes/   SVG renderer for MS Office auto-shapes (ShapeSpec → SVG)
```

Two consumer grains:

1. **web** — render copies of Office charts / shapes as self-contained SVG.
2. **pptx engines (js/ts)** — depend on `core` (or `charts`'
   `computeChartLayout`) to *compute layout* — plot area, axis ticks, legend
   box, shape outlines — for seamless integration, no SVG.

- `core` renders nothing and has no dependencies.
- `charts` depends on `core`. Proportional text measurement ("rich-text"
  mode) is opt-in via the optional peer dependency `@vyaz/core`, used in
  `measure/` only; without it `charts` falls back to `mockMeasure`.
- `shapes` depends on `core`.

Commands: `bun run typecheck` · `bun run build` · `bun run test`
(`test:core` · `test:charts` · `test:shapes`).

See `packages/*/README.md` for per-package design, `DECISIONS.md` for the
architecture decision log, and `CLAUDE.md` for the chart parity-testing
workflow.
