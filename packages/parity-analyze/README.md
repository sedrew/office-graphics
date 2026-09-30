# parity-analyze

PNG/SVG fidelity analysis for office-graphics renderers: pixel **match %** +
structural **flags** (the "shape-diff" core) + **element-level attribution** of a
structured SVG against a reference PNG.

Ported from the in-repo parity harness (`shapes/tests/shape-diff.ts`,
`charts/tests/diff-analyze.ts`) into a standalone, dependency-light TS package
with a CLI and an MCP server.

```
ours-SVG (structured)  ──►  per-element isolation ──►  raster (resvg, ref size)
                                                          │
reference-PNG          ──►  blob segmentation (CCL) ──────┤
                                                          ▼
      global pixelmatch %  →  below threshold?  →  element↔blob pairing
          │                                        (mutual-max IoU + colour)
          ▼                                               ▼
   whole structural diff                    per-element verdict loop:
   (IoU / Chamfer / Hausdorff /             looks-same (diffBounds + magenta
    AREA / MIRRORED / SHIFTED …)            diff) AND pixelmatch in the bbox,
                                             + inverse blob check (MISSING /
                                             misattribution guard)
```

## Decisions are vision-free

Every verdict is plain data (`analysis.json`): `matchPct / shapePct / colorDelta
/ shift / pairState / flags`. `analysis.md` + magenta `*_diff.png` are derived
for humans — the analysis never depends on reading them.

## Structural flags (always computed)

`AREA(k×)` · `MIRRORED(flipH|flipV)` · `ROTATED180` · `HOLE(a≠b)` ·
`SHIFTED(dx,dy)` · `MISALIGNED?` — plus per-element `MOVED`, `COLOR(ΔE)`,
`UNPAIRED`/`AMBIGUOUS`/`MISATTRIBUTED` and top-level **MISSING** reference
objects (reference blobs our render does not cover).

## The pairing guard (anti false-positive)

A misplaced element can land on another reference object and still score ~100 %.
That never becomes a clean pair because pairing is **mutual-max on IoU with a
colour prior** and every pair is verified **in both directions**:

- an element that claims a blob owned by a better element → `ambiguous`;
- a good-looking element whose pair's reference region our full render does not
  cover → `misattributed`;
- the reference object left undrawn is reported as **MISSING**, so per-element
  100 % can never hide a moved/absent object.

Fundamental limit: two truly identical, colour-equal objects that swap places
are indistinguishable from pixels — that needs spec/semantics, not rasters.

## CLI

```sh
bunx tsx packages/parity-analyze/src/cli.ts compare <ours.png> <ref.png> [--out dir] [--name label]
bunx tsx packages/parity-analyze/src/cli.ts svgref  <ours.svg> <ref.png>  [--out dir] [--maxElements n]
bunx tsx packages/parity-analyze/src/cli.ts aggregate <report.md> <run-dir>...
```

Artifacts: `analysis.md`, `analysis.json`, `ref.png`, `ours.png`,
`reference-diff.png` (looks-same, magenta), `reference-pixelmatch.png`, and per
element `elements/<id>/{ref,ours,diff}.png` (bbox-cropped, looks-same compared).

## MCP server

```sh
bunx tsx packages/parity-analyze/src/server.ts   # stdio
```

Tools: `compare_pngs`, `analyze_svg` (element loop + pairing + MISSING),
`svg_to_png` (exact target size raster), `element_profile` (numeric row/column
edge profile of a mask in unit-box coordinates — the "where exactly is the edge
at y = t" accelerator for numeric tuning).

## API

`analyzeSvgVsReference(svg, refCanvas)` → `SvgAnalysis` (elements with verdicts,
`missingBlobs`); `analyzeShapeDiff(aRgba, bRgba, w, h)` → structural
`ShapeDiff`; `pixelMatch`, `edgeProfile`, `segmentReference`, `isolate`,
`renderSvgToSize`. See `src/index.ts`.

## Notes

- Rasterisation: resvg at an integer supersample, area-average downscale to the
  exact reference pixel size (deterministic, no native resize dependency).
- Reference is always treated as unstructured: object identity exists only on
  our (spec-carrying) side; reference objects are colour-indexed blobs.
- Deps: `@resvg/resvg-js`, `pngjs`, `pixelmatch`, `looks-same`,
  `@modelcontextprotocol/sdk`.

Run: `bun run typecheck` (includes this package), `bun run test:parity`.
