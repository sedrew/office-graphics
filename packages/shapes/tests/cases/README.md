# tests/cases — shape golden corpus

One folder per case, grouped one level deep by shape family.

```
<group>/<case>/
  input.json       { spec: ShapeSpec, opts?: RenderOpts, minMatch?: number }
  expected.svg     our render — exact string compare                 (hard gate)
  reference.json   PowerPoint's own outline of the same preset        (../powerpoint/run.sh)
  __diffs__/       ours.png · powerpoint.png · diff.png · analysis.md (generated, git-ignored)
```

Groups: `rect/` `basic/` `star/` `arc/` `arrow/` `flowchart/` `math/` `callout/`
`banner/` `action/` (preset families), `effect/` `style/` (paint / transform).

## Run

```bash
bun run test:shapes:cases          # verify
bun run test:shapes:cases:update   # (re)write expected.svg
```

## PowerPoint parity

`reference.json` is geometry straight out of PowerPoint, not a raster:

```bash
bun run gen:shapes:reference       # = sh ../powerpoint/run.sh (macOS + PowerPoint)
```

1. `powerpoint/reference.py deck` lays every case whose `preset` + `adj` map
   onto a PowerPoint preset on `_deck.pptm` (4×3 per slide, shape name = case
   id) and embeds `DumpShapes.bas`.
2. PowerPoint opens it and runs the `DumpShapes` macro: it dumps each shape's
   `AutoShapeType` + effective `Adjustments` to `shapes-dump.tsv`, converts every
   auto-shape to a freeform (insert + delete a node) and saves a copy,
   `shapes-freeform.pptm` — its `a:custGeom` is PowerPoint's outline of the
   preset, path by path with `fill` (`none` / `darken` …) and `stroke` flags.
3. `reference.py import` turns both into `<case>/reference.json`: `adj` +
   `paths` (`d` in pt, relative to the nominal box placed on the deck).

Other OS: `python3 reference.py deck`, open `_deck.pptm`, run `DumpShapes`
(Alt+F8), close without saving, `python3 reference.py import <dir>` where `<dir>`
is the deck's folder (or `HOME`, if set).

`cases.test.ts` renders the reference through **our** renderer with the case's
own spec (`spec.custom` = PowerPoint's paths), so paint, effects and transforms
are identical and only geometry can differ — no crop, no anti-aliasing noise,
no registration. Both are rasterised in one frame and scored: pixel match %,
fill IoU, contour Chamfer, structural flags (`MIRRORED` / `ROTATED180` /
`HOLE` / `AREA` / `SHIFTED`). The ranking goes to `tests/.out/parity-report.md`.
Informational unless `input.json` sets `minMatch` — then the case fails below
it or on any structural flag.

Cases with no PowerPoint preset (`cornerStyle` smooth / squircle / scoop /
sharp / snip, `custom`, an `adj` slot whose meaning differs from PowerPoint's)
are skipped by the deck and carry no `reference.json`.

## Adding a case

1. `mkdir <group>/<name>`, write `input.json` (a `ShapeSpec`: `preset` +
   PowerPoint-style `adj` fractions + `fill` / `stroke` / `effects` / …).
2. `bun run test:shapes:cases:update` → `expected.svg`; eyeball it.
3. `bun run gen:shapes:reference` → `reference.json`; `bun run test:shapes:cases`.

## Fixing a shape that's off parity

The geometry in `core/shape/presets.ts` is hand-authored, parametric, 1:1 with
DrawingML. Read `__diffs__/diff.png` + `analysis.md`; the exact target outline
is `reference.json` (`d` is plain SVG path data) — read it, don't paste it into
`core` (it's one sample of a parametric shape).
