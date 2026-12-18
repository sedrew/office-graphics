# Angle `adj` values: one convention

## Today

Angle slots of `ShapeSpec.adj` are degrees, clockwise, but the zero differs by preset:

| Preset | Angle slots | 0° is | Why |
| --- | --- | --- | --- |
| `arc` | 0, 1 | 3 o'clock (DrawingML) | evaluated from the ECMA-376 definition |
| `circularArrow`, `leftCircularArrow`, `leftRightCircularArrow` | 1, 2, 3 | 3 o'clock (DrawingML) | same |
| `mathNotEqual` | 1 (bar tilt) | 3 o'clock (DrawingML) | same |
| `pie`, `chord`, `blockArc`, `arc2` | 0, 1 | **12 o'clock** | hand-built on `annularSector`, which counts from 12 o'clock; the exporter subtracts 90° (`presetAdjToOoxml`) |

So a gauge that draws its scale with `arc` and its zones with `blockArc` has to add 90° to the
`blockArc` angles (pptx-report-service `new-gauge.tsx`, `blockArcAngle`). `arc2` became
definition-driven in a339586 but kept the 12 o'clock input through a wrapper, so the
mismatch is now a public-API choice rather than a geometry limit.

## Proposal: DrawingML degrees everywhere

DrawingML degrees (0 = 3 o'clock, clockwise; `a:avLst` value ÷ 60000) are the better
single convention:

- 9 of the 13 angle slots that we know of already use it, and every preset moved to the
  definition evaluator gets it for free;
- it is what `toDrawingML` and `presetAdjToOoxml` write, what PowerPoint stores, and what a
  pptx importer reads, so no conversion is needed;
- `arc` and `arc2` would then take the same numbers, which matches the alias's purpose.

### Steps

1. **Now (non-breaking, done in this branch).** Expose the table and a converter:
   - `presetAngleSlots(name)` gives `{ slot, origin: 'drawingml' | 'clock' }[]`;
   - `adjFromDrawingMLAngles(name, adj)` takes DrawingML degrees for every angle slot and
     returns the `adj[]` that preset expects. Non-angle slots and DrawingML presets pass
     through unchanged. `adjToDrawingMLAngles` is the inverse.

   Callers that want one convention write
   `adj: adjFromDrawingMLAngles(preset, [from, to, thickness])`. The gauge's
   `blockArcAngle` (+90°) then goes away.
2. **Next minor (opt-in).** `ShapeSpec.angles?: 'drawingml' | 'legacy'`, defaulting to
   `'legacy'` (today's behaviour). With `'drawingml'`, `resolveGeometry`, `renderShapeSVG`
   and `toDrawingML` apply `adjFromDrawingMLAngles` themselves. The friendly `pie()`
   builder gets the same option.
3. **Next major.** Flip the default to `'drawingml'` and announce it in the changelog. A
   one-line migration covers it: `adj: adjToDrawingMLAngles(preset, oldAdj)` or
   `angles: 'legacy'`. Remove `'legacy'` one major later.

A silent switch is out: a `blockArc` at 12 o'clock coordinates would turn 90° without any
error, and both the gauge and the parity corpus (`shapes/tests/powerpoint/reference.py`
writes the clock angles) depend on today's input.
