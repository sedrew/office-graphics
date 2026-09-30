/**
 * shape-diff.ts — structural + silhouette comparison of two same-size RGBA
 * canvases (ported from shapes/tests/shape-diff.ts).
 *
 * Pixel-% alone is blind to structural errors on near-symmetric shapes (a
 * mirrored `snipRoundRect` scores 98.8%). This reports fill IoU / area ratio,
 * contour Chamfer/Hausdorff distances, hole counts, an orientation probe
 * (identity/flipH/flipV/rot180) and raises structural `flags` (MIRRORED,
 * ROTATED180, AREA, HOLE, SHIFTED, MISALIGNED) that are bugs at any match %.
 * Pure: takes RGBA byte buffers, no image library.
 */
import {
  toMask,
  count,
  iou,
  centroid,
  outline,
  distanceTransform,
  holeCount,
  flipH,
  flipV,
  rot180,
  type Mask,
} from './mask.js'

export interface ShapeDiff {
  width: number
  height: number
  fill: { iou: number; areaRatio: number; oursPx: number; refPx: number }
  contour: {
    chamferMeanPx: number
    chamferP95Px: number
    hausdorffPx: number
    coverAt1Px: number
    coverAt2Px: number
  }
  structure: {
    holesOurs: number
    holesRef: number
    bestOrientation: string
    orientationGainIoU: number
    centroidShiftPx: [number, number]
  }
  flags: string[]
}

function stats(vals: Float32Array): { mean: number; p95: number; max: number } {
  if (vals.length === 0) return { mean: 0, p95: 0, max: 0 }
  const s = Float32Array.from(vals).sort()
  let sum = 0
  for (const v of s) sum += v
  return { mean: sum / s.length, p95: s[Math.min(s.length - 1, Math.floor(s.length * 0.95))], max: s[s.length - 1] }
}

export function analyzeShapeDiff(
  oursRgba: Uint8Array | Buffer,
  refRgba: Uint8Array | Buffer,
  w: number,
  h: number,
): ShapeDiff {
  const O = toMask(oursRgba, w, h)
  const R = toMask(refRgba, w, h)

  const oursPx = count(O)
  const refPx = count(R)
  const fillIoU = iou(O, R)
  const areaRatio = refPx === 0 ? (oursPx === 0 ? 1 : Infinity) : oursPx / refPx

  // orientation probe — only the exact, array-reindex transforms (flips + 180°).
  // A non-90° rotation isn't tried here: it surfaces instead as the
  // "no structural flag, but IoU low and the whole outline is off" signature
  // → the MISALIGNED heuristic below.
  const cand: [string, number][] = [
    ['identity', fillIoU],
    ['flipH', iou(flipH(O, w, h), R)],
    ['flipV', iou(flipV(O, w, h), R)],
    ['rot180', iou(rot180(O, w, h), R)],
  ]
  cand.sort((a, b) => b[1] - a[1])
  const bestOrientation = cand[0][0]
  const orientationGainIoU = cand[0][1] - fillIoU

  // contour distances
  const oEdge = outline(O, w, h)
  const rEdge = outline(R, w, h)
  const dtToRef = distanceTransform(rEdge, w, h)
  const dtToOurs = distanceTransform(oEdge, w, h)
  const collect = (edge: Mask, dt: Float32Array) => {
    const out: number[] = []
    for (let i = 0; i < edge.length; i++) if (edge[i]) out.push(dt[i])
    return Float32Array.from(out)
  }
  const ab = collect(oEdge, dtToRef)
  const ba = collect(rEdge, dtToOurs)
  const sAB = stats(ab)
  const sBA = stats(ba)
  const within = (vals: Float32Array, t: number) => {
    if (vals.length === 0) return 1
    let k = 0
    for (const v of vals) if (v <= t) k++
    return k / vals.length
  }

  const [ocx, ocy] = centroid(O, w, h)
  const [rcx, rcy] = centroid(R, w, h)
  const shift: [number, number] = [+(ocx - rcx).toFixed(2), +(ocy - rcy).toFixed(2)]

  const holesOurs = holeCount(O, w, h)
  const holesRef = holeCount(R, w, h)

  const flags: string[] = []
  if (bestOrientation !== 'identity' && orientationGainIoU > 0.005) {
    flags.push(bestOrientation === 'rot180' ? 'ROTATED180' : `MIRRORED(${bestOrientation})`)
  }
  if (Number.isFinite(areaRatio) && Math.abs(areaRatio - 1) > 0.08) {
    flags.push(`AREA(${areaRatio.toFixed(2)}×)`)
  }
  if (holesOurs !== holesRef) flags.push(`HOLE(${holesOurs}≠${holesRef})`)
  if (Math.hypot(shift[0], shift[1]) > 2 && Math.abs(areaRatio - 1) < 0.08) {
    flags.push(`SHIFTED(${shift[0]},${shift[1]})`)
  }
  // shape roughly the right size & place, but the outline is off *everywhere*
  // and no flip explains it → a rotation or a wrong proportion / adjustment.
  if (
    flags.length === 0 &&
    fillIoU < 0.94 &&
    (sAB.mean + sBA.mean) / 2 > 3 &&
    Math.abs(areaRatio - 1) < 0.2 &&
    Math.hypot(shift[0], shift[1]) < 3
  ) {
    flags.push('MISALIGNED?')
  }

  return {
    width: w,
    height: h,
    fill: { iou: +fillIoU.toFixed(4), areaRatio: +areaRatio.toFixed(3), oursPx, refPx },
    contour: {
      chamferMeanPx: +((sAB.mean + sBA.mean) / 2).toFixed(2),
      chamferP95Px: +Math.max(sAB.p95, sBA.p95).toFixed(2),
      hausdorffPx: +Math.max(sAB.max, sBA.max).toFixed(2),
      coverAt1Px: +Math.min(within(ab, 1), within(ba, 1)).toFixed(3),
      coverAt2Px: +Math.min(within(ab, 2), within(ba, 2)).toFixed(3),
    },
    structure: {
      holesOurs,
      holesRef,
      bestOrientation,
      orientationGainIoU: +orientationGainIoU.toFixed(4),
      centroidShiftPx: shift,
    },
    flags,
  }
}


export function formatShapeDiff(name: string, d: ShapeDiff, pixelMatchPct?: number): string {
  const L: string[] = []
  L.push(`# ${name} — shape diff`, '')
  if (pixelMatchPct != null) L.push(`pixelmatch: **${pixelMatchPct.toFixed(1)}%**`, '')
  L.push(
    '| metric | value |',
    '| --- | --- |',
    `| fill IoU | ${d.fill.iou} |`,
    `| area ratio (ours / ref) | ${d.fill.areaRatio}× |`,
    `| contour Chamfer mean | ${d.contour.chamferMeanPx} px |`,
    `| contour Chamfer p95 | ${d.contour.chamferP95Px} px |`,
    `| contour Hausdorff (max) | ${d.contour.hausdorffPx} px |`,
    `| outline coverage ≤1 px | ${(d.contour.coverAt1Px * 100).toFixed(0)}% |`,
    `| outline coverage ≤2 px | ${(d.contour.coverAt2Px * 100).toFixed(0)}% |`,
    `| holes (ours / ref) | ${d.structure.holesOurs} / ${d.structure.holesRef} |`,
    `| best orientation | ${d.structure.bestOrientation} (Δ IoU ${d.structure.orientationGainIoU}) |`,
    `| centroid shift | ${d.structure.centroidShiftPx[0]}, ${d.structure.centroidShiftPx[1]} px |`,
    '',
  )
  L.push(d.flags.length ? `**flags:** ${d.flags.join(' · ')}` : `**flags:** none — fidelity gap only`)
  return L.join('\n') + '\n'
}

