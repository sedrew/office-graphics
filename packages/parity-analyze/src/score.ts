/**
 * score.ts — per-region scoring of one subject canvas against a ground canvas.
 *
 * A verdict is computed only over the pixels the subject actually paints
 * (its own-paint mask in the region): the miss is split into POSITION
 * (`shapePct` — did the ground paint anything there?) and COLOUR (`colorDelta`
 * over pixels where both painted), exactly like the charts diff-analyze score.
 */
import type { Box, Canvas } from './types.js'
import { toMask, centroid, count, type Mask } from './mask.js'
import { cropBox, contentBox } from './png.js'
import { isWhite } from './mask.js'

export interface RegionScore {
  /** content bbox of the subject's own paint (pad applied), in canvas px */
  bbox: Box | null
  /** painted pixels of the subject inside the region */
  ownPx: number
  /** overall: own pixels whose colour also matches the ground (position+colour) */
  matchPct: number
  /** position only: own pixels where the ground painted something (colour-blind) */
  shapePct: number
  /** mean RGB distance over pixels where both painted, 0–100 */
  colorDelta: number
  /** own pixels that do not match the ground */
  changedPx: number
  /** own-ink centroid minus ground-ink centroid inside the region, px */
  shift: [number, number]
  /** ground has no content where the subject paints */
  misplaced: boolean
}

function inkCentroid(c: Canvas): [number, number] | null {
  let sx = 0
  let sy = 0
  let n = 0
  for (let y = 0; y < c.h; y++)
    for (let x = 0; x < c.w; x++) {
      const i = (y * c.w + x) * 4
      if (isWhite(c.data, i)) continue
      sx += x
      sy += y
      n++
    }
  return n ? [sx / n, sy / n] : null
}

/**
 * Compare `subject` against `ground` inside `subject`'s own content bbox
 * (whole-canvas region when `region` is given). Both canvases must share the
 * same coordinate space.
 */
export function scoreRegion(subject: Canvas, ground: Canvas, region?: Box): RegionScore {
  const bb = region ?? contentBox(subject, 0)
  if (!bb || bb.w < 1 || bb.h < 1) {
    return {
      bbox: null,
      ownPx: 0,
      matchPct: 100,
      shapePct: 100,
      colorDelta: 0,
      changedPx: 0,
      shift: [0, 0],
      misplaced: false,
    }
  }
  const s = cropBox(subject, bb)
  const g = cropBox(ground, bb)
  const w = Math.min(s.w, g.w)
  const h = Math.min(s.h, g.h)
  const sw = w === s.w ? s.data : cropBox(s, { x: 0, y: 0, w, h }).data
  const gw = w === g.w ? g.data : cropBox(g, { x: 0, y: 0, w, h }).data

  let mask = 0
  let shapeHit = 0
  let rgbMatch = 0
  let colSum = 0
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const io = (y * w + x) * 4
      if (isWhite(sw, io)) continue
      mask++
      const ir = (y * w + x) * 4
      if (isWhite(gw, ir)) continue
      shapeHit++
      const d =
        Math.abs(sw[io] - gw[ir]) +
        Math.abs(sw[io + 1] - gw[ir + 1]) +
        Math.abs(sw[io + 2] - gw[ir + 2])
      colSum += d
      if (d <= 45) rgbMatch++
    }
  }
  if (mask === 0) {
    return {
      bbox: bb,
      ownPx: 0,
      matchPct: 100,
      shapePct: 100,
      colorDelta: 0,
      changedPx: 0,
      shift: [0, 0],
      misplaced: false,
    }
  }

  const sc = inkCentroid(s)
  const gc = inkCentroid(g)
  const misplaced = !!sc && !gc
  const shift: [number, number] =
    sc && gc ? [Math.round(sc[0] - gc[0]), Math.round(sc[1] - gc[1])] : [0, 0]

  return {
    bbox: bb,
    ownPx: mask,
    matchPct: (rgbMatch / mask) * 100,
    shapePct: (shapeHit / mask) * 100,
    colorDelta: shapeHit ? Math.round((colSum / shapeHit / 7.65) * 10) / 10 : 0,
    changedPx: mask - rgbMatch,
    shift,
    misplaced,
  }
}

/** Structural diff of two same-size masks inside a region (cropped canvases). */
export function maskStats(c: Canvas): { mask: Mask; px: number; cx: number; cy: number } {
  const mask = toMask(c.data, c.w, c.h)
  const px = count(mask)
  const [cx, cy] = centroid(mask, c.w, c.h)
  return { mask, px, cx, cy }
}
