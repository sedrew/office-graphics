/**
 * segment.ts — reference-object segmentation: colour-agnostic connected
 * components of the ink mask, each with geometry + mean colour.
 *
 * The reference (a PowerPoint export, optionally vectorised later) carries no
 * element semantics, so identity is only ever assigned by our pairing step.
 * Masks derived straight from the PNG are the source of truth — vectorisation
 * is advisory.
 */
import type { Canvas } from './types.js'
import { toMask, connectedComponents } from './mask.js'

export interface SegmentBlob {
  id: number
  x0: number
  y0: number
  x1: number
  y1: number
  cx: number
  cy: number
  px: number
  rgb: [number, number, number]
}

export interface Segmentation {
  labels: Int32Array
  count: number
  blobs: SegmentBlob[]
}

/** Foreground components of a white/transparent-background reference canvas. */
export function segmentReference(c: Canvas): Segmentation {
  const mask = toMask(c.data, c.w, c.h)
  const { labels, count } = connectedComponents(mask, c.w, c.h)
  const blobs: SegmentBlob[] = []

  if (count === 0) return { labels, count, blobs }

  // per-label accumulation
  const sums = new Float64Array(count + 1)
  const sr = new Float64Array(count + 1)
  const sg = new Float64Array(count + 1)
  const sb = new Float64Array(count + 1)
  const minX = new Int32Array(count + 1).fill(c.w)
  const minY = new Int32Array(count + 1).fill(c.h)
  const maxX = new Int32Array(count + 1).fill(-1)
  const maxY = new Int32Array(count + 1).fill(-1)

  const n = c.w * c.h
  for (let i = 0; i < n; i++) {
    const l = labels[i]
    if (!l) continue
    sums[l]++
    const p = i * 4
    sr[l] += c.data[p]
    sg[l] += c.data[p + 1]
    sb[l] += c.data[p + 2]
    const x = i % c.w
    const y = (i / c.w) | 0
    if (x < minX[l]) minX[l] = x
    if (x > maxX[l]) maxX[l] = x
    if (y < minY[l]) minY[l] = y
    if (y > maxY[l]) maxY[l] = y
  }

  for (let l = 1; l <= count; l++) {
    const px = sums[l]
    blobs.push({
      id: l,
      x0: minX[l],
      y0: minY[l],
      x1: maxX[l],
      y1: maxY[l],
      cx: centroidInto(minX[l], maxX[l]),
      cy: centroidInto(minY[l], maxY[l]),
      px,
      rgb: [sr[l] / px, sg[l] / px, sb[l] / px],
    })
  }
  return { labels, count, blobs }
}

function centroidInto(a: number, b: number): number {
  return (a + b) / 2
}

/**
 * Per-blob intersection and IoU with a given mask. Single pass over the mask
 * pixels, so it is cheap even for many blobs.
 */
export function overlapsOf(
  mask: Uint8Array,
  labels: Int32Array,
  blobs: SegmentBlob[],
): Map<number, { inter: number; uni: number; iou: number }> {
  const inter = new Map<number, number>()
  const n = mask.length
  for (let i = 0; i < n; i++) {
    if (!mask[i]) continue
    const l = labels[i]
    if (!l) continue
    inter.set(l, (inter.get(l) ?? 0) + 1)
  }
  let maskTotal = 0
  for (let i = 0; i < n; i++) maskTotal += mask[i]
  const out = new Map<number, { inter: number; uni: number; iou: number }>()
  for (const b of blobs) {
    const it = inter.get(b.id) ?? 0
    const uni = b.px + maskTotal - it
    out.set(b.id, { inter: it, uni, iou: uni === 0 ? 1 : it / uni })
  }
  return out
}

/** A copy of the reference canvas with every blob except `id` erased. */
export function isolateBlob(c: Canvas, labels: Int32Array, id: number): Canvas {
  const data = new Uint8Array(c.data)
  const n = c.w * c.h
  for (let i = 0; i < n; i++) {
    if (labels[i] !== 0 && labels[i] !== id) {
      const p = i * 4
      data[p] = 255
      data[p + 1] = 255
      data[p + 2] = 255
      data[p + 3] = 255
    }
  }
  return { w: c.w, h: c.h, data }
}
