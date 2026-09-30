/**
 * png.ts — PNG <-> RGBA canvas helpers plus pure region crops. Image reading /
 * writing goes through `pngjs` only; `sharp` is used where a lanczos resize is
 * wanted (see raster.ts).
 */
import { PNG } from 'pngjs'
import { readFileSync, writeFileSync } from 'node:fs'
import type { Canvas, Box } from './types.js'
import { isWhite } from './mask.js'

export function decodePng(buf: Buffer): Canvas {
  const png = PNG.sync.read(buf)
  return { w: png.width, h: png.height, data: png.data }
}

export function readPng(path: string): Canvas {
  return decodePng(readFileSync(path))
}

export function encodePng(w: number, h: number, data: Uint8Array | Buffer): Buffer {
  const png = new PNG({ width: w, height: h })
  png.data = Buffer.from(data.buffer, data.byteOffset, data.byteLength)
  return PNG.sync.write(png)
}

export function writePng(path: string, w: number, h: number, data: Uint8Array | Buffer): void {
  writeFileSync(path, encodePng(w, h, data))
}

/** Top-left w×h RGBA view of a canvas (copy). */
export function cropTo(data: Uint8Array | Buffer, srcW: number, w: number, h: number): Uint8Array {
  if (w <= 0 || h <= 0) return new Uint8Array(0)
  const out = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const src = y * srcW * 4
    out.set(data.subarray(src, src + w * 4), y * w * 4)
  }
  return out
}

/** Extract a Box region of a canvas as a fresh canvas. */
export function cropBox(src: Canvas, b: Box): Canvas {
  const x0 = Math.max(0, Math.round(b.x))
  const y0 = Math.max(0, Math.round(b.y))
  const w = Math.min(src.w, Math.max(1, Math.round(b.w)))
  const h = Math.min(src.h, Math.max(1, Math.round(b.h)))
  const data = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const sy = y0 + y
    if (sy >= src.h) break
    const srcOff = (sy * src.w + x0) * 4
    const n = Math.min(w, src.w - x0) * 4
    data.set(src.data.subarray(srcOff, srcOff + n), y * w * 4)
  }
  return { w, h, data }
}

/** Bounding box of non-background content with padding, or null when blank. */
export function contentBox(c: Canvas, pad = 0): Box | null {
  const { w, h, data } = c
  let minX = w
  let minY = h
  let maxX = -1
  let maxY = -1
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4
      if (isWhite(data, i)) continue
      if (x < minX) minX = x
      if (x > maxX) maxX = x
      if (y < minY) minY = y
      if (y > maxY) maxY = y
    }
  if (maxX < 0) return null
  return {
    x: Math.max(0, minX - pad),
    y: Math.max(0, minY - pad),
    w: Math.min(w, maxX + pad) - Math.max(0, minX - pad),
    h: Math.min(h, maxY + pad) - Math.max(0, minY - pad),
  }
}

/** Mean RGB over the ink pixels inside a region (whole canvas when box is null). */
export function meanInkColor(c: Canvas, box?: Box): [number, number, number] | null {
  const x0 = box ? Math.max(0, Math.round(box.x)) : 0
  const y0 = box ? Math.max(0, Math.round(box.y)) : 0
  const x1 = box ? Math.min(c.w, Math.round(box.x + box.w)) : c.w
  const y1 = box ? Math.min(c.h, Math.round(box.y + box.h)) : c.h
  let r = 0
  let g = 0
  let b = 0
  let n = 0
  for (let y = y0; y < y1; y++)
    for (let x = x0; x < x1; x++) {
      const i = (y * c.w + x) * 4
      if (isWhite(c.data, i)) continue
      r += c.data[i]
      g += c.data[i + 1]
      b += c.data[i + 2]
      n++
    }
  return n ? [r / n, g / n, b / n] : null
}

/** Mean RGB over all (even transparent) pixels of a region — for blob fill stats. */
export function meanColor(data: Uint8Array | Buffer, w: number, h: number): [number, number, number] {
  let r = 0
  let g = 0
  let b = 0
  const n = w * h
  for (let i = 0; i < n; i++) {
    r += data[i * 4]
    g += data[i * 4 + 1]
    b += data[i * 4 + 2]
  }
  return [r / n, g / n, b / n]
}

/** Translate an RGBA canvas by (dx,dy); exposed area becomes opaque white. */
export function shiftRgba(data: Uint8Array, w: number, h: number, dx: number, dy: number): Uint8Array {
  const out = new Uint8Array(w * h * 4).fill(255) // opaque white exposed area
  for (let y = 0; y < h; y++) {
    const sy = y - dy
    if (sy < 0 || sy >= h) continue
    for (let x = 0; x < w; x++) {
      const sx = x - dx
      if (sx < 0 || sx >= w) continue
      out.set(data.subarray((sy * w + sx) * 4, (sy * w + sx) * 4 + 4), (y * w + x) * 4)
    }
  }
  return out
}

