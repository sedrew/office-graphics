/**
 * raster.ts — deterministic SVG→RGBA rasterisation.
 *
 * resvg has no hinting, so a fractional zoom smears glyph / hairline edges off
 * the pixel grid. We therefore rasterise at an INTEGER zoom ≥ the target scale
 * and area-average down to the exact target pixel size (pure, deterministic —
 * no native resize dependency).
 */
import { Resvg } from '@resvg/resvg-js'
import type { Canvas } from './types.js'

export interface RenderOpts {
  background?: string
  fontFiles?: string[]
  defaultFontFamily?: string
  loadSystemFonts?: boolean
}

export interface SvgSize {
  w: number
  h: number
}

/** Intrinsic SVG size from width/height attrs, else viewBox, else 1000×1000. */
export function svgSize(svg: string): SvgSize {
  const wh = svg.match(/<svg[^>]*\swidth="([\d.]+)"[^>]*\sheight="([\d.]+)"/)
  if (wh) return { w: Number(wh[1]), h: Number(wh[2]) }
  const hw = svg.match(/<svg[^>]*\sheight="([\d.]+)"[^>]*\swidth="([\d.]+)"/)
  if (hw) return { w: Number(hw[2]), h: Number(hw[1]) }
  const vb = svg.match(/<svg[^>]*\sviewBox="[\d.\s-]+ ([\d.]+) ([\d.]+)"/)
  if (vb) return { w: Number(vb[1]), h: Number(vb[2]) }
  return { w: 1000, h: 1000 }
}

export function renderSvg(svg: string, opts: RenderOpts & { zoom?: number; width?: number } = {}): Canvas {
  const r = new Resvg(svg, {
    background: opts.background ?? '#ffffff',
    fitTo:
      opts.width != null
        ? { mode: 'width', value: opts.width }
        : { mode: 'zoom', value: opts.zoom ?? 1 },
    font:
      opts.fontFiles && opts.fontFiles.length > 0
        ? {
            fontFiles: opts.fontFiles,
            loadSystemFonts: opts.loadSystemFonts ?? false,
            defaultFontFamily: opts.defaultFontFamily ?? 'Arial',
          }
        : { loadSystemFonts: opts.loadSystemFonts ?? true },
  })
  const img = r.render()
  const data = img.pixels // RGBA, length w*h*4
  return { w: img.width, h: img.height, data }
}

/**
 * Area-average resample of a canvas to an exact target size. Each source pixel
 * is read once (same algorithm as charts' diff-analyze raster downscale).
 */
export function downscaleTo(src: Canvas, tw: number, th: number): Canvas {
  const out = new Uint8Array(tw * th * 4)
  const sx = src.w / tw
  const sy = src.h / th
  for (let y = 0; y < th; y++) {
    const y0 = Math.floor(y * sy)
    const y1 = Math.min(src.h, Math.max(y0 + 1, Math.ceil((y + 1) * sy)))
    for (let x = 0; x < tw; x++) {
      const x0 = Math.floor(x * sx)
      const x1 = Math.min(src.w, Math.max(x0 + 1, Math.ceil((x + 1) * sx)))
      let r = 0
      let g = 0
      let b = 0
      let a = 0
      let n = 0
      for (let yy = y0; yy < y1; yy++)
        for (let xx = x0; xx < x1; xx++) {
          const i = (yy * src.w + xx) * 4
          r += src.data[i]
          g += src.data[i + 1]
          b += src.data[i + 2]
          a += src.data[i + 3]
          n++
        }
      const o = (y * tw + x) * 4
      out[o] = Math.round(r / n)
      out[o + 1] = Math.round(g / n)
      out[o + 2] = Math.round(b / n)
      out[o + 3] = Math.round(a / n)
    }
  }
  return { w: tw, h: th, data: out }
}

/**
 * Rasterise `svg` to exactly `w`×`h` px: integer supersample of the ratio
 * w/svgW, then area-average down. Returns the target-size canvas.
 */
export function renderSvgToSize(svg: string, w: number, h: number, opts: RenderOpts = {}): Canvas {
  const { w: sw, h: sh } = svgSize(svg)
  const zoom = Math.max(1, Math.ceil(Math.max(w / sw, h / sh) - 1e-6))
  const big = renderSvg(svg, { ...opts, zoom })
  if (big.w === w && big.h === h) return big
  return downscaleTo(big, w, h)
}
