/**
 * render-png.ts — rasterize a chart SVG string to a PNG buffer.
 *
 * `@resvg/resvg-js` (Rust `resvg`, prebuilt napi — no system libs). Our SVG
 * positions every `<text>` at an absolute x/y from vyaz metrics, so resvg only
 * stamps glyphs — feeding it the same fonts the vyaz measurer used keeps text
 * pixel-stable. Unifont is preferred (see `fonts.ts`). Output is deterministic.
 */
import { Resvg } from '@resvg/resvg-js'
import { FONT_FILES, FONTS_PINNED, DEFAULT_FONT_FAMILY } from './fonts.js'

export { FONTS_PINNED }

export interface RenderPngOpts {
  /** Uniform scale factor applied to the SVG's own pt size. Default 1. */
  scale?: number
  /** Paint behind the (transparent) chart. Default white — matches slide exports. */
  background?: string
}

export function svgToPng(svg: string, opts: RenderPngOpts = {}): Buffer {
  const r = new Resvg(svg, {
    background: opts.background ?? '#ffffff',
    fitTo: { mode: 'zoom', value: opts.scale ?? 1 },
    font:
      FONT_FILES.length > 0
        ? { fontFiles: FONT_FILES, loadSystemFonts: false, defaultFontFamily: DEFAULT_FONT_FAMILY }
        : { loadSystemFonts: true, defaultFontFamily: 'Arial' },
  })
  return r.render().asPng()
}
