/**
 * measure/text.ts — the ONLY module that talks to vyaz.
 *
 * Everything above (`geometry/`, `paint/`) consumes the flat result of this
 * module: content size + a `TextLayout` (absolute-positioned spans) the Surface
 * can stamp directly. The chart works in pt; vyaz works in CSS px — the
 * conversion happens only here.
 *
 * Two implementations behind one `MeasureText`:
 *   - `mockMeasure`      — char-advance approximation, no fonts. Tests / smoke.
 *   - `createRichTextMeasure` — real proportional layout. The caller must have
 *     registered fonts first (vyaz's `fontMetricsProvider`), exactly like
 *     `core`'s `ensureFontsReady()`.
 */
import type { TextLayout, TextRunLike } from '../surface/types.js'

const PX_PER_PT = 96 / 72
const PT_PER_PX = 72 / 96

export interface MeasureOpts {
  /** Wrap width, pt. Omitted = single line, natural width. */
  maxWidth?: number
  /** Horizontal alignment within `maxWidth`. Default `'l'`. */
  align?: 'l' | 'c' | 'r'
  /** Default `true` when `maxWidth` is set. */
  wrap?: boolean
}

export interface MeasuredText {
  w: number
  h: number
  lines: number
  ascent: number
  layout: TextLayout
}

export type MeasureText = (runs: TextRunLike[], opts?: MeasureOpts) => MeasuredText

// ── mock ───────────────────────────────────────────────────

const CHAR_W = 0.5 // advance as a fraction of font size
const LINE_H = 1.2
const ASCENT = 0.8

export const mockMeasure: MeasureText = (runs, opts = {}) => {
  const text = runs.map((r) => r.text).join('')
  const fontSize = runs.reduce((m, r) => Math.max(m, r.fontSize), 0) || 12
  const lineH = fontSize * LINE_H
  const natural = runs.reduce((sum, r) => sum + r.text.length * r.fontSize * CHAR_W, 0)

  const wrap = opts.wrap ?? opts.maxWidth != null
  // When an alignment is requested against a maxWidth, the spans are positioned
  // for that alignment *within maxWidth* — the block box is then maxWidth wide
  // and the caller just translates it to the region origin (no re-centering).
  const aligned = opts.align != null && opts.maxWidth != null
  const w = aligned
    ? opts.maxWidth!
    : wrap && opts.maxWidth != null
      ? Math.min(natural, opts.maxWidth)
      : natural
  const lines =
    wrap && opts.maxWidth != null && opts.maxWidth > 0 ? Math.max(1, Math.ceil(natural / opts.maxWidth)) : 1
  const h = lines * lineH

  // Single-line span layout is enough for the mock (used by tests only).
  const spans: TextLayout['spans'] = []
  let x = align0(w, natural, opts.align)
  for (const r of runs) {
    spans.push({ x, y: fontSize * ASCENT, run: r })
    x += r.text.length * r.fontSize * CHAR_W
  }
  return { w, h, lines, ascent: fontSize * ASCENT, layout: { box: { w, h }, spans } }
  void text
}

function align0(boxW: number, contentW: number, align?: 'l' | 'c' | 'r'): number {
  if (align === 'c') return (boxW - contentW) / 2
  if (align === 'r') return boxW - contentW
  return 0
}

// ── vyaz ───────────────────────────────────────────────────

/**
 * Rich-text mode: a real measurer backed by the optional `@vyaz/core` peer
 * dependency (like echarts' SSR mode, opt-in). Imported lazily, so consumers
 * that only need `mockMeasure` never load it — and never need it installed.
 * Throws a clear error when the peer is missing.
 */
export async function createRichTextMeasure(): Promise<MeasureText> {
  let mod: any
  try {
    mod = await import('@vyaz/core')
  } catch {
    throw new Error(
      "charts: rich-text mode needs the optional peer dependency '@vyaz/core' — install it, or use mockMeasure.",
    )
  }
  return buildVyazMeasure(mod)
}

/** @deprecated Use {@link createRichTextMeasure}. */
export const createVyazMeasure = createRichTextMeasure

function buildVyazMeasure(mod: any): MeasureText {
  const { layoutTextFrame, DEFAULT_PARAGRAPH_STYLE } = mod

  return (runs, opts = {}) => {
    const children = runs.map((r) => ({
      type: 'text' as const,
      text: r.text,
      fontFamily: r.fontFamily || 'Arial',
      fontSize: (r.fontSize || 12) * PX_PER_PT,
      fontWeight: r.bold ? 'bold' : 'normal',
      fontStyle: r.italic ? 'italic' : 'normal',
      color: r.color || '#000000',
    }))
    const alignment = opts.align === 'c' ? 'center' : opts.align === 'r' ? 'right' : 'left'
    const paragraph = {
      style: { ...DEFAULT_PARAGRAPH_STYLE, alignment, spaceBefore: 0, spaceAfter: 0 },
      children,
    }
    const wrap = opts.wrap ?? opts.maxWidth != null
    const frame = {
      width: opts.maxWidth != null ? opts.maxWidth * PX_PER_PT : undefined,
      wrap,
      paragraphs: [paragraph],
    }
    const res = layoutTextFrame(frame, { mode: 'office', onMissingFont: 'substitute' })

    const spans: TextLayout['spans'] = []
    for (const line of res.lines as any[]) {
      const baseY = (line.y + line.baseline) * PT_PER_PX
      for (const sp of line.spans as any[]) {
        if (!sp.text || sp.type === 'space') continue
        const st = sp.style ?? {}
        // vyaz `Span.x` is absolute within the frame (already includes the
        // line's alignment offset), despite the "offset from Line.x" doc.
        spans.push({
          x: sp.x * PT_PER_PX,
          y: baseY,
          run: {
            text: sp.text,
            fontFamily: st.fontFamily || 'Arial',
            fontSize: (st.fontSize ?? sp.fontMetrics?.fontSize ?? 12) * PT_PER_PX,
            bold: st.fontWeight === 'bold' || st.fontWeight >= 600,
            italic: st.fontStyle === 'italic',
            color: st.color || '#000000',
          },
        })
      }
    }
    const contentW = res.content.width * PT_PER_PX
    const h = res.content.height * PT_PER_PX
    const ascent = (res.lines[0]?.ascent ?? res.lines[0]?.baseline ?? 0) * PT_PER_PX
    // vyaz already positions spans for `alignment` within the frame width — so
    // when aligned, the block box IS the frame width (span x carries the rest).
    const aligned = opts.align != null && opts.maxWidth != null
    const w = aligned ? opts.maxWidth! : contentW
    return { w, h, lines: res.lines.length, ascent, layout: { box: { w, h }, spans } }
  }
}
