/**
 * artifacts.ts — persist an analysis run: PNGs (isolated element renders,
 * region crops, magenta looks-same diffs), analysis.json and analysis.md.
 *
 * Only writing is async (looks-same file diffs); scoring stays pure/sync.
 */
import { mkdirSync, writeFileSync, existsSync } from 'node:fs'
import { resolve } from 'node:path'
import type { Canvas, Box } from './types.js'
import type { SvgAnalysis } from './analyze.js'
import { renderSvgToSize, type RenderOpts } from './raster.js'
import { writePng } from './png.js'
import { pixelMatch, looksSameCompare } from './pixel.js'
import { analyzeShapeDiff, formatShapeDiff } from './shape-diff.js'
import { analysisMarkdown, sanitizeFile } from './report.js'

export interface ElementArtifact {
  id: string
  diffEqual: boolean
  diffBounds: { left: number; top: number; right: number; bottom: number } | null
}

export interface WrittenAnalysis {
  analysisJsonPath: string
  analysisMdPath: string
  elements: ElementArtifact[]
}

async function looksSameOn(
  refPath: string,
  oursPath: string,
  diffPath: string,
): Promise<{ equal: boolean; diffBounds: { left: number; top: number; right: number; bottom: number } | null }> {
  if (!existsSync(refPath) || !existsSync(oursPath)) return { equal: true, diffBounds: null }
  return looksSameCompare(refPath, oursPath, diffPath)
}

function writeCropAsPng(path: string, canvas: Canvas, box: Box): void {
  const x0 = Math.max(0, Math.round(box.x))
  const y0 = Math.max(0, Math.round(box.y))
  const w = Math.max(1, Math.min(canvas.w, Math.round(box.w)))
  const h = Math.max(1, Math.min(canvas.h, Math.round(box.h)))
  const data = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const src = ((y0 + y) * canvas.w + x0) * 4
    data.set(canvas.data.subarray(src, src + w * 4), y * w * 4)
  }
  writePng(path, w, h, data)
}

/** Persist a full svg-vs-reference analysis run into `dir`. */
export async function writeSvgAnalysis(
  dir: string,
  name: string,
  analysis: SvgAnalysis,
  svg: string,
  ref: Canvas,
  renderOpts?: RenderOpts,
): Promise<WrittenAnalysis> {
  mkdirSync(dir, { recursive: true })

  // whole-image artifacts
  const wholeOurs = renderSvgToSize(svg, ref.w, ref.h, renderOpts)
  writePng(resolve(dir, 'ref.png'), ref.w, ref.h, ref.data)
  writePng(resolve(dir, 'ours.png'), wholeOurs.w, wholeOurs.h, wholeOurs.data)
  const whole = pixelMatch(wholeOurs, ref)
  writeFileSync(resolve(dir, 'reference-pixelmatch.png'), whole.diffPng)
  await looksSameOn(resolve(dir, 'ref.png'), resolve(dir, 'ours.png'), resolve(dir, 'reference-diff.png'))

  const elements: ElementArtifact[] = []
  for (const row of analysis.elements) {
    const v = row.verdict
    if (!v.bbox || !row.regionOurs || !row.regionRef) continue
    const safe = sanitizeFile(v.id)
    const ed = resolve(dir, 'elements', safe)
    mkdirSync(ed, { recursive: true })
    writeCropAsPng(resolve(ed, 'ours.png'), row.oursCanvas, v.bbox)
    writeCropAsPng(resolve(ed, 'ref.png'), ref, v.bbox)
    const ls = await looksSameOn(resolve(ed, 'ref.png'), resolve(ed, 'ours.png'), resolve(ed, 'diff.png'))
    elements.push({ id: v.id, diffEqual: ls.equal, diffBounds: ls.diffBounds })
  }

  const analysisJsonPath = resolve(dir, 'analysis.json')
  writeFileSync(
    analysisJsonPath,
    JSON.stringify(
      {
        name,
        totalMatchPct: analysis.totalMatchPct,
        totalChangedPx: analysis.totalChangedPx,
        totalPx: analysis.totalPx,
        blobCount: analysis.blobCount,
        missingBlobs: analysis.missingBlobs,
        elements: analysis.elements.map((r) => r.verdict),
      },
      null,
      2,
    ) + '\n',
  )
  const analysisMdPath = resolve(dir, 'analysis.md')
  writeFileSync(analysisMdPath, analysisMarkdown(name, analysis))
  return { analysisJsonPath, analysisMdPath, elements }
}

/** Persist a plain two-PNG comparison (whole-image shape diff). */
export async function writePngComparison(dir: string, name: string, ours: Canvas, ref: Canvas): Promise<string> {
  mkdirSync(dir, { recursive: true })
  writePng(resolve(dir, 'ours.png'), ours.w, ours.h, ours.data)
  writePng(resolve(dir, 'ref.png'), ref.w, ref.h, ref.data)
  const total = pixelMatch(ours, ref)
  writeFileSync(resolve(dir, 'reference-pixelmatch.png'), total.diffPng)
  await looksSameOn(resolve(dir, 'ref.png'), resolve(dir, 'ours.png'), resolve(dir, 'reference-diff.png'))

  const w = Math.min(ours.w, ref.w)
  const h = Math.min(ours.h, ref.h)
  const d = analyzeShapeDiff(
    cropTopLeft(ours, w, h),
    cropTopLeft(ref, w, h),
    w,
    h,
  )
  const md = resolve(dir, 'analysis.md')
  const head =
    `pixelmatch: **${total.matchPct.toFixed(1)}%** (${total.changedPx}/${w * h} px differ)\n\n` +
    formatShapeDiff(name, d)
  writeFileSync(md, head)
  writeFileSync(
    resolve(dir, 'analysis.json'),
    JSON.stringify({ name, matchPct: +total.matchPct.toFixed(1), changedPx: total.changedPx, shape: d }, null, 2) + '\n',
  )
  return md
}

function cropTopLeft(c: Canvas, w: number, h: number): Uint8Array {
  const data = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const src = y * c.w * 4
    data.set(c.data.subarray(src, src + w * 4), y * w * 4)
  }
  return data
}
