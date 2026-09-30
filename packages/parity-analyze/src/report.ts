/**
 * report.ts — markdown rendering of an SvgAnalysis (element verdicts), in the
 * style of the shapes parity report: worst-first rows, images per unit.
 */
import type { Verdict } from './types.js'
import type { SvgAnalysis, ElementRow } from './analyze.js'

export function flagsText(v: Verdict): string {
  const parts: string[] = []
  if (v.pairState !== 'paired') parts.push(v.pairState.toUpperCase())
  for (const f of v.flags) if (!parts.includes(f)) parts.push(f)
  return parts.length ? parts.join(' · ') : '—'
}

export function structureText(v: Verdict): string {
  if (!v.structure) return '—'
  return `IoU ${v.structure.fillIou.toFixed(3)} · Ch ${v.structure.chamferMeanPx.toFixed(1)}`
}

function sortWorst(rows: ElementRow[]): ElementRow[] {
  return [...rows].sort((a, b) => a.verdict.matchPct - b.verdict.matchPct)
}

export function elementRowMd(r: ElementRow): string {
  const v = r.verdict
  const bb = v.bbox ? `[${Math.round(v.bbox.x)},${Math.round(v.bbox.y)} ${Math.round(v.bbox.w)}×${Math.round(v.bbox.h)}]` : '—'
  const shift = v.misplaced ? 'MOVED' : `(${v.shift[0]},${v.shift[1]})`
  const pair = v.pair ? `#${v.pair.blobId} ${v.pair.state}` : v.pairState
  return (
    `| \`${v.id}\` | ${v.role || '—'} | **${v.matchPct.toFixed(1)}** | ${v.shapePct.toFixed(1)} | ` +
    `${Math.min(100, v.ofDiffPct).toFixed(1)} | ${shift} | ${v.colorDelta.toFixed(1)} | ${pair} | ` +
    `${structureText(v)} | ${flagsText(v)} | ${bb} |`
  )
}

export function analysisMarkdown(name: string, a: SvgAnalysis, imgBase = ''): string {
  const rows = sortWorst(a.elements).filter((r) => r.verdict.bbox)
  const worst = rows[0]
  const bad = rows.filter((r) => r.verdict.matchPct < 97).length
  const L: string[] = []
  L.push(`# ${name} — element parity analysis`, '')
  L.push(
    `_total match **${a.totalMatchPct.toFixed(1)}%** (${a.totalChangedPx}/${a.totalPx} px differ) · ` +
      `${a.blobCount} reference objects · ${a.elements.length} elements · ` +
      `${bad} below 97%${worst ? ` · worst \`${worst.el.id}\` ${worst.verdict.matchPct.toFixed(1)}%` : ''}` +
      (a.missingBlobs.length ? ` · ⚠ ${a.missingBlobs.length} reference objects undrawn_` : '_'),
    '',
  )
  if (a.missingBlobs.length) {
    L.push(
      '**Reference objects our render does not cover** (MISSING — displaced/absent elements leave their slot undrawn):',
      '',
      '| blob | px | coverage |',
      '| --- | --- | --- |',
      ...a.missingBlobs.map((b) => `| #${b.id} | ${b.px} | ${b.coveragePct.toFixed(0)}% |`),
      '',
    )
  }
  L.push('| element | role | match | shape | %ofDiff | shift px | ΔE | pair | structure | flags | bbox |')
  L.push('| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |')
  for (const r of rows) L.push(elementRowMd(r))
  L.push('', '---', '')
  for (const r of rows) {
    const v = r.verdict
    const safe = sanitizeFile(v.id)
    L.push(`## \`${v.id}\` — ${v.matchPct.toFixed(1)} %  ·  ${flagsText(v)}`, '')
    L.push('| reference (region) | ours (isolated) | diff (magenta) |')
    L.push('| --- | --- | --- |')
    L.push(`| ![](${imgBase}elements/${safe}/ref.png) | ![](${imgBase}elements/${safe}/ours.png) | ![](${imgBase}elements/${safe}/diff.png) |`)
    L.push('')
  }
  return L.join('\n') + '\n'
}

export function sanitizeFile(s: string): string {
  return s.replace(/[^A-Za-z0-9._-]/g, '_')
}

export interface AggregateRow {
  name: string
  matchPct: number
  changedPx: number
  totalPx: number
  /** relative path of the run's dir (for image links) */
  dir?: string
}

/** Worst-first aggregate report in the shapes parity-report style. */
export function aggregateMarkdown(rows: AggregateRow[], title = 'Parity report'): string {
  const sorted = [...rows].sort((a, b) => a.matchPct - b.matchPct)
  const n99 = sorted.filter((r) => r.matchPct >= 99).length
  const worst = sorted[0]
  const L: string[] = []
  L.push(`# ${title}`, '')
  L.push(
    `_${new Date().toISOString().slice(0, 16).replace('T', ' ')}_ · ${sorted.length} runs · ` +
      `${n99} at ≥ 99 %${worst ? ` · worst ${worst.name} ${worst.matchPct.toFixed(1)}%` : ''}`,
    '',
  )
  L.push('| run | match % | px differ |')
  L.push('| --- | --- | --- |')
  for (const r of sorted) {
    const mark = r.matchPct < 92 ? ' ⚠️' : ''
    const img = r.dir ? ` · ![](${r.dir}/reference-diff.png)` : ''
    L.push(`| \`${r.name}\` | **${r.matchPct.toFixed(1)}**${mark} | ${r.changedPx}/${r.totalPx} |${img}`)
  }
  return L.join('\n') + '\n'
}

