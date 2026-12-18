/**
 * lines-ours.ts — the `lines.py` probe drawn by our renderer, slide by slide,
 * for a side-by-side with PowerPoint's export (`lines.sh`).
 *
 *   bun packages/shapes/tests/powerpoint/lines-ours.ts <lines.json> <out-dir>
 */
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { Resvg } from '@resvg/resvg-js'
import { renderShapeSVG, type ShapeSpec } from '../../src/index.js'

const [, , metaPath, out] = process.argv
const meta: any[] = JSON.parse(readFileSync(metaPath, 'utf8'))
mkdirSync(out, { recursive: true })
const cap = (c?: string) => (c === 'rnd' ? 'round' : c === 'sq' ? 'square' : c === 'flat' ? 'butt' : undefined)
const end = (e?: [string, string, string]) => (e ? { type: e[0] as any, w: e[1] as any, len: e[2] as any } : undefined)

function spec(m: any): { spec: ShapeSpec; x: number; y: number } {
  const black = '#000000'
  if (m.kind === 'line') {
    const w = Math.max(1, Math.abs(m.x2 - m.x1))
    const h = Math.max(1, Math.abs(m.y2 - m.y1))
    return {
      x: Math.min(m.x1, m.x2),
      y: Math.min(m.y1, m.y2),
      spec: {
        preset: 'rect', w, h, fill: null,
        custom: { paths: [{ cmds: [['M', 0, 0], ['L', m.x2 - m.x1, m.y2 - m.y1]], w, h }] },
        stroke: { color: black, width: m.w, dash: m.dash, cap: cap(m.cap), head: end(m.headEnd), tail: end(m.tailEnd) },
      },
    }
  }
  if (m.kind === 'rect') {
    const s: ShapeSpec = { preset: 'rect', w: m.w, h: m.h, fill: m.algn ? { type: 'solid', color: '#FFFFFF' } : null, stroke: { color: black, width: m.lw } }
    if (m.cmpd) s.stroke!.compound = m.cmpd
    if (m.algn) s.stroke!.align = m.algn
    if (m.name === 'grad-line') s.stroke!.paint = { type: 'linearGradient', angle: 0, stops: [{ offset: 0, color: '#FF0000' }, { offset: 1, color: '#0000FF' }] }
    if (m.name === 'patt-line') s.stroke!.paint = { type: 'pattern', preset: 'wdDnDiag' }
    return { x: m.x, y: m.y, spec: s }
  }
  if (m.kind === 'tri') {
    return {
      x: m.x, y: m.y,
      spec: { preset: 'triangle', w: m.w, h: m.h, fill: null, stroke: { color: black, width: m.lw, join: m.lim ? 'miter' : m.join, ...(m.lim ? { miterLimit: m.lim / 100000 } : {}) } },
    }
  }
  if (m.kind === 'gradfill')
    return { x: m.x, y: m.y, spec: { preset: 'rect', w: m.w, h: m.h, fill: { type: 'linearGradient', angle: 0, stops: m.stops.map(([o, c]: [number, string]) => ({ offset: o, color: '#' + c })) }, stroke: null } }
  return { x: m.x, y: m.y, spec: { preset: 'rect', w: m.w, h: m.h, fill: { type: 'pattern', preset: m.name.slice(5) }, stroke: null } }
}

const slides = new Map<number, string[]>()
meta.forEach((m, i) => {
  const { spec: s, x, y } = spec(m)
  const r = renderShapeSVG(s, { id: `s${i}`, at: { x, y } })
  const vb = /viewBox="([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+)"/.exec(r.svg)!.slice(1).map(Number)
  const inner = r.svg.replace("<svg ", `<svg overflow="visible" x="${x + vb[0]}" y="${y + vb[1]}" `)
  if (!slides.has(m.slide)) slides.set(m.slide, [])
  slides.get(m.slide)!.push(inner)
})
for (const [n, items] of slides) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="720" height="540" viewBox="0 0 720 540"><rect width="720" height="540" fill="#fff"/>${items.join('')}</svg>`
  writeFileSync(`${out}/p-${n}.svg`, svg)
  writeFileSync(`${out}/p-${n}.png`, new Resvg(svg, { fitTo: { mode: 'zoom', value: 4 } }).render().asPng())
}
console.log('slides', [...slides.keys()].join(','))
