/**
 * fills-ours.ts — the `fills.py` probe drawn by our renderer, slide by slide,
 * for a side-by-side with PowerPoint's export (`fills.sh`).
 *
 *   bun packages/shapes/tests/powerpoint/fills-ours.ts <fills.json> <out-dir>
 */
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Resvg } from '@resvg/resvg-js'
import { renderShapeSVG, type BlipEffect, type Fill, type FillToRect, type ShapeSpec } from '../../src/index.js'

const [, , metaPath, out] = process.argv
const meta: any[] = JSON.parse(readFileSync(metaPath, 'utf8'))
mkdirSync(out, { recursive: true })
const HERE = dirname(fileURLToPath(import.meta.url))
const pic = (f: string) => 'data:image/png;base64,' + readFileSync(join(HERE, 'assets', f)).toString('base64')
const PIC = pic('probe.png')
/** probe.png is 160 × 120 px: 80 × 60 pt at PowerPoint for Mac's 144 dpi */
const SIZE = (dpi = 144) => ({ w: (160 * 72) / dpi, h: (120 * 72) / dpi })

const rect = (v?: number[] | null): FillToRect | undefined => (v ? { l: v[0] / 1e5, t: v[1] / 1e5, r: v[2] / 1e5, b: v[3] / 1e5 } : undefined)
const stops = (s: [number, string][]) => s.map(([o, c]) => ({ offset: o, color: c }))
const WB = stops([[0, '#FFFFFF'], [1, '#1F4E79']])
const RB = stops([[0, '#FF0000'], [1, '#0000FF']])
const RYB = stops([[0, '#FF0000'], [0.5, '#FFFF00'], [1, '#0000FF']])

const EFFECTS: Record<string, BlipEffect[]> = {
  alphaBiLevel: [{ type: 'alphaBiLevel', thresh: 0.5 }],
  alphaCeiling: [{ type: 'alphaCeiling' }],
  alphaFloor: [{ type: 'alphaFloor' }],
  alphaInv: [{ type: 'alphaInv', color: '#7030A0' }],
  alphaMod: [{ type: 'alphaMod', effects: [{ type: 'alphaModFix', amt: 0.5 }] }],
  alphaModFix: [{ type: 'alphaModFix', amt: 0.4 }],
  alphaRepl: [{ type: 'alphaRepl', a: 0.5 }],
  biLevel: [{ type: 'biLevel', thresh: 0.5 }],
  blur: [{ type: 'blur', rad: 6, grow: false }],
  clrChange: [{ type: 'clrChange', from: '#DC2828', to: '#7030A0' }],
  clrRepl: [{ type: 'clrRepl', color: '#7030A0' }],
  duotone: [{ type: 'duotone', colors: ['#000080', '#FFFF00'] }],
  fillOverlay: [{ type: 'fillOverlay', blend: 'mult', color: '#00B0F0' }],
  grayscl: [{ type: 'grayscl' }],
  hsl: [{ type: 'hsl', hue: 90 }],
  lum: [{ type: 'lum', bright: 0.2, contrast: 0.4 }],
  tint: [{ type: 'tint', hue: 200, amt: 0.5 }],
  'lum-bright20': [{ type: 'lum', bright: 0.2 }],
  'lum-contrast40': [{ type: 'lum', contrast: 0.4 }],
  'lum-bright-30': [{ type: 'lum', bright: -0.3 }],
  'lum-contrast-30': [{ type: 'lum', contrast: -0.3 }],
  'hsl-hue90': [{ type: 'hsl', hue: 90 }],
  'hsl-h90-s100-l100': [{ type: 'hsl', hue: 90, sat: 1, lum: 1 }],
  'hsl-sat50': [{ type: 'hsl', sat: 0.5 }],
  'hsl-sat-50': [{ type: 'hsl', sat: -0.5 }],
  'hsl-lum30': [{ type: 'hsl', lum: 0.3 }],
  'hsl-lum-30': [{ type: 'hsl', lum: -0.3 }],
  'blur-grow': [{ type: 'blur', rad: 6, grow: true }],
  'blur-small': [{ type: 'blur', rad: 2 }],
}

function spec(m: any): ShapeSpec {
  let preset: ShapeSpec['preset'] = 'rect'
  let fill: Fill
  if (m.slide === 1) {
    if (m.name === 'shape-ctr-star') preset = 'star5'
    if (m.name === 'shape-ctr-oval') preset = 'ellipse'
    fill = { type: 'pathGradient', path: m.path, stops: WB, focus: rect(m.ftr) }
  } else if (m.slide === 2) {
    if (m.name === 'circle-3stop') fill = { type: 'pathGradient', path: 'circle', stops: RYB }
    else if (m.tile) fill = { type: 'linearGradient', angle: 0, stops: RB, tile: rect(m.tile) }
    else fill = { type: 'linearGradient', angle: m.ang ?? 0, stops: RYB, ...(m.scaled === 0 ? { scaled: false } : {}), ...(m.rws === 0 ? { rotWithShape: false } : {}) }
  } else if (m.slide === 3) {
    if (m.name === 'stretch-oval') preset = 'ellipse'
    const t = m.tile
    fill = {
      type: 'picture',
      src: m.dpi ? pic(`probe-${m.dpi}dpi.png`) : PIC,
      size: SIZE(m.dpi),
      ...(m.stretch ? { stretch: rect(m.stretch) } : {}),
      ...(m.src ? { crop: rect(m.src) } : {}),
      ...(t ? { tile: { tx: (t.tx ?? 0) / 12700, ty: (t.ty ?? 0) / 12700, sx: (t.sx ?? 1e5) / 1e5, sy: (t.sy ?? t.sx ?? 1e5) / 1e5, flip: t.flip, algn: t.algn } } : {}),
    }
  } else {
    fill = { type: 'picture', src: PIC, effects: EFFECTS[m.name.slice(3)] }
  }
  return { preset, w: m.w, h: m.h, fill, stroke: null, ...(m.rot ? { rotation: m.rot } : {}) }
}

const slides = new Map<number, string[]>()
meta.forEach((m, i) => {
  const r = renderShapeSVG(spec(m), { id: `s${i}`, at: { x: m.x, y: m.y } })
  const vb = /viewBox="([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+)"/.exec(r.svg)!.slice(1).map(Number)
  const inner = r.svg.replace('<svg ', `<svg overflow="visible" x="${m.x + vb[0]}" y="${m.y + vb[1]}" `)
  if (!slides.has(m.slide)) slides.set(m.slide, [])
  slides.get(m.slide)!.push(inner)
  writeFileSync(`${out}/s${m.slide}-${slides.get(m.slide)!.length}.svg`, r.svg)
})
for (const [n, items] of slides) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="720" height="540" viewBox="0 0 720 540"><rect width="720" height="540" fill="#fff"/>${items.join('')}</svg>`
  writeFileSync(`${out}/p-${n}.svg`, svg)
  writeFileSync(`${out}/p-${n}.png`, new Resvg(svg, { fitTo: { mode: 'zoom', value: 4 } }).render().asPng())
}
console.log('slides', [...slides.keys()].join(','))
