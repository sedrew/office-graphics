/**
 * effects-ours.ts — the `effects.py` probe drawn by our renderer (each item's
 * effect XML parsed back into `Effect`s), slide by slide, for a side-by-side
 * with PowerPoint's export (`effects.sh [deck2]`).
 *
 *   bun packages/shapes/tests/powerpoint/effects-ours.ts <effects.json> <out-dir>
 */
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { Resvg } from '@resvg/resvg-js'
import { renderShapeSVG, type ShapeSpec, type Effect } from '../../src/index.js'

const [, , metaPath, out] = process.argv
const meta: any[] = JSON.parse(readFileSync(metaPath, 'utf8'))
mkdirSync(out, { recursive: true })

interface El {
  tag: string
  at: Record<string, string>
  kids: El[]
}
/** A tiny XML reader for the probe's own markup (elements + attributes, no text). */
function parse(xml: string): El[] {
  const root: El = { tag: '#', at: {}, kids: [] }
  const stack = [root]
  for (const m of xml.matchAll(/<(\/?)(?:a:)?(\w+)([^>]*?)(\/?)>/g)) {
    if (m[1]) {
      stack.pop()
      continue
    }
    const at: Record<string, string> = {}
    for (const a of m[3].matchAll(/(\w+)="([^"]*)"/g)) at[a[1]] = a[2]
    const el: El = { tag: m[2], at, kids: [] }
    stack[stack.length - 1].kids.push(el)
    if (!m[4]) stack.push(el)
  }
  return root.kids
}
const num = (v: string | undefined, k: number, d?: number) => (v == null ? d : Number(v) / k)
const color = (e: El) => {
  const c = e.kids.find((k) => k.tag === 'srgbClr')
  const a = c?.kids.find((k) => k.tag === 'alpha')
  return { color: '#' + (c?.at.val ?? '000000'), ...(a ? { alpha: Number(a.at.val) / 1e5 } : {}) }
}
function effect(e: El): Effect | null {
  const A = e.at
  switch (e.tag) {
    case 'outerShdw':
      return {
        kind: 'outerShadow', blurRad: num(A.blurRad, 12700, 0)!, dist: num(A.dist, 12700, 0)!, dir: num(A.dir, 60000, 0)!, ...color(e),
        ...(A.sx ? { sx: +A.sx / 1e5 } : {}), ...(A.sy ? { sy: +A.sy / 1e5 } : {}), ...(A.kx ? { kx: +A.kx / 60000 } : {}), ...(A.ky ? { ky: +A.ky / 60000 } : {}),
        ...(A.algn ? { algn: A.algn as any } : {}), ...(A.rotWithShape !== '0' ? { rotWithShape: true } : {}), // OOXML default: true
      }
    case 'innerShdw':
      return { kind: 'innerShadow', blurRad: num(A.blurRad, 12700, 0)!, dist: num(A.dist, 12700, 0)!, dir: num(A.dir, 60000, 0)!, ...color(e) }
    case 'glow':
      return { kind: 'glow', rad: num(A.rad, 12700, 0)!, ...color(e) }
    case 'softEdge':
      return { kind: 'softEdge', rad: num(A.rad, 12700, 0)! }
    case 'blur':
      return { kind: 'blur', rad: num(A.rad, 12700, 0)!, grow: A.grow !== '0' }
    case 'prstShdw':
      return { kind: 'presetShadow', preset: Number(A.prst.replace('shdw', '')), dist: num(A.dist, 12700, 0)!, dir: num(A.dir, 60000, 0)!, ...color(e) }
    case 'reflection':
      return {
        kind: 'reflection', blurRad: num(A.blurRad, 12700, 0)!, dist: num(A.dist, 12700, 0)!,
        startAlpha: num(A.stA, 1e5, 1)!, endAlpha: num(A.endA, 1e5, 0)!, startPos: num(A.stPos, 1e5, 0)!, endPos: num(A.endPos, 1e5, 1)!,
        dir: num(A.dir, 60000, 0)!, fadeDir: num(A.fadeDir, 60000, 90)!, sx: num(A.sx, 1e5, 1)!, sy: num(A.sy, 1e5, 1)!,
        kx: num(A.kx, 60000, 0)!, ky: num(A.ky, 60000, 0)!, algn: (A.algn ?? 'b') as any, rotWithShape: A.rotWithShape !== '0',
      }
    case 'fillOverlay': {
      const sf = e.kids.find((k) => k.tag === 'solidFill')
      const gf = e.kids.find((k) => k.tag === 'gradFill')
      if (sf) return { kind: 'fillOverlay', blend: A.blend as any, fill: color(sf) }
      const stops = gf!.kids.find((k) => k.tag === 'gsLst')!.kids.map((g) => ({ offset: +g.at.pos / 1e5, ...color(g) }))
      const lin = gf!.kids.find((k) => k.tag === 'lin')
      return { kind: 'fillOverlay', blend: A.blend as any, fill: { angle: +(lin?.at.ang ?? 0) / 60000, stops } }
    }
    case 'effectDag':
      return { kind: 'effectDag', type: (A.type ?? 'sib') as any, effects: e.kids.map(effect).filter((x): x is Effect => !!x) }
  }
  return null
}
function effects(xml: string): Effect[] {
  const top = parse(xml)
  const list = top[0]?.tag === 'effectLst' ? top[0].kids : top
  return list.map(effect).filter((x): x is Effect => !!x)
}
function fillOf(xml: string): ShapeSpec['fill'] {
  if (!xml || xml.includes('noFill')) return null
  if (xml.includes('gradFill'))
    return { type: 'linearGradient', angle: 0, stops: [{ offset: 0, color: '#FFFFFF' }, { offset: 1, color: '#1F4E79' }] }
  return { type: 'solid', color: '#4472C4' }
}

const slides = new Map<number, string[]>()
meta.forEach((m, i) => {
  const outline = (m.effects as string).includes('prstShdw') && !m.fill
  const spec: ShapeSpec = {
    preset: m.custom ? 'rect' : (m.preset ?? (m.name.includes('star') ? 'star5' : 'rect')),
    ...(m.custom ? { custom: { paths: [{ w: m.custom.w, h: m.custom.h, cmds: m.custom.cmds }] } } : {}),
    ...(m.flipH ? { flipH: true } : {}),
    w: m.w,
    h: m.h,
    fill: m.fill != null ? fillOf(m.fill) : outline ? null : { type: 'solid', color: '#4472C4' },
    stroke: m.line ? { color: '#1F3864', width: m.line } : m.fill == null && outline ? { color: '#4472C4', width: 2 } : null,
    effects: effects(m.effects),
    ...(m.rot ? { rotation: m.rot } : {}),
  }
  const r = renderShapeSVG(spec, { id: `s${i}`, at: { x: m.x, y: m.y } })
  const vb = /viewBox="([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+)"/.exec(r.svg)!.slice(1).map(Number)
  const inner = r.svg.replace('<svg ', `<svg overflow="visible" x="${m.x + vb[0]}" y="${m.y + vb[1]}" `)
  if (!slides.has(m.slide)) slides.set(m.slide, [])
  slides.get(m.slide)!.push(inner)
})
for (const [k, items] of slides) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="720" height="540" viewBox="0 0 720 540"><rect width="720" height="540" fill="#fff"/>${items.join('')}</svg>`
  writeFileSync(`${out}/p-${k}.svg`, svg)
  writeFileSync(`${out}/p-${k}.png`, new Resvg(svg, { fitTo: { mode: 'zoom', value: 4 } }).render().asPng())
}
console.log('slides', [...slides.keys()].join(','))
