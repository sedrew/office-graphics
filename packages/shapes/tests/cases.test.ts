/**
 * cases.test.ts — golden corpus for the shape renderer.
 *
 *   cases/<group>/<case>/
 *     input.json       { spec: ShapeSpec, opts?: RenderOpts, minMatch?: number }
 *     expected.svg     our render — exact string compare                (hard gate)
 *     reference.json   PowerPoint's outline of the same preset          (powerpoint/run.sh)
 *
 *   bun run test:shapes:cases          # verify
 *   bun run test:shapes:cases:update   # (re)write expected.svg
 *
 * PowerPoint parity: the reference outline goes through OUR renderer with the
 * case's own spec (`spec.custom` = PowerPoint's paths), so paint, effects and
 * transforms are identical and only geometry can differ. Both are rasterised
 * in one frame → pixel match % + silhouette analysis (`analyzeShapeDiff`).
 * Informational unless the case sets `minMatch` — then it also fails on a
 * structural flag (MIRRORED / ROTATED180 / HOLE / AREA / SHIFTED …).
 * Per-case images land in `<case>/__diffs__/`, the ranking in
 * `tests/.out/parity-report.md` (both git-ignored).
 */
import { describe, test, expect, afterAll } from 'vitest'
import { readdirSync, readFileSync, writeFileSync, existsSync, mkdirSync, statSync } from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import pixelmatch from 'pixelmatch'
import { fromD } from '@office-graphics/core/path/index.js'
import { renderSvg, encodePng, analyzeShapeDiff, formatShapeDiff } from '@office-graphics/parity-analyze'
import { renderShapeSVG, type ShapeSpec, type RenderOpts, type CustomPath } from '../src/index.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const DIR = resolve(HERE, 'cases')
const OUT = resolve(HERE, '.out')
const UPDATE = process.env.UPDATE_SNAPSHOTS === '1'
/** px per pt for the parity raster. */
const SCALE = 2

interface CaseInput {
  spec: ShapeSpec
  opts?: RenderOpts
  /** Fail when PowerPoint parity drops below this % (or on a structural flag). */
  minMatch?: number
}

interface Reference {
  app: string
  /** PowerPoint `AutoShapeType`. */
  type: number
  /** Effective `Adjustments`, PowerPoint units. */
  adj: number[]
  paths: { w: number; h: number; d: string; fill?: CustomPath['fill']; stroke?: false }[]
}

const cases: { name: string; dir: string }[] = readdirSync(DIR)
  .filter((g) => !g.startsWith('_') && statSync(resolve(DIR, g)).isDirectory())
  .sort()
  .flatMap((g) =>
    readdirSync(resolve(DIR, g))
      .sort()
      .filter((c) => existsSync(resolve(DIR, g, c, 'input.json')))
      .map((c) => ({ name: `${g}/${c}`, dir: resolve(DIR, g, c) })),
  )

type Frame = [number, number, number, number]
const viewBox = (svg: string): Frame => svg.match(/viewBox="([^"]+)"/)![1].split(' ').map(Number) as Frame
const union = (a: Frame, b: Frame): Frame => {
  const x = Math.min(a[0], b[0])
  const y = Math.min(a[1], b[1])
  return [x, y, Math.max(a[0] + a[2], b[0] + b[2]) - x, Math.max(a[1] + a[3], b[1] + b[3]) - y]
}
/** Rasterise `svg` into frame `f` (pt) at SCALE → white-backed RGBA. */
function raster(svg: string, f: Frame): Uint8Array {
  const framed = svg.replace(/viewBox="[^"]+" width="[^"]+" height="[^"]+"/, `viewBox="${f.join(' ')}" width="${f[2]}" height="${f[3]}"`)
  return renderSvg(framed, { zoom: SCALE, loadSystemFonts: false }).data
}

interface Row {
  name: string
  pct: number
  iou: number
  chamfer: number
  flags: string
}
const rows: Row[] = []

afterAll(() => {
  if (!rows.length) return
  rows.sort((a, b) => a.pct - b.pct)
  const L = [
    '# Shape parity vs PowerPoint',
    '',
    `${rows.length} cases · ${rows.filter((r) => r.pct >= 99).length} at ≥ 99 % · worst \`${rows[0].name}\` ${rows[0].pct.toFixed(1)} %`,
    '',
    '| case | match % | IoU | Chamfer px | flags | ours · PowerPoint · diff |',
    '| --- | --- | --- | --- | --- | --- |',
    ...rows.map((r) => {
      const d = `../cases/${r.name}/__diffs__`
      return (
        `| \`${r.name}\` | **${r.pct.toFixed(1)}** | ${r.iou.toFixed(3)} | ${r.chamfer.toFixed(2)} | ${r.flags} | ` +
        `![](${d}/ours.png) ![](${d}/powerpoint.png) ![](${d}/diff.png) |`
      )
    }),
  ]
  mkdirSync(OUT, { recursive: true })
  writeFileSync(resolve(OUT, 'parity-report.md'), L.join('\n') + '\n')
})

describe('shape cases', () => {
  test('corpus is not empty', () => expect(cases.length).toBeGreaterThan(0))

  for (const { name, dir } of cases) {
    const input = JSON.parse(readFileSync(resolve(dir, 'input.json'), 'utf8')) as CaseInput

    test(`${name} — SVG snapshot`, () => {
      const svg = renderShapeSVG(input.spec, input.opts).svg + '\n'
      const snap = resolve(dir, 'expected.svg')
      if (UPDATE || !existsSync(snap)) writeFileSync(snap, svg)
      else expect(svg).toBe(readFileSync(snap, 'utf8'))
    })

    const refFile = resolve(dir, 'reference.json')
    if (!existsSync(refFile)) continue
    const gate = input.minMatch != null

    test(`${name} — PowerPoint parity${gate ? '' : ' (informational)'}`, () => {
      const ref = JSON.parse(readFileSync(refFile, 'utf8')) as Reference
      const custom = {
        paths: ref.paths.map((p) => ({ cmds: fromD(p.d), w: p.w, h: p.h, fill: p.fill, stroke: p.stroke })),
      }
      const ours = renderShapeSVG(input.spec).svg
      const theirs = renderShapeSVG({ ...input.spec, custom }).svg
      const f = union(viewBox(ours), viewBox(theirs))
      const w = Math.round(f[2] * SCALE)
      const h = Math.round(f[3] * SCALE)
      const a = raster(ours, f)
      const b = raster(theirs, f)

      const diffPng = new Uint8Array(w * h * 4)
      const changed = pixelmatch(a, b, diffPng, w, h, { threshold: 0.1, includeAA: false })
      const pct = (1 - changed / (w * h)) * 100
      const diff = analyzeShapeDiff(a, b, w, h)

      const dd = resolve(dir, '__diffs__')
      mkdirSync(dd, { recursive: true })
      writeFileSync(resolve(dd, 'ours.png'), encodePng(w, h, a))
      writeFileSync(resolve(dd, 'powerpoint.png'), encodePng(w, h, b))
      writeFileSync(resolve(dd, 'diff.png'), encodePng(w, h, diffPng))
      writeFileSync(resolve(dd, 'analysis.md'), formatShapeDiff(name, diff, pct))
      rows.push({ name, pct, iou: diff.fill.iou, chamfer: diff.contour.chamferMeanPx, flags: diff.flags.join(' · ') || '—' })

      if (!gate) return
      expect(diff.flags, `${name}: structural mismatch (see __diffs__/analysis.md)`).toEqual([])
      expect(pct, `${name}: PowerPoint parity`).toBeGreaterThanOrEqual(input.minMatch!)
    })
  }
})
