/**
 * cases.test.ts — golden corpus runner (mirrors vyaz's tests/cases/ idea).
 *
 * Each cases/<case>/input.json = { width, height, theme?, spec: ChartSpec }.
 * Per case:
 *   1. render SVG, string-compare to expected.svg              (hard gate)
 *   2. SVG -> PNG (resvg), looks-same vs expected.png          (hard gate, our own regression)
 *   3. if reference.png exists: looks-same vs it               (informational — PowerPoint export)
 *
 *   bun run test:cases            # verify
 *   bun run test:cases:update     # (re)generate expected.svg + expected.png
 */
import { describe, test as vitestTest, expect, beforeAll } from 'vitest'
import {
  readdirSync,
  readFileSync,
  writeFileSync,
  existsSync,
  mkdirSync,
  statSync,
} from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import looksSame from 'looks-same'
import sharp from 'sharp'
import pixelmatch from 'pixelmatch'
import { PNG } from 'pngjs'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { createVyazMeasure, type MeasureText } from '../src/measure/text.js'
import { registerTestFonts, fontAvailable } from './fonts.js'
import { svgToPng, FONTS_PINNED } from './render-png.js'
import { analyzeDiff } from './diff-analyze.js'

const DIR = resolve(dirname(fileURLToPath(import.meta.url)), 'cases')
const UPDATE = process.env.UPDATE_SNAPSHOTS === '1'

let measure: MeasureText
beforeAll(async () => {
  await registerTestFonts()
  measure = await createVyazMeasure()
})

interface CaseInput {
  width: number
  height: number
  theme?: Record<string, unknown>
  /** PNG scale for expected.png (crispness). Default 1. */
  pngScale?: number
  spec: ChartSpec
  reference?: {
    tolerance?: number
    gate?: boolean
    /** [x, y, w, h] as fractions of reference.png, isolating the chart. */
    crop?: [number, number, number, number]
    /** Fail the parity test if pixel match drops below this %. 0 = informational. */
    minMatch?: number
    /** Run the per-element diff analysis when total match is below this %. Default 99. */
    analyzeBelow?: number
    note?: string
  }
}

/** Return an RGBA Uint8Array of the top-left w×h of a decoded PNG. */
function cropTo(p: PNG, w: number, h: number): Uint8Array {
  if (p.width === w && p.height === h) return p.data
  const out = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const src = y * p.width * 4
    out.set(p.data.subarray(src, src + w * 4), y * w * 4)
  }
  return out
}

/** Cases live either flat under `cases/<name>/` or one level deep under a
 *  category folder (`cases/<category>/<name>/`) — `name` carries the
 *  category prefix (`bar/bar-clustered`) so it stays unique across folders. */
function findCases(dir: string, prefix = ''): { name: string; dir: string }[] {
  const out: { name: string; dir: string }[] = []
  for (const d of readdirSync(dir)) {
    if (d.startsWith('_')) continue
    const full = resolve(dir, d)
    if (!statSync(full).isDirectory()) continue
    if (existsSync(resolve(full, 'input.json'))) out.push({ name: prefix + d, dir: full })
    else out.push(...findCases(full, `${prefix}${d}/`))
  }
  return out
}

const cases = findCases(DIR)

/** Slide width of the reference deck, pt (from `_manifest.json`). */
const SLIDE_W_PT: number | undefined = (() => {
  const f = resolve(DIR, '_manifest.json')
  return existsSync(f) ? JSON.parse(readFileSync(f, 'utf8')).slideW * 72 : undefined
})()

function render(input: CaseInput): string {
  return renderChartSVG(input.spec, {
    width: input.width,
    height: input.height,
    theme: input.theme,
    measure,
  }).svg
}

function diffDir(dir: string): string {
  const d = resolve(dir, '__diffs__')
  mkdirSync(d, { recursive: true })
  return d
}

describe('cases', () => {
  if (cases.length === 0) vitestTest('no cases found', () => expect(DIR).toBeTruthy())

  for (const { name, dir } of cases) {
    const input = JSON.parse(readFileSync(resolve(dir, 'input.json'), 'utf8')) as CaseInput
    // Goldens rendered with a machine-local font (see fonts.ts) can't be
    // reproduced where that font isn't installed — skip instead of failing.
    const missingFont = !fontAvailable(input.theme?.fontFamily)
    const test = missingFont ? vitestTest.skip : vitestTest

    test(`${name} — SVG snapshot`, () => {
      const svg = render(input)
      const snap = resolve(dir, 'expected.svg')
      if (UPDATE || !existsSync(snap)) {
        writeFileSync(snap, svg + '\n')
        return
      }
      expect(svg + '\n').toBe(readFileSync(snap, 'utf8'))
    })

    test(`${name} — PNG self-regression`, async () => {
      // default 2× so thin 0.75 pt gridlines and slice edges survive
      // rasterisation — at 1× they sub-pixel away and the render looks washed out.
      const png = svgToPng(render(input), { scale: input.pngScale ?? 2 })
      const snap = resolve(dir, 'expected.png')
      if (UPDATE || !existsSync(snap)) {
        writeFileSync(snap, png)
        return
      }
      const cur = resolve(diffDir(dir), 'actual.png')
      writeFileSync(cur, png)
      const { equal, diffBounds } = await looksSame(cur, snap, {
        strict: false,
        tolerance: 2,
        ignoreAntialiasing: true,
        antialiasingTolerance: 4,
      })
      if (!equal) {
        await looksSame.createDiff({
          reference: snap,
          current: cur,
          diff: resolve(diffDir(dir), 'self-diff.png'),
          highlightColor: '#ff00ff',
        })
      }
      expect(
        equal,
        `visual regression — see ${name}/__diffs__/self-diff.png (bounds ${JSON.stringify(diffBounds)})`,
      ).toBe(true)
    })

    if (existsSync(resolve(dir, 'reference.png'))) {
      const gate = input.reference?.gate === true
      const label = gate ? 'PowerPoint parity' : 'PowerPoint parity (informational)'
      test(`${name} — ${label}`, async () => {
        const dd = diffDir(dir)
        const raw = sharp(resolve(dir, 'reference.png'))
        const meta = await raw.metadata()
        const c = input.reference?.crop ?? [0, 0, 1, 1]
        // crop to the chart's graphicFrame box (PowerPoint fits the chart area
        // to the frame, so this ≈ the chart). Slide ≠ chart bbox — hence the crop.
        const cw = Math.round((meta.width ?? 0) * c[2])
        const ch = Math.round((meta.height ?? 0) * c[3])
        const refCrop = resolve(dd, 'reference-crop.png')
        await raw
          .extract({
            left: Math.round((meta.width ?? 0) * c[0]),
            top: Math.round((meta.height ?? 0) * c[1]),
            width: cw,
            height: ch,
          })
          .toFile(refCrop)

        // render OURS at the crop's aspect + pixel size — no resize, so a circle
        // stays a circle (`fit:'fill'` on a mismatched aspect was squishing it).
        // Lay OURS out at the size the chart has on the slide — text is sized in
        // absolute points, so a chart laid out at another width and then scaled
        // up would not be the same chart. (Falls back to the case's own width.)
        const arW = SLIDE_W_PT && meta.width ? (cw * SLIDE_W_PT) / meta.width : input.width
        const arH = Math.round((arW * ch) / cw)
        const arScale = cw / arW
        const oursSvg = renderChartSVG(input.spec, {
          width: arW,
          height: arH,
          theme: input.theme,
          measure,
        }).svg
        // supersample: rasterise at an INTEGER zoom ≥ arScale, then lanczos-down
        // to the reference crop's exact pixel size. resvg has no hinting, so a
        // direct fractional zoom smears glyph / hairline edges ("blurry render");
        // this matches PowerPoint's crispness far better.
        const SS = Math.max(1, Math.ceil(arScale - 1e-6))
        const big = svgToPng(oursSvg, { scale: SS })
        const cur = resolve(dd, 'actual-for-ref.png')
        writeFileSync(
          cur,
          SS === arScale
            ? big
            : await sharp(big).resize(cw, ch, { kernel: 'lanczos3' }).png().toBuffer(),
        )

        await looksSame
          .createDiff({
            reference: refCrop,
            current: cur,
            diff: resolve(dd, 'reference-diff.png'),
            highlightColor: '#ff00ff',
          })
          .catch(() => {})

        // exact changed-pixel ratio (AA-aware) via pixelmatch
        const a = PNG.sync.read(readFileSync(cur))
        const b = PNG.sync.read(readFileSync(refCrop))
        const w = Math.min(a.width, b.width)
        const h = Math.min(a.height, b.height)
        const out = new PNG({ width: w, height: h })
        const changed = pixelmatch(
          cropTo(a, w, h),
          cropTo(b, w, h),
          out.data,
          w,
          h,
          { threshold: 0.08, includeAA: false },
        )
        writeFileSync(resolve(dd, 'reference-pixelmatch.png'), PNG.sync.write(out))
        const matchPct = (1 - changed / (w * h)) * 100
        const minMatch = input.reference?.minMatch ?? 0
        // eslint-disable-next-line no-console
        console.log(
          `[parity] ${name}: match ${matchPct.toFixed(1)}% (${changed}/${w * h} px differ)` +
            ` target ≥${minMatch}% — see ${name}/__diffs__/{reference-diff,reference-pixelmatch}.png` +
            (FONTS_PINNED ? '' : ' (fonts NOT pinned)'),
        )

        // ── below target → per-element diff analysis ──────
        let offenders = ''
        // The per-element analyzer re-rasters the chart once per element — minutes
        // on a 56-bar case at slide size. Opt in with PARITY_ANALYZE=1.
        if (process.env.PARITY_ANALYZE === '1' && matchPct < (input.reference?.analyzeBelow ?? 99)) {
          const debugSvg = renderChartSVG(input.spec, {
            width: arW,
            height: arH,
            theme: input.theme,
            measure,
            debug: true,
          }).svg
          const report = analyzeDiff(debugSvg, readFileSync(refCrop), arScale, {
            totalMatchPct: matchPct,
            totalChangedPx: changed,
          })
          writeFileSync(resolve(dd, 'analysis.md'), report.markdown)
          writeFileSync(
            resolve(dd, 'analysis.json'),
            JSON.stringify({ layers: report.layers, elements: report.elements }, null, 2),
          )
          // eslint-disable-next-line no-console
          console.log('\n' + report.markdown)
          const worst = [...report.elements, ...report.layers]
            .filter((r) => r.scorePct < 97)
            .slice(0, 4)
            .map((r) => `${r.id} ${r.scorePct.toFixed(0)}% shift(${r.shift[0]},${r.shift[1]})`)
          offenders = worst.length ? `\ntop offenders: ${worst.join(' · ')}` : ''
        }

        if (gate || minMatch > 0)
          expect(matchPct, `parity below target${offenders}`).toBeGreaterThanOrEqual(minMatch)
      })
    }
  }
})
