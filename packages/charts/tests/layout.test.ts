/**
 * layout.test.ts — golden test of the chart LAYOUT against the numbers
 * PowerPoint itself computed (not pixels).
 *
 * `tests/layout/powerpoint-layout.json` holds, for every case of the reference
 * deck, what PowerPoint 16.93 reported through its object model: plot area,
 * legend, title, every bar rectangle and the automatic value-axis scale
 * (`bun run layout:charts:probe` regenerates it). `powerpoint-probe.json` is the
 * same for a deck that varies ONE input per slide (font size 8–24 pt, title
 * size, chart height / width). Here our `computeChartLayout` must reproduce
 * those numbers.
 *
 * Frames: PlotArea / Legend / ChartTitle are reported relative to the chart
 * area's inner origin, (4, 4) in from the chart shape; Series.Points are
 * chart-local already.
 */
import { describe, test, expect, beforeAll } from 'vitest'
import { readFileSync, existsSync } from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { computeChartLayout } from '../src/index.js'
import type { ChartSpec } from '../src/spec.js'
import { createRichTextMeasure, type MeasureText } from '../src/measure/text.js'
import { registerTestFonts } from './fonts.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const O = 4
/** Plot / legend / title tolerance, pt. */
const TOL = 1
/** Bars: we snap rectangles to whole points, PowerPoint does not. */
const BAR_TOL = 1

type Dump = Record<string, number | string | boolean>
const load = (f: string): Record<string, Dump> => {
  const p = resolve(HERE, 'layout', f)
  return existsSync(p) ? JSON.parse(readFileSync(p, 'utf8')).cases : {}
}
const cases = load('powerpoint-layout.json')
const probe = load('powerpoint-probe.json')

/** Reference cases whose PowerPoint slide does not show what the spec says, or
 *  whose rule is not derived yet — the layout gate skips these, by name. */
const KNOWN_GAPS: Record<string, string> = {
  'column/stacked-column/full-slide-example': 'manual title layout is not forwarded to the reference deck (python-pptx has no API for it)',
}

let measure: MeasureText
beforeAll(async () => {
  await registerTestFonts()
  measure = await createRichTextMeasure()
})

const num = (p: Dump, k: string) => (typeof p[k] === 'number' ? (p[k] as number) : undefined)
const near = (what: string, ours: number | undefined, ref: number | undefined, tol: number) => {
  if (ref == null) return
  expect(ours, what).toBeDefined()
  expect(Math.abs(ours! - ref), `${what}: ours ${ours!.toFixed(2)} vs PowerPoint ${ref.toFixed(2)}`).toBeLessThanOrEqual(tol)
}

function check(p: Dump, spec: ChartSpec, theme: Record<string, unknown>) {
  const lay = computeChartLayout(spec, {
    width: num(p, 'shape.width')!,
    height: num(p, 'shape.height')!,
    theme,
    measure,
  })
  const pa = lay.plotArea
  near('plot.x', pa?.x, num(p, 'plot.insideLeft')! + O, TOL)
  near('plot.y', pa?.y, num(p, 'plot.insideTop')! + O, TOL)
  near('plot.w', pa?.w, num(p, 'plot.insideWidth'), TOL)
  near('plot.h', pa?.h, num(p, 'plot.insideHeight'), TOL)
  if (p.hasLegend === true) {
    near('legend.x', lay.legend?.x, num(p, 'legend.left')! + O, TOL)
    near('legend.y', lay.legend?.y, num(p, 'legend.top')! + O, TOL)
    near('legend.w', lay.legend?.w, num(p, 'legend.width'), TOL)
    near('legend.h', lay.legend?.h, num(p, 'legend.height'), TOL)
  }
  if (p.hasTitle === true && lay.title) {
    near('title.y', lay.title.y, num(p, 'title.top')! + O, TOL)
    near('title.h', lay.title.h, num(p, 'title.height'), TOL)
  }
  for (const b of lay.bars ?? []) {
    const k = `series${b.series + 1}.pt${b.category + 1}.`
    ;(['left', 'top', 'width', 'height'] as const).forEach((side, i) =>
      near(`bar s${b.series} c${b.category} ${side}`, b.rect[i], num(p, k + side), BAR_TOL),
    )
  }
  if (lay.valueAxis && num(p, 'valAx.max') != null) {
    expect(
      `${lay.valueAxis.domain[0]}..${lay.valueAxis.domain[1]} / ${lay.valueAxis.step}`,
      'value-axis scale (min..max / major unit)',
    ).toBe(`${num(p, 'valAx.min')}..${num(p, 'valAx.max')} / ${num(p, 'valAx.majorUnit')}`)
  }
}

describe.skipIf(Object.keys(cases).length === 0)('layout vs PowerPoint — reference deck', () => {
  for (const [name, p] of Object.entries(cases)) {
    const run = KNOWN_GAPS[name] ? test.skip : test
    run(name + (KNOWN_GAPS[name] ? ` — ${KNOWN_GAPS[name]}` : ''), () => {
      const input = JSON.parse(readFileSync(resolve(HERE, 'cases', name, 'input.json'), 'utf8'))
      // the deck pins every run to Unifont, whatever the case's own theme says
      check(p, input.spec, { ...(input.theme ?? {}), fontFamily: 'Unifont' })
    })
  }
})

// ── the one-variable probe deck (names encode the variant; see gen-probe.py) ──

const PROBE_DATA: Record<string, number[][]> = {
  default: [[10, 20, 15, 30], [12, 18, 22, 25]],
  '63': [[20, 40, 63, 50]],
  '1850': [[1200, 1500, 1300, 1850]],
  '9': [[3, 5, 9, 7]],
}

function probeSpec(name: string): { spec: ChartSpec; fontSize: number } {
  const [group, a, b] = name.split('/')
  let fontSize = 12
  let values = PROBE_DATA.default
  let legend: 'b' | 'r' | null = 'b'
  let titleSize: number | undefined
  let axisTitles = false
  let barDir: 'col' | 'bar' = 'col'
  if (group === 'font') {
    fontSize = Number(a)
    if (b === 'legend-r') legend = 'r'
    if (b === 'axis-titles') axisTitles = true
  } else if (group === 'title') titleSize = Number(a)
  else if (group === 'height') {
    legend = null
    values = PROBE_DATA[b.replace('max-', '').replace('-font24', '')]
    if (b.endsWith('font24')) fontSize = 24
  } else {
    legend = null
    values = PROBE_DATA['1850']
    barDir = 'bar'
  }
  const spec = {
    title: { text: 'Chart title', ...(titleSize ? { txPr: { fontSize: titleSize } } : {}) },
    categories: ['Q1', 'Q2', 'Q3', 'Q4'],
    plotArea: {
      plots: [{ type: 'bar', barDir, grouping: 'clustered', series: values.map((val, i) => ({ tx: `Series ${i + 1}`, val })) }],
      axes: [
        { id: 0, kind: 'cat', axPos: barDir === 'bar' ? 'l' : 'b', ...(axisTitles ? { title: { text: 'Category' } } : {}) },
        { id: 1, kind: 'val', axPos: barDir === 'bar' ? 'b' : 'l', ...(axisTitles ? { title: { text: 'Value' } } : {}) },
      ],
    },
    legend: legend ? { position: legend } : false,
  } as unknown as ChartSpec
  return { spec, fontSize }
}

describe.skipIf(Object.keys(probe).length === 0)('layout vs PowerPoint — one-variable probe deck', () => {
  for (const [name, p] of Object.entries(probe)) {
    test(name, () => {
      const { spec, fontSize } = probeSpec(name)
      check(p, spec, { fontFamily: 'Unifont', fontSize })
    })
  }
})
