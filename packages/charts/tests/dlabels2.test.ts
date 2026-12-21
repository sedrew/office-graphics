/**
 * dlabels2.test.ts — data labels beyond the basics, as measured on
 * PowerPoint 16.93 (`tests/three-d` sets `labels2` / `labels3h`): manual
 * offsets + leader lines, fixed label size (`c15:layout`), label shapes /
 * callouts (`c15:spPr`), `a:fld` fields / `strRef` / `c15:tx` /
 * `showDataLabelsRange`, `showDLblsOverMax`, area / radar / per-point pie
 * labels.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec, type DataLabels } from '../src/index.js'
import { mockMeasure } from '../src/measure/text.js'

const W = 432
const H = 324
const svg = (s: ChartSpec) => renderChartSVG(s, { width: W, height: H, measure: mockMeasure, theme: { fontFamily: 'Unifont', fontSize: 12 } as any }).svg
const bar = (dl: DataLabels, extra: Partial<ChartSpec> = {}, val = [42, 31, 27, 18]): ChartSpec =>
  ({
    title: false,
    legend: false,
    categories: ['North', 'South', 'East', 'West'],
    plotArea: {
      plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: '2024', val, dLbls: dl }] }],
      axes: [
        { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
        { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
      ],
    },
    ...extra,
  }) as any
const textAt = (s: string, t: string) => {
  const m = new RegExp(`<g transform="translate\\(([-\\d.]+) ([-\\d.]+)\\)"><text[^>]*>${t}</text>`).exec(s)
  return m ? { x: +m[1], y: +m[2] } : null
}

describe('manual layout + leader lines', () => {
  test('manualLayout x / y move the label by those fractions of the chart', () => {
    const a = textAt(svg(bar({ showVal: true })), '31')!
    const b = textAt(svg(bar({ showVal: true, points: [{ idx: 1, layout: { x: 30 / W, y: -40 / H } }] })), '31')!
    expect(b.x - a.x).toBeCloseTo(30, 6)
    expect(b.y - a.y).toBeCloseTo(-40, 6)
  })

  test('c15:showLeaderLines draws a leader from the bar end to the moved label (with an elbow)', () => {
    const on = svg(bar({ showVal: true, showLeaderLines: true, leaderLines: { color: '#C00000', width: 1.5 }, points: [{ idx: 1, layout: { x: 30 / W, y: -40 / H } }] }))
    const poly = /<polyline points="([^"]+)" fill="none" stroke="#C00000" stroke-width="1.5"/.exec(on)
    expect(poly).not.toBeNull()
    const pts = poly![1].split(' ').map((p) => p.split(',').map(Number))
    expect(pts).toHaveLength(3)
    expect(pts[1][1]).toBe(pts[2][1]) // horizontal last segment
    expect(pts[2][0] - pts[1][0]).toBeCloseTo(3.5, 6)
    // off by default on a non-pie chart
    expect(svg(bar({ showVal: true, points: [{ idx: 1, layout: { x: 30 / W, y: -40 / H } }] }))).not.toContain('<polyline')
  })

  test('pie: leaders on by default for a moved label, off with showLeaderLines false', () => {
    const pie = (dl: DataLabels): ChartSpec =>
      ({ title: false, legend: false, categories: ['a', 'b', 'c'], plotArea: { plots: [{ type: 'pie', varyColors: true, series: [{ tx: 'S', val: [50, 30, 20], dLbls: dl }] }], axes: [] } }) as any
    const moved = { showVal: true, position: 'outEnd' as const, points: [{ idx: 0, layout: { x: 40 / W, y: -30 / H } }] }
    expect(svg(pie(moved))).toContain('<polyline')
    expect(svg(pie({ ...moved, showLeaderLines: false }))).not.toContain('<polyline')
  })
})

describe('label box: size and shape', () => {
  test('c15:layout w / h fix the box; the text is centred in it', () => {
    const s = svg(bar({ showVal: true, spPr: { fill: { color: '#FFF2CC' }, line: { color: '#C00000' } }, points: [{ idx: 0, layout: { w: 60 / W, h: 30 / H } }] }))
    expect(s).toMatch(/<rect x="[-\d.]+" y="[-\d.]+" width="60" height="30" fill="#FFF2CC"/)
  })

  test('wedgeRectCallout: the tail tip at the column centre, 14.3 pt in from its end', () => {
    const s = svg(bar({ showVal: true, shape: 'wedgeRectCallout', spPr: { fill: { color: '#FFF2CC' }, line: { color: '#C00000' } } }, {}, [42]))
    const bars = /<rect x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" fill="#4472C4"/.exec(s)!.slice(1).map(Number)
    const d = /<path d="([^"]+)" fill="#FFF2CC"/.exec(s)![1]
    const nums = d.match(/-?[\d.]+/g)!.map(Number)
    const ys = nums.filter((_, i) => i % 2 === 1)
    const tipY = Math.max(...ys)
    const tipX = nums[ys.indexOf(tipY) * 2]
    expect(tipX).toBeCloseTo(bars[0] + bars[2] / 2, 1)
    expect(tipY).toBeCloseTo(bars[1] + 14.3, 1)
  })

  test('an ellipse shape circumscribes the text box (× √2)', () => {
    const s = svg(bar({ showVal: true, shape: 'wedgeEllipseCallout', spPr: { fill: { color: '#DDEBF7' } } }, {}, [42]))
    expect(s).toMatch(/<path d="M[^"]*A([\d.]+) ([\d.]+) /)
    const [, rx] = /A([\d.]+) ([\d.]+) /.exec(s)!
    // "42": 12 pt of text + 2 × 3 pt insets = 18 → rx = 18 · √2 / 2
    expect(+rx).toBeCloseTo((18 * Math.SQRT2) / 2, 2)
  })
})

describe('label text', () => {
  test('a:fld fields take the point\'s values', () => {
    const s = svg(bar({ showVal: true, points: [{ idx: 1, tx: [{ text: 'Q ' }, { text: '[VALUE]', field: 'value' }] }, { idx: 2, tx: [{ text: 'Q ' }, { text: '[SERIES]', field: 'seriesName' }] }] }))
    expect(s).toContain('>Q </text>')
    expect(s).toMatch(/>31<\/text>/)
    expect(s).toContain('>2024</text>')
  })

  test('strRef: the cached cell text', () => {
    expect(svg(bar({ showVal: true, points: [{ idx: 0, tx: { strRef: { f: 'Sheet1!$C$2', cache: 'Peak' } } }] }))).toContain('>Peak</text>')
  })

  test('c15:tx on the series labels: every label shows it (fields per point)', () => {
    const s = svg(bar({ tx: [{ text: 'v=' }, { text: '?', field: 'value' }] }))
    expect((s.match(/>v=<\/text>/g) ?? []).length).toBe(4)
    expect(s).toMatch(/>v=<\/text><text[^>]*>42<\/text>/)
    expect(s).toMatch(/>v=<\/text><text[^>]*>18<\/text>/)
  })

  test('showDataLabelsRange: the range cell first', () => {
    const spec = bar({ showVal: true, showDataLabelsRange: true })
    ;(spec.plotArea.plots[0] as any).series[0].dataLabelsRange = ['n', 's', null, 'w']
    const s = svg(spec)
    expect(s).toContain('>n, 42</text>')
    expect(s).toContain('>27</text>')
  })
})

describe('showDLblsOverMax', () => {
  test('false: a bar past the axis max gets no label', () => {
    const axes = [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, scaling: { max: 40 } },
    ]
    const over = (flag?: boolean) => {
      const s = bar({ showVal: true }, flag == null ? {} : { showDLblsOverMax: flag })
      ;(s.plotArea as any).axes = axes
      return svg(s)
    }
    expect(over(false)).not.toContain('>42</text>')
    expect(over(true)).toContain('>42</text>')
    expect(over()).toContain('>42</text>')
  })
})

describe('area / radar / pie labels', () => {
  test('area: centred in the band at the category', () => {
    const s = svg({
      title: false,
      legend: false,
      categories: ['a', 'b'],
      plotArea: {
        plots: [{ type: 'area', grouping: 'stacked', axIds: [0, 1], series: [{ tx: 'x', val: [10, 10], dLbls: { showVal: true } }, { tx: 'y', val: [20, 20], dLbls: { showVal: true } }] }],
        axes: [
          { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
        ],
      },
    } as any)
    const a = textAt(s, '10')!
    const b = textAt(s, '20')!
    // the 20 band (10…30) is centred twice as high above the axis as the 10 band (0…10) is … minus half a band
    expect(a.y).toBeGreaterThan(b.y)
  })

  test('radar: labels sit outward along each spoke', () => {
    const s = svg({
      title: false,
      legend: false,
      categories: ['N', 'E', 'S', 'W'],
      plotArea: { plots: [{ type: 'radar', radarStyle: 'marker', series: [{ tx: 'r', val: [41, 33, 22, 13], dLbls: { showVal: true } }] }], axes: [{ id: 1, kind: 'val', axPos: 'l', crossAx: 0 }] },
    } as any)
    const n = textAt(s, '41')!
    const e = textAt(s, '33')!
    const so = textAt(s, '22')!
    const w = textAt(s, '13')!
    expect(n.y).toBeLessThan(so.y)
    expect(e.x).toBeGreaterThan(w.x)
  })

  test('pie: per-point delete / text / position / key / frame; parts on separate lines by default', () => {
    const s = svg({
      title: false,
      legend: false,
      categories: ['North', 'South', 'East'],
      plotArea: {
        plots: [{
          type: 'pie',
          varyColors: true,
          series: [{
            tx: 'S',
            val: [50, 30, 20],
            dLbls: { showVal: true, showCatName: true, showLegendKey: true, spPr: { fill: { color: '#FFF2CC' } }, points: [{ idx: 1, delete: true }, { idx: 2, tx: 'Peak', position: 'outEnd' }] },
          }],
        }],
        axes: [],
      },
    } as any)
    // no separator: a newline between the parts (the mock measurer keeps them in one run)
    expect(s).toContain('>North\n50</text>')
    expect(s).not.toContain('>South')
    expect(s).toContain('>Peak</text>')
    expect((s.match(/fill="#FFF2CC"/g) ?? []).length).toBe(2)
  })
})

describe('zero values', () => {
  // Office labels a zero bar (the label sits on the baseline); a format with an
  // empty zero section (`0;-0;;`) is how a file hides it. The value axis is
  // deleted so its own "0" tick label does not count.
  const noVal = (dl: DataLabels, val: number[]) => {
    const s = bar(dl, {}, val) as any
    s.plotArea.axes[1] = { ...s.plotArea.axes[1], delete: true }
    return svg(s)
  }
  test('a zero bar gets its label at the baseline', () => {
    const s = noVal({ showVal: true }, [42, 0, 27, 18])
    const zero = textAt(s, '0')
    expect(zero).not.toBeNull()
    // just above the baseline: below every other bar's label, centred on its bar
    expect(zero!.y).toBeGreaterThan(textAt(s, '18')!.y)
    expect(zero!.x).toBeGreaterThan(textAt(s, '42')!.x)
    expect(zero!.x).toBeLessThan(textAt(s, '27')!.x)
  })
  test('a percent format labels it 0%', () => {
    expect(textAt(noVal({ showVal: true, numFmt: { formatCode: '0%' } }, [0.42, 0, 0.27, 0.18]), '0%')).not.toBeNull()
  })
  test('an empty zero section hides it', () => {
    const s = noVal({ showVal: true, numFmt: { formatCode: '0;-0;;' } }, [42, 0, 27, 18])
    expect(textAt(s, '42')).not.toBeNull()
    expect(textAt(s, '0')).toBeNull()
  })
})
