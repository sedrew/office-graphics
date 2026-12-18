/**
 * source-format.ts — `numFmt/@sourceLinked`: formats taken from the source
 * cells (`c:numCache/c:formatCode`, `Series.formatCode`).
 *
 * Office's value axis and data labels follow the data's own format unless
 * they carry one of their own (`sourceLinked="0"`); a linked `numFmt`'s
 * `formatCode` is only a cached copy. Applied to the spec before resolving:
 * - a value axis with no `numFmt`, or a linked one, takes the format of the
 *   first series on it (not on a 100 % stacked plot — that axis is in %);
 * - a series' data labels (and their per-point overrides) with a linked
 *   `numFmt` take the series' format.
 * `General` source formats change nothing.
 */
import type { ChartSpec, DataLabels, NumFmt, Plot } from './spec.js'

const linked = (f: NumFmt | undefined) => typeof f === 'object' && !!f.sourceLinked
const own = (code: string | undefined) => (code && code.toLowerCase() !== 'general' ? code : undefined)

function relabel<T extends Pick<DataLabels, 'numFmt'>>(d: T | undefined, code: string): T | undefined {
  if (!d) return d
  return linked(d.numFmt) ? { ...d, numFmt: { formatCode: code } } : d
}

export function linkSourceFormats(spec: ChartSpec): ChartSpec {
  const plots = spec.plotArea.plots as Plot[]
  if (!plots.some((p) => p.series.some((s) => own((s as { formatCode?: string }).formatCode)))) return spec
  const axes = (spec.plotArea.axes ?? []).map((ax) => {
    if (ax.kind !== 'val' || (ax.numFmt && !linked(ax.numFmt))) return ax
    const plot = plots.find((p) => ('axIds' in p && p.axIds ? p.axIds.includes(ax.id) : true) && !('grouping' in p && p.grouping === 'percentStacked'))
    const code = plot && own((plot.series[0] as { formatCode?: string } | undefined)?.formatCode)
    return code ? { ...ax, numFmt: { formatCode: code, sourceLinked: true } } : ax
  })
  const linkedPlots = plots.map((p) => ({
    ...p,
    series: p.series.map((s) => {
      const code = own((s as { formatCode?: string }).formatCode)
      const dl = (s as { dLbls?: DataLabels }).dLbls
      if (!code || !dl) return s
      return { ...s, dLbls: { ...relabel(dl, code)!, ...(dl.points ? { points: dl.points.map((pt) => relabel(pt, code)!) } : {}) } }
    }),
  })) as Plot[]
  return { ...spec, plotArea: { ...spec.plotArea, axes, plots: linkedPlots } }
}
