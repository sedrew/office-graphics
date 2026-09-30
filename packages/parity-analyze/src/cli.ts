/**
 * cli.ts — parity-analyze command line.
 *
 *   parity-analyze compare <ours.png> <ref.png>  [--out dir] [--name label]
 *   parity-analyze svgref <ours.svg> <ref.png>   [--out dir] [--name label]
 *                                                [--maxElements n]
 *   parity-analyze aggregate <report.md> <run-dir>...
 *
 * compare  — whole-image pixelmatch + structural shape diff (IoU / Chamfer /
 *            Hausdorff / flags) between two PNGs.
 * svgref   — element-level analysis of our structured SVG against a reference
 *            PNG: per-element isolation scoring + reference-blob attribution.
 * aggregate — worst-first report across several analysis.json run dirs.
 *
 * compare/svgref write into --out (default `<dir of ref>/__diffs__`):
 * analysis.md/json, whole-image pngs + magenta looks-same diffs, per-element
 * region pngs.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { resolve, dirname, basename } from 'node:path'
import { readPng } from './png.js'
import { analyzeSvgVsReference } from './analyze.js'
import { writeSvgAnalysis, writePngComparison } from './artifacts.js'
import { aggregateMarkdown, type AggregateRow } from './report.js'

function usage(): never {
  console.log(`parity-analyze — PNG/SVG fidelity analysis

usage:
  parity-analyze compare <ours.png> <ref.png> [--out dir] [--name label]
  parity-analyze svgref  <ours.svg> <ref.png> [--out dir] [--name label] [--maxElements n]
  parity-analyze aggregate <report.md> <run-dir>...

writes analysis.md / analysis.json and diff pngs under --out (default: <dir of ref>/__diffs__).`)
  process.exit(1)
}

interface Args {
  positional: string[]
  out: string | null
  name: string | null
  maxElements: number
}

function parseArgs(argv: string[]): Args {
  const args: Args = { positional: [], out: null, name: null, maxElements: 120 }
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i]
    if (a === '--out') args.out = argv[++i] ?? null
    else if (a === '--name') args.name = argv[++i] ?? null
    else if (a === '--maxElements') args.maxElements = Number(argv[++i] ?? 120)
    else if (a.startsWith('-')) usage()
    else args.positional.push(a)
  }
  return args
}

async function main(): Promise<void> {
  const argv = process.argv.slice(2)
  const cmd = argv[0]
  const args = parseArgs(argv.slice(1))
  if (!cmd || args.positional.length < 2) usage()
  const name = args.name ?? basename(args.positional[1] ?? 'case').replace(/\.(png|svg)$/i, '')
  const refPath = resolve(args.positional[1])
  const out = args.out ? resolve(args.out) : resolve(dirname(refPath), '__diffs__')

  if (cmd === 'compare') {
    const ours = readPng(resolve(args.positional[0]))
    const ref = readPng(refPath)
    const md = await writePngComparison(out, name, ours, ref)
    // eslint-disable-next-line no-console
    console.log(`wrote ${md}`)
    return
  }

  if (cmd === 'svgref') {
    const svg = readFileSync(resolve(args.positional[0]), 'utf8')
    const ref = readPng(refPath)
    const analysis = analyzeSvgVsReference(svg, ref, { maxElements: args.maxElements })
    const written = await writeSvgAnalysis(out, name, analysis, svg, ref)
    // eslint-disable-next-line no-console
    console.log(
      `total match ${analysis.totalMatchPct.toFixed(1)}% · ${analysis.blobCount} ref objects · ` +
        `${analysis.elements.length} elements · ${written.elements.length} scored`,
    )
    // eslint-disable-next-line no-console
    console.log(`wrote ${written.analysisMdPath}`)
    const worst = analysis.elements
      .map((r) => r.verdict)
      .filter((v) => v.bbox)
      .sort((a, b) => a.matchPct - b.matchPct)
      .slice(0, 5)
    for (const v of worst) {
      // eslint-disable-next-line no-console
      console.log(
        `  [${v.matchPct.toFixed(1)}%] ${v.id}${v.role ? ` (${v.role})` : ''} ` +
          `${v.pairState}${v.flags.length ? ' · ' + v.flags.join(' · ') : ''}`,
      )
    }
    return
  }

  if (cmd === 'aggregate') {
    const [reportPath, ...dirs] = args.positional
    const rows: AggregateRow[] = []
    for (const d of dirs) {
      try {
        const j = JSON.parse(readFileSync(resolve(d, 'analysis.json'), 'utf8')) as {
          name?: string
          matchPct?: number
          totalMatchPct?: number
          changedPx?: number
          totalPx?: number
        }
        rows.push({
          name: j.name ?? basename(d),
          matchPct: j.totalMatchPct ?? j.matchPct ?? 0,
          changedPx: j.changedPx ?? 0,
          totalPx: j.totalPx ?? 1,
          dir: d,
        })
      } catch {
        // eslint-disable-next-line no-console
        console.warn(`! no analysis.json in ${d} — skipped`)
      }
    }
    const md = aggregateMarkdown(rows)
    writeFileSync(resolve(reportPath), md)
    // eslint-disable-next-line no-console
    console.log(`wrote ${resolve(reportPath)} (${rows.length} runs)`)
    return
  }

  usage()
}

main()

