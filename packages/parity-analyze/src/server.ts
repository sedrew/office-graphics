/**
 * server.ts — MCP server exposing the parity-analyze pipeline as tools.
 *
 * Run (stdio):  bunx tsx packages/parity-analyze/src/server.ts
 *
 * Every tool returns a JSON text verdict plus the paths of written artifacts
 * (analysis.md/json, magenta looks-same diffs, per-element region pngs). The
 * verdicts are fully readable without vision.
 */
import { Server } from '@modelcontextprotocol/sdk/server/index.js'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  ErrorCode,
  McpError,
} from '@modelcontextprotocol/sdk/types.js'
import { existsSync, readFileSync } from 'node:fs'
import { resolve, dirname, basename } from 'node:path'
import { readPng, writePng } from './png.js'
import { analyzeSvgVsReference } from './analyze.js'
import { writeSvgAnalysis, writePngComparison } from './artifacts.js'
import { renderSvgToSize, svgSize } from './raster.js'
import { edgeProfile } from './profile.js'

interface ParityTool {
  name: string
  description: string
  inputSchema: Record<string, unknown>
  run(args: Record<string, unknown>): Promise<unknown>
}

const server = new Server(
  { name: 'parity-analyze', version: '0.1.0' },
  { capabilities: { tools: {} } },
)

function baseName(p: string): string {
  return basename(p).replace(/\.(png|svg)$/i, '')
}

function reqFile(args: Record<string, unknown>, key: string): string {
  const v = args[key]
  if (typeof v !== 'string' || !existsSync(v)) throw new McpError(ErrorCode.InvalidParams, `bad ${key}: ${String(v)}`)
  return v
}

function reqString(args: Record<string, unknown>, key: string): string {
  const v = args[key]
  if (typeof v !== 'string') throw new McpError(ErrorCode.InvalidParams, `bad ${key}`)
  return v
}

function reqNumber(args: Record<string, unknown>, key: string, fallback: number): number {
  const v = args[key]
  if (v == null) return fallback
  if (typeof v !== 'number' || !Number.isFinite(v)) throw new McpError(ErrorCode.InvalidParams, `bad ${key}`)
  return v
}

const str = { type: 'string' }
const num = { type: 'number' }
const strOpt = { type: 'string' }

const tools: ParityTool[] = [
  {
    name: 'compare_pngs',
    description:
      'Whole-image pixelmatch + structural shape diff (IoU / Chamfer / Hausdorff / flags) between two PNGs. ' +
      'Writes analysis.md/json and magenta looks-same + pixelmatch diff pngs.',
    inputSchema: {
      type: 'object',
      properties: {
        oursPng: { ...str, description: 'path to our rendered PNG' },
        refPng: { ...str, description: 'path to the reference PNG' },
        outDir: { ...strOpt, description: 'artifact dir (default: <ref dir>/__diffs__)' },
      },
      required: ['oursPng', 'refPng'],
    },
    async run(args) {
      const oursPng = reqFile(args, 'oursPng')
      const refPng = reqFile(args, 'refPng')
      const outDir = args.outDir
      const out = typeof outDir === 'string' ? resolve(outDir) : resolve(dirname(refPng), '__diffs__')
      const name = baseName(refPng)
      const ours = readPng(resolve(oursPng))
      const ref = readPng(resolve(refPng))
      const md = await writePngComparison(out, name, ours, ref)
      const json = JSON.parse(readFileSync(resolve(out, 'analysis.json'), 'utf8')) as {
        matchPct?: number
        changedPx?: number
        shape?: { flags?: string[] }
      }
      return { matchPct: json.matchPct, changedPx: json.changedPx, flags: json.shape?.flags, analysisMd: md }
    },
  },
]

tools.push(
  {
    name: 'analyze_svg',
    description:
      'Element-level analysis of our structured SVG against a reference PNG: isolate each id\'d element, ' +
      'rasterise at the reference size, score its own pixels, attribute it to a reference blob and verify the ' +
      'pair in both directions. Detects MOVED / SHIFTED / COLOR / ambiguous attribution and reference objects ' +
      'our render leaves undrawn (MISSING).',
    inputSchema: {
      type: 'object',
      properties: {
        svgPath: { ...str, description: 'path to our SVG (debug output: <g data-layer> + id attributes)' },
        refPng: { ...str, description: 'path to the reference PNG' },
        outDir: { ...strOpt, description: 'artifact dir (default: <ref dir>/__diffs__)' },
        maxElements: { ...num, description: 'cap on scored elements (default 120)' },
      },
      required: ['svgPath', 'refPng'],
    },
    async run(args) {
      const svgPath = reqFile(args, 'svgPath')
      const refPng = reqFile(args, 'refPng')
      const outDir = args.outDir
      const out = typeof outDir === 'string' ? resolve(outDir) : resolve(dirname(refPng), '__diffs__')
      const name = baseName(refPng)
      const svg = readFileSync(resolve(svgPath), 'utf8')
      const ref = readPng(resolve(refPng))
      const maxElements = reqNumber(args, 'maxElements', 120)
      const analysis = analyzeSvgVsReference(svg, ref, { maxElements })
      const written = await writeSvgAnalysis(out, name, analysis, svg, ref)
      return {
        totalMatchPct: analysis.totalMatchPct,
        totalChangedPx: analysis.totalChangedPx,
        blobCount: analysis.blobCount,
        missingBlobs: analysis.missingBlobs,
        elements: analysis.elements.map((r) => ({
          id: r.verdict.id,
          role: r.verdict.role,
          matchPct: r.verdict.matchPct,
          shapePct: r.verdict.shapePct,
          colorDelta: r.verdict.colorDelta,
          shift: r.verdict.shift,
          misplaced: r.verdict.misplaced,
          pairState: r.verdict.pairState,
          flags: r.verdict.flags,
          bbox: r.verdict.bbox,
          structure: r.verdict.structure,
        })),
        artifacts: { analysisMd: written.analysisMdPath, analysisJson: written.analysisJsonPath, outDir: out },
      }
    },
  },
  {
    name: 'svg_to_png',
    description:
      'Rasterise an SVG to PNG at an exact target pixel width/height (integer supersample + area-average downscale).',
    inputSchema: {
      type: 'object',
      properties: {
        svgPath: { ...str, description: 'path to the SVG' },
        outPath: { ...str, description: 'PNG output path' },
        width: { ...num, description: 'output width in px (height follows aspect unless given)' },
        height: { ...num, description: 'output height in px' },
      },
      required: ['svgPath', 'outPath', 'width'],
    },
    async run(args) {
      const svgPath = reqFile(args, 'svgPath')
      const outPath = reqString(args, 'outPath')
      const width = reqNumber(args, 'width', 0)
      if (width < 1) throw new McpError(ErrorCode.InvalidParams, 'width must be a positive integer')
      const height = args.height
      const svg = readFileSync(resolve(svgPath), 'utf8')
      const s = svgSize(svg)
      const h = typeof height === 'number' ? height : Math.max(1, Math.round(width * (s.h / s.w)))
      const canvas = renderSvgToSize(svg, Math.round(width), Math.round(h), {})
      writePng(resolve(outPath), canvas.w, canvas.h, canvas.data)
      return { outPath: resolve(outPath), width: canvas.w, height: canvas.h }
    },
  },
  {
    name: 'element_profile',
    description: 'Numeric row/column edge profile of a PNG mask (unit box): answers "where exactly is the edge at t".',
    inputSchema: {
      type: 'object',
      properties: {
        pngPath: { ...str, description: 'path to the PNG' },
        scanlines: { ...num, description: 'rows/cols to sample (default 40)' },
      },
      required: ['pngPath'],
    },
    async run(args) {
      const pngPath = reqFile(args, 'pngPath')
      const c = readPng(resolve(pngPath))
      const p = edgeProfile(c, reqNumber(args, 'scanlines', 40))
      return { rows: p.rows, cols: p.cols }
    },
  },
)

server.setRequestHandler(ListToolsRequestSchema, async () => ({
  tools: tools.map((t) => ({ name: t.name, description: t.description, inputSchema: t.inputSchema })),
}))

server.setRequestHandler(CallToolRequestSchema, async (req) => {
  const t = tools.find((x) => x.name === req.params.name)
  if (!t) {
    throw new McpError(ErrorCode.MethodNotFound, `unknown tool: ${req.params.name}`)
  }
  try {
    const result = await t.run((req.params.arguments as Record<string, unknown> | undefined) ?? {})
    return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] }
  } catch (e) {
    return {
      content: [{ type: 'text', text: e instanceof Error ? e.message : String(e) }],
      isError: true,
    }
  }
})

async function main(): Promise<void> {
  const transport = new StdioServerTransport()
  await server.connect(transport)
}

main().catch((e) => {
  console.error(e)
  process.exit(1)
})

