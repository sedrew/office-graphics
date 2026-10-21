/**
 * gen-catalog-params.ts — refresh the docs playground entries of the presets
 * evaluated from ECMA-376 definitions (`DEF_DRIVEN`).
 *
 *   tsx packages/core/scripts/gen-catalog-params.ts
 *
 * Rewrites `params` / `build` of those entries in
 * `docs/.vitepress/theme/shapes.catalog.ts`: one slider per adjust value, with
 * the default from the definition and the range from its adjust handle
 * (evaluated at the playground's default box). Other entries are left alone.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { DEF_DRIVEN, resolvePreset, type PresetName } from '../src/shape/presets.js'
import { PRESET_DEFS } from '../src/shape/preset-defs-data.js'
import { evalPresetDef, presetDefDefaults } from '../src/shape/preset-def.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const FILE = resolve(HERE, '../../../docs/.vitepress/theme/shapes.catalog.ts')
const W = 200
const H = 150
/** Public adj kinds that are not the plain guide fraction (mirror of `DEF_ADJ_KIND`). */
const KIND: Record<string, string[]> = { teardrop: ['minus1'], star24: ['half'], star32: ['half'] }

const r2 = (v: number) => Math.round(v * 100) / 100
let src = readFileSync(FILE, 'utf8')
let n = 0
for (const id of DEF_DRIVEN) {
  const def = PRESET_DEFS[id]
  const ev = evalPresetDef(def, { w: W, h: H })
  const defaults = presetDefDefaults(def)
  const params = def.av.map((g, k) => {
    let lo: number | undefined
    let hi: number | undefined
    let ang = false
    for (const hd of ev.handles)
      for (const ax of [hd.x, hd.y, hd.r, hd.ang])
        if (ax?.adj === g.name) {
          ang = ax === hd.ang
          lo = ax.min
          hi = ax.max
        }
    const raw = defaults[g.name]
    if (ang) {
      const d = Math.round((raw / 60000) * 100) / 100
      return `{ key: 'a${k}', label: "Angle ${k + 1}", type: 'range', min: ${Math.round((lo ?? 0) / 60000)}, max: ${Math.round((hi ?? 21600000) / 60000)}, step: 1, default: ${d}, unit: '°' }`
    }
    const kind = KIND[id]?.[k]
    const f = (v: number) => (kind === 'minus1' ? v / 100000 + 1 : kind === 'half' ? (v / 100000) * 2 : v / 100000)
    // no handle (hidden factor) or an unbounded one (callout tips): a sane window around the default
    if (lo == null || hi == null || Math.abs(lo) > 1e9 || Math.abs(hi) > 1e9) {
      lo = Math.min(-50000, raw - 50000)
      hi = Math.max(150000, raw + 50000)
      if (!ev.handles.some((hd) => [hd.x, hd.y, hd.r, hd.ang].some((ax) => ax?.adj === g.name))) {
        lo = 0
        hi = Math.max(100000, raw * 2)
      }
    }
    return `{ key: 'a${k}', label: "Adjust ${k + 1}", type: 'range', min: ${r2(f(lo))}, max: ${r2(f(hi))}, step: 0.01, default: ${Math.round(f(raw) * 1e5) / 1e5} }`
  })
  const shaded = !!resolvePreset(id as PresetName, { w: W, h: H }).shades?.length
  const re = new RegExp(`(id: "${id}",\\n\\s*name: [^\\n]*\\n)\\s*params: \\[[\\s\\S]*?\\],\\n\\s*build: [^\\n]*\\n`)
  if (!re.test(src)) {
    console.warn('no catalog entry for', id)
    continue
  }
  const plist = params.length ? `[W, H,\n${params.map((p) => `          ${p},\n`).join('')}        ]` : '[W, H]'
  const adjArg = params.length ? ` adj: adj(p, ${params.length}),` : ''
  src = src.replace(
    re,
    `$1        params: ${plist},\n        build: (p) => ({ preset: "${id}", w: p.w, h: p.h,${adjArg} fill: ${shaded ? 'SOLID_FILL' : 'FILL'}, stroke: STROKE }),\n`,
  )
  n++
}
writeFileSync(FILE, src)
console.log(`updated ${n} of ${DEF_DRIVEN.size} entries → ${FILE}`)
