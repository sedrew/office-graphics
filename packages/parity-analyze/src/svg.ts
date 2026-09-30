/**
 * svg.ts — structural views over our debug SVG: layers, id'd elements and
 * string-level isolation (`display="none"` on everything but the target).
 *
 * Works on the raw markup (no DOM dependency) exactly like the charts
 * diff-analyze harness: `<g data-layer="…">` groups the document; elements
 * carry `id` (+ optional `data-role`/`fill`).
 */

export interface SvgElement {
  id: string
  role: string
  layer: string
}

export function listLayers(svg: string): string[] {
  return [...new Set([...svg.matchAll(/<g data-layer="([^"]+)"/g)].map((m) => m[1]))]
}

/**
 * List every id'd element in document order with the layer of its enclosing
 * `<g data-layer>` and its `data-role` attribute (when present). Duplicate ids
 * are collapsed to the first occurrence.
 */
export function listElements(svg: string): SvgElement[] {
  const re = /<g data-layer="([^"]+)"|<(?:rect|line|path|polyline|polygon|circle|g)\s[^>]*?\bid="([^"]+)"[^>]*?>/g
  const seen = new Set<string>()
  const out: SvgElement[] = []
  let layer = ''
  let m: RegExpExecArray | null
  while ((m = re.exec(svg))) {
    if (m[1]) {
      layer = m[1]
      continue
    }
    const id = m[2]
    if (seen.has(id)) continue
    seen.add(id)
    // capture data-role wherever it sits inside the matched open tag
    const open = m[0]
    const role = open.match(/\bdata-role="([^"]+)"/)?.[1] ?? ''
    out.push({ id, role, layer })
  }
  return out
}

/**
 * Leave only the requested layer / element visible (renderers must treat a
 * `display="none"` attribute as hidden). Pure string transform.
 */
export function isolate(svg: string, target: { layer?: string; id?: string }): string {
  let out = svg.replace(/<g data-layer="([^"]+)"/g, (m, name: string) =>
    target.layer && name !== target.layer ? `${m} display="none"` : m,
  )
  if (target.id) {
    out = out.replace(
      /<(rect|line|path|polyline|polygon|circle|g)\s([^>]*\bid="([^"]+)"[^>]*?)(\/?)>/g,
      (m, tag: string, attrs: string, id: string, sc: string) =>
        id === target.id ? m : `<${tag} ${attrs} display="none"${sc}>`,
    )
  }
  return out
}

/** The full open tag of the element with the given id (or null). */
export function findTag(svg: string, id: string): string | null {
  const m = svg.match(
    new RegExp(`<(?:rect|line|path|polyline|polygon|circle|g)\\s[^>]*?\\bid="${escapeRegExp(id)}"[^>]*?>`),
  )
  return m?.[0] ?? null
}

/** The nearest explicit fill (the element's own, else its layer group's). */
export function elementFill(svg: string, id: string): string | null {
  const tag = findTag(svg, id)
  if (!tag) return null
  const own = tag.match(/\bfill="([^"]+)"/)?.[1]
  if (own) return own
  const pos = svg.indexOf(tag)
  const prefix = svg.slice(0, pos)
  const groups = [...prefix.matchAll(/<g\s([^>]*?)>/g)]
  for (let i = groups.length - 1; i >= 0; i--) {
    const f = groups[i][1].match(/\bfill="([^"]+)"/)?.[1]
    if (f) return f
  }
  return null
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}
