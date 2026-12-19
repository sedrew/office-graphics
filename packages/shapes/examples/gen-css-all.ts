/**
 * gen-css-all.ts — every preset's geometry as a static CSS gallery.
 *
 *   bun run gen:shapes:css   → packages/shapes/examples/css-all-shapes.html
 *
 * `resolvePreset(name).ir` → `shapeToCss(ir)`: rect → `border-radius`, polygon
 * → exact size-independent `clip-path: polygon()` (`%`), curves / holes →
 * `clip-path: path()` sized to the card. One `<div>` per shape — no SVG, no
 * canvas.
 */
import { writeFileSync } from 'node:fs'
import { resolvePreset, PRESET_NAMES } from '@office-graphics/core/shape/index.js'
import { shapeToCss } from '../src/render/css.js'

const W = 168
const H = 168
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

const tally = { radius: 0, polygon: 0, path: 0, none: 0 }

const cards = [...PRESET_NAMES]
  .sort()
  .map((name) => {
    const css = shapeToCss(resolvePreset(name, { w: W, h: H }).ir)
    let decl = '/* no shaping */'
    let tag = 'none'
    if (css.via === 'border-radius') {
      decl = `border-radius: ${css.borderRadius};`
      tag = 'border-radius'
      tally.radius++
    } else if (css.via === 'clip-path') {
      decl = `clip-path: ${css.clipPath};`
      tag = css.exact ? 'polygon() · exact' : 'path() · fixed size'
      css.exact ? tally.polygon++ : tally.path++
    } else tally.none++

    return `
      <figure>
        <div class="shape" style="width:${W}px;height:${H}px;${decl.replace(/;$/, '')}"></div>
        <figcaption><b>${esc(name)}</b><span class="tag">${tag}</span><pre>${esc(decl)}</pre></figcaption>
      </figure>`
  })
  .join('\n')

const html = `<!doctype html><meta charset="utf-8">
<title>All shapes → CSS</title>
<style>
  :root { color-scheme: light dark }
  body { font: 14px/1.5 system-ui, sans-serif; margin: 24px; background: #fbfbfd; color: #1a1a1a }
  @media (prefers-color-scheme: dark) { body { background: #16171a; color: #e8e8ea } }
  h1 { font-size: 18px; margin: 0 0 4px }
  p.lead { color: #777; max-width: 66ch; margin: 0 0 16px }
  .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr)); gap: 24px }
  figure { margin: 0 }
  .shape { background: #CAD8EF; margin: 0 auto 8px; display: block }
  figcaption { text-align: center }
  figcaption b { font-size: 13px }
  .tag { display: block; color: #8a8a8a; font-size: 11px; margin: 2px 0 4px }
  pre { background: rgba(127,127,127,.12); padding: 5px 7px; border-radius: 6px; font-size: 10px;
        overflow-x: auto; white-space: pre-wrap; word-break: break-all; text-align: left; margin: 0 }
</style>
<h1>All shapes → CSS</h1>
<p class="lead">Every <code>PRESET_NAMES</code> entry as a plain <code>&lt;div&gt;</code> shaped by
<code>shapeToCss(resolvePreset(name).ir)</code>. ${PRESET_NAMES.length} shapes —
${tally.radius} <code>border-radius</code>, ${tally.polygon} exact <code>polygon()</code>,
${tally.path} <code>path()</code> fallback (fixed ${W}×${H}px).
Regenerate: <code>bun run gen:shapes:css</code>.</p>
<div class="grid">
${cards}
</div>`

writeFileSync(new URL('./css-all-shapes.html', import.meta.url), html)
console.log(
  `wrote packages/shapes/examples/css-all-shapes.html — ${PRESET_NAMES.length} shapes ` +
    `(${tally.radius} radius, ${tally.polygon} polygon, ${tally.path} path)`,
)
