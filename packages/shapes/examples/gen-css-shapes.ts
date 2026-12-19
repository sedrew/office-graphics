/**
 * gen-css-shapes.ts — bake the Shape-IR → CSS output for the seed shapes into a
 * static gallery you can open in a browser.
 *
 *   bun --conditions=@office-graphics/source packages/shapes/examples/gen-css-shapes.ts   → css-shapes.html
 */
import { writeFileSync } from 'node:fs'
import { shape, SHAPE_NAMES, type ShapeName } from '@office-graphics/core/shape/library.js'
import { shapeToCss } from '../src/render/css.js'

const W = 200
const H = 130
const adjFor = (n: ShapeName): number[] | undefined =>
  n === 'pie' ? [0, 270] : n === 'donut' ? [0.28] : n === 'roundRect' ? [0.18] : undefined

const cards = SHAPE_NAMES.map((name) => {
  const s = shape(name, { w: W, h: H, adj: adjFor(name) })
  const css = shapeToCss(s)

  let decl = ''
  let note = ''
  if (css.via === 'border-radius') decl = `border-radius: ${css.borderRadius};`
  else if (css.via === 'clip-path') {
    decl = `clip-path: ${css.clipPath};`
    note = css.exact
      ? 'exact — polygon(), works everywhere'
      : `path() fallback — box must be ${css.basis.w}×${css.basis.h}px`
  } else decl = '/* no shaping needed */'

  const box =
    css.via === 'clip-path' && !css.exact
      ? `width:${css.basis.w}px;height:${css.basis.h}px`
      : `width:${W}px;height:${H}px`

  return `
    <figure>
      <div class="shape" style="${box};${decl.replace(/;$/, '')}"></div>
      <figcaption>
        <b>${name}</b> <span class="kind">${s.kind}</span>
        ${note ? `<span class="note">${note}</span>` : ''}
        <pre>${escapeHtml(decl)}</pre>
        <pre class="ir">${escapeHtml(JSON.stringify(s, roundNums, 1))}</pre>
      </figcaption>
    </figure>`
}).join('\n')

const html = `<!doctype html><meta charset="utf-8">
<title>Shape IR → CSS</title>
<style>
  :root { color-scheme: light dark }
  body { font: 14px/1.5 system-ui, sans-serif; margin: 24px; background: #fbfbfd; color: #1a1a1a }
  @media (prefers-color-scheme: dark) { body { background: #16171a; color: #e8e8ea } }
  h1 { font-size: 18px } p.lead { color: #666; max-width: 60ch }
  .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 28px; margin-top: 24px }
  figure { margin: 0 }
  .shape { background: #CAD8EF; margin-bottom: 10px }
  figcaption b { font-size: 15px } .kind { color: #888; font-size: 12px; margin-left: 6px }
  .note { display: block; color: #b26a00; font-size: 12px; margin: 4px 0 }
  pre { background: rgba(127,127,127,.12); padding: 6px 8px; border-radius: 6px; font-size: 12px; overflow-x: auto; white-space: pre-wrap; margin: 6px 0 0 }
  pre.ir { font-size: 11px; color: #777 }
</style>
<h1>Shape IR → CSS</h1>
<p class="lead">Each box is a plain <code>&lt;div&gt;</code> shaped by the string
<code>shapeToCss(shape(name, {w, h}))</code> returns — <code>border-radius</code> where it can,
exact <code>clip-path: polygon()</code> for straight edges, <code>path()</code> only for real curves.
Regenerate with <code>bun packages/shapes/examples/gen-css-shapes.ts</code>.</p>
<div class="grid">
${cards}
</div>`

writeFileSync(new URL('./css-shapes.html', import.meta.url), html)
console.log('wrote packages/shapes/examples/css-shapes.html')

function escapeHtml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}
function roundNums(_k: string, v: unknown): unknown {
  return typeof v === 'number' ? Math.round(v * 100) / 100 : v
}
