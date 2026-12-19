/** Remove every `<g …data-og-…>` wrapper (and its matching `</g>`), keeping the contents. */
export function unwrapOg(svg: string): string {
  const out: string[] = []
  const stack: boolean[] = []
  const re = /<g\b[^>]*>|<\/g>/g
  let last = 0
  for (let m = re.exec(svg); m; m = re.exec(svg)) {
    out.push(svg.slice(last, m.index))
    last = re.lastIndex
    if (m[0] === '</g>') {
      if (!stack.pop()) out.push(m[0])
    } else {
      const og = /\sdata-og-/.test(m[0])
      stack.push(og)
      if (!og) out.push(m[0])
    }
  }
  out.push(svg.slice(last))
  return out.join('')
}
