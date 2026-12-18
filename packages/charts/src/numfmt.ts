/**
 * numfmt.ts — Excel / OOXML number-format codes (`c:numFmt/@formatCode`) →
 * text (+ colour). Pure; en-US conventions (`,` groups, `.` decimals,
 * English month and day names).
 *
 * Sections `pos;neg;zero;text` (or conditions `[>100]`), colours `[Red]`,
 * literals ("…", \x, $ - + ( ) : / space …), `_x` (a space), `*x` (fill —
 * dropped), placeholders `0 # ?`, grouping and scaling commas, `%`,
 * scientific `0.00E+00`, fractions `# ?/?` / `0/8`, `General`, and dates /
 * times on Excel serials (1899-12-30 epoch): yyyy yy mmmmm mmmm mmm mm m
 * dddd ddd dd d hh h mm m ss s .0 AM/PM A/P [h] [m] [s].
 */

export interface Formatted {
  text: string
  /** From a `[Red]`-style tag. */
  color?: string
}

const COLORS: Record<string, string> = {
  black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#00FF00',
  magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00',
}
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

type Cond = { op: string; v: number }
interface Section {
  raw: string
  color?: string
  cond?: Cond
}

/** Split on `;` outside quotes / brackets / escapes. */
function splitSections(code: string): string[] {
  const out: string[] = []
  let cur = ''
  for (let i = 0; i < code.length; i++) {
    const c = code[i]
    if (c === '"') {
      const j = code.indexOf('"', i + 1)
      const end = j < 0 ? code.length : j
      cur += code.slice(i, end + 1)
      i = end
    } else if (c === '\\') {
      cur += code.slice(i, i + 2)
      i++
    } else if (c === '[') {
      const j = code.indexOf(']', i)
      const end = j < 0 ? code.length : j
      cur += code.slice(i, end + 1)
      i = end
    } else if (c === ';') {
      out.push(cur)
      cur = ''
    } else cur += c
  }
  out.push(cur)
  return out
}

function parseSection(raw: string): Section {
  const s: Section = { raw }
  s.raw = raw.replace(/\[([^\]]*)\]/g, (m, inner: string) => {
    const low = inner.toLowerCase()
    if (COLORS[low]) {
      s.color = COLORS[low]
      return ''
    }
    if (/^color\d+$/.test(low)) return ''
    const c = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(inner)
    if (c) {
      s.cond = { op: c[1], v: Number(c[2]) }
      return ''
    }
    // [$€-407] / [$-409]: a currency symbol (or a bare locale tag)
    if (inner.startsWith('$')) return '"' + inner.slice(1).split('-')[0] + '"'
    return m // elapsed [h] [m] [s] stay
  })
  return s
}

const test = (c: Cond, v: number) =>
  c.op === '<' ? v < c.v : c.op === '<=' ? v <= c.v : c.op === '>' ? v > c.v : c.op === '>=' ? v >= c.v : c.op === '=' ? v === c.v : v !== c.v

/** Pick the section for `v`; `abs` = the section prints the magnitude (its own sign handling). */
function pick(sections: Section[], v: number): { s: Section; abs: boolean } {
  const num = sections.slice(0, 3)
  if (num.some((s) => s.cond)) {
    for (const s of num) if (s.cond && test(s.cond, v)) return { s, abs: v < 0 && s !== num[0] }
    const rest = num.filter((s) => !s.cond)
    return { s: rest[0] ?? num[num.length - 1], abs: false }
  }
  if (num.length === 1) return { s: num[0], abs: false }
  if (v < 0) return { s: num[1], abs: true }
  if (v === 0 && num.length >= 3) return { s: num[2], abs: false }
  return { s: num[0], abs: false }
}

export function compileFormat(code: string): (v: number) => Formatted {
  const sections = splitSections(code).map(parseSection)
  return (v: number) => {
    if (!Number.isFinite(v)) return { text: '' }
    const { s, abs } = pick(sections, v)
    const x = abs ? Math.abs(v) : v
    const body = s.raw
    const text = /general/i.test(body) && !/"[^"]*general/i.test(body)
      ? body.replace(/general/i, general(x)).replace(/"([^"]*)"/g, '$1')
      : isDate(body)
        ? formatDate(body, x)
        : formatNumber(body, x)
    return s.color ? { text, color: s.color } : { text }
  }
}

/** Excel "General": up to 11 significant digits, scientific for very large / small. */
export function general(v: number): string {
  if (!Number.isFinite(v)) return ''
  if (v === 0) return '0'
  const a = Math.abs(v)
  if (a >= 1e11 || a < 1e-9) {
    const [m, e] = v.toExponential(5).split('e')
    const mant = String(Number(m))
    const ex = Number(e)
    return `${mant}E${ex < 0 ? '-' : '+'}${String(Math.abs(ex)).padStart(2, '0')}`
  }
  return String(Number(v.toPrecision(11)))
}

// ── tokens ────────────────────────────────────────────────

type Tok = { t: 'lit'; s: string } | { t: 'ph'; c: '0' | '#' | '?' } | { t: 'dot' } | { t: 'comma' } | { t: 'pct' } | { t: 'exp'; sign: '+' | '-' } | { t: 'slash' } | { t: 'at' } | { t: 'date'; s: string }

function lex(body: string, dateMode: boolean): Tok[] {
  const out: Tok[] = []
  for (let i = 0; i < body.length; i++) {
    const c = body[i]
    if (c === '"') {
      const j = body.indexOf('"', i + 1)
      const end = j < 0 ? body.length : j
      out.push({ t: 'lit', s: body.slice(i + 1, end) })
      i = end
    } else if (c === '\\') {
      out.push({ t: 'lit', s: body[i + 1] ?? '' })
      i++
    } else if (c === '_') {
      out.push({ t: 'lit', s: ' ' })
      i++
    } else if (c === '*') {
      i++ // fill character: no width to fill here
    } else if (dateMode) {
      const m = /^(\[h+\]|\[m+\]|\[s+\]|AM\/PM|am\/pm|A\/P|a\/p|y+|m+|d+|h+|s+|\.0+|e+)/i.exec(body.slice(i))
      if (m) {
        out.push({ t: 'date', s: m[1] })
        i += m[1].length - 1
      } else out.push({ t: 'lit', s: c })
    } else if (c === '0' || c === '#' || c === '?') out.push({ t: 'ph', c })
    else if (c === '.') out.push({ t: 'dot' })
    else if (c === ',') out.push({ t: 'comma' })
    else if (c === '%') out.push({ t: 'pct' })
    else if ((c === 'E' || c === 'e') && (body[i + 1] === '+' || body[i + 1] === '-')) {
      out.push({ t: 'exp', sign: body[i + 1] as '+' | '-' })
      i++
    } else if (c === '/') out.push({ t: 'slash' })
    else if (c === '@') out.push({ t: 'at' })
    else out.push({ t: 'lit', s: c })
  }
  return out
}

function isDate(body: string): boolean {
  const bare = body.replace(/"[^"]*"/g, '').replace(/\\./g, '')
  return /[ymdhs]|AM\/PM|A\/P/i.test(bare.replace(/E[+-]/gi, ''))
}

// ── numbers ───────────────────────────────────────────────

function roundTo(v: number, dp: number): number {
  const f = 10 ** dp
  return (Math.sign(v) * Math.round(Number((Math.abs(v) * f).toPrecision(15)))) / f
}

function formatNumber(body: string, v: number): string {
  const toks = lex(body, false)
  if (!toks.some((t) => t.t === 'ph')) {
    // no placeholder: literals only (a negative section prints its own sign)
    return toks.map((t) => (t.t === 'lit' ? t.s : t.t === 'pct' ? '%' : t.t === 'at' ? String(v) : t.t === 'comma' ? ',' : t.t === 'dot' ? '.' : '')).join('')
  }
  const neg = v < 0
  let x = Math.abs(v)
  for (const t of toks) if (t.t === 'pct') x *= 100
  // scaling commas: commas right after the last placeholder of the integer / decimal run
  const lastPh = toks.map((t) => t.t).lastIndexOf('ph')
  let k = lastPh + 1
  while (toks[k]?.t === 'comma') {
    x /= 1000
    k++
  }
  const expAt = toks.findIndex((t) => t.t === 'exp')
  if (expAt >= 0) return (neg ? '-' : '') + scientific(toks, expAt, x)
  const slashAt = toks.findIndex((t) => t.t === 'slash')
  if (slashAt >= 0) return (neg ? '-' : '') + fraction(toks, slashAt, x)

  const dotAt = toks.findIndex((t) => t.t === 'dot')
  const intToks = dotAt >= 0 ? toks.slice(0, dotAt) : toks
  const decToks = dotAt >= 0 ? toks.slice(dotAt + 1) : []
  const decPh = decToks.filter((t) => t.t === 'ph') as { t: 'ph'; c: string }[]
  const grouping = intToks.some((t, i) => t.t === 'comma' && intToks.slice(0, i).some((u) => u.t === 'ph') && intToks.slice(i + 1).some((u) => u.t === 'ph'))
  const r = roundTo(x, decPh.length)
  const [ip, fp = ''] = r.toFixed(decPh.length).split('.')
  // integer part: fill placeholders right-to-left; extra digits go before the first one
  const intPh = intToks.filter((t) => t.t === 'ph') as { t: 'ph'; c: string }[]
  let digits = ip === '0' && intPh.every((p) => p.c !== '0') ? '' : ip
  if (grouping && digits.length > 3) digits = digits.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
  let di = digits.length - 1
  const intOut: string[] = []
  for (let i = intToks.length - 1; i >= 0; i--) {
    const t = intToks[i]
    if (t.t === 'ph') {
      // grouped digits may carry commas: take a digit (and any comma before it)
      let piece = ''
      if (di >= 0) {
        piece = digits[di--]
        while (di >= 0 && digits[di] === ',') piece = digits[di--] + piece
      } else piece = t.c === '0' ? '0' : t.c === '?' ? ' ' : ''
      const firstPh = intToks.findIndex((u) => u.t === 'ph') === i
      if (firstPh && di >= 0) {
        piece = digits.slice(0, di + 1) + piece
        di = -1
      }
      intOut.unshift(piece)
    } else if (t.t === 'lit') intOut.unshift(t.s)
    else if (t.t === 'pct') intOut.unshift('%')
    else if (t.t === 'at') intOut.unshift(String(v))
    // grouping / scaling commas print nothing
  }
  // decimal part: fill left-to-right; trailing '#' drop zeros, '?' pad spaces
  const decOut: string[] = []
  let fi = 0
  const keep = (() => {
    let n = fp.length
    for (let i = decPh.length - 1; i >= 0 && n > 0; i--) {
      if (decPh[i].c === '0') break
      if (fp[i] === '0') n--
      else break
    }
    return n
  })()
  for (const t of decToks) {
    if (t.t === 'ph') {
      const d = fp[fi]
      decOut.push(fi < keep ? d : t.c === '0' ? d : t.c === '?' ? ' ' : '')
      fi++
    } else if (t.t === 'lit') decOut.push(t.s)
    else if (t.t === 'pct') decOut.push('%')
  }
  const hasDec = decPh.length > 0 && (decOut.join('').trim() !== '' || decPh.some((p) => p.c !== '#'))
  const out = intOut.join('') + (dotAt >= 0 && (hasDec || decPh.length === 0) ? '.' : '') + decOut.join('')
  const zeroish = /[1-9]/.test(out) === false
  return (neg && !zeroish ? '-' : '') + out
}

function scientific(toks: Tok[], expAt: number, x: number): string {
  const mantToks = toks.slice(0, expAt)
  const dotAt = mantToks.findIndex((t) => t.t === 'dot')
  const intPh = (dotAt >= 0 ? mantToks.slice(0, dotAt) : mantToks).filter((t) => t.t === 'ph').length || 1
  const decPh = dotAt >= 0 ? mantToks.slice(dotAt + 1).filter((t) => t.t === 'ph').length : 0
  const expPh = toks.slice(expAt + 1).filter((t) => t.t === 'ph').length || 1
  const sign = (toks[expAt] as { sign: '+' | '-' }).sign
  let e = x === 0 ? 0 : Math.floor(Math.log10(x))
  // engineering: exponent a multiple of the integer digits
  e = intPh > 1 ? Math.floor(e / intPh) * intPh : e
  let m = x / 10 ** e
  m = roundTo(m, decPh)
  if (m >= 10 ** intPh) {
    m /= 10 ** intPh
    e += intPh
  }
  const ms = m.toFixed(decPh)
  const es = String(Math.abs(e)).padStart(expPh, '0')
  return `${ms}E${e < 0 ? '-' : sign === '+' ? '+' : ''}${es}`
}

function fraction(toks: Tok[], slashAt: number, x: number): string {
  const denToks = toks.slice(slashAt + 1)
  const fixedDen = Number(denToks.filter((t) => t.t === 'lit' && /\d/.test(t.s)).map((t) => (t as { s: string }).s).join('')) ||
    Number(denToks.filter((t) => t.t === 'ph' && (t as { c: string }).c === '0').length ? '' : '')
  const before = toks.slice(0, slashAt)
  // "# ?/?" — an integer part, then the fraction; "?/?" — an improper fraction
  const space = before.findIndex((t) => t.t === 'lit' && t.s === ' ')
  const whole = space >= 0 ? Math.trunc(x) : 0
  const f = x - whole
  const denDigits = denToks.filter((t) => t.t === 'ph').length || 1
  let num = 0
  let den = 1
  if (fixedDen) {
    den = fixedDen
    num = Math.round(f * den)
  } else {
    let best = Infinity
    for (let d = 1; d < 10 ** denDigits; d++) {
      const n = Math.round(f * d)
      const err = Math.abs(f - n / d)
      if (err < best - 1e-12) {
        best = err
        num = n
        den = d
      }
    }
  }
  if (num === den) return String(whole + 1)
  if (num === 0) return space >= 0 ? String(whole) : '0'
  return (space >= 0 && whole ? `${whole} ` : '') + `${num}/${den}`
}

// ── dates ─────────────────────────────────────────────────

function formatDate(body: string, serial: number): string {
  const toks = lex(body, true)
  const ms = Math.round((serial - Math.floor(serial)) * 86400000)
  const day = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000 + ms)
  const ampm = toks.some((t) => t.t === 'date' && /^(AM\/PM|A\/P)$/i.test(t.s))
  const pad = (n: number, w: number) => String(n).padStart(w, '0')
  const H = day.getUTCHours()
  const out: string[] = []
  toks.forEach((t, i) => {
    if (t.t !== 'date') {
      out.push(t.t === 'lit' ? t.s : t.t === 'dot' ? '.' : t.t === 'comma' ? ',' : t.t === 'slash' ? '/' : '')
      return
    }
    const s = t.s
    const low = s.toLowerCase()
    // `m` is minutes right after an hour or right before seconds
    const prev = toks.slice(0, i).reverse().find((u) => u.t === 'date') as { s: string } | undefined
    const next = toks.slice(i + 1).find((u) => u.t === 'date') as { s: string } | undefined
    const minutes = low[0] === 'm' && low.length <= 2 && ((prev && /^\[?h/i.test(prev.s)) || (next && /^\[?s/i.test(next.s)))
    if (low.startsWith('[h')) out.push(pad(Math.floor(serial * 24), s.length - 2))
    else if (low.startsWith('[m')) out.push(pad(Math.floor(serial * 1440), s.length - 2))
    else if (low.startsWith('[s')) out.push(pad(Math.floor(serial * 86400), s.length - 2))
    else if (low[0] === 'y') out.push(low.length <= 2 ? pad(day.getUTCFullYear() % 100, 2) : String(day.getUTCFullYear()))
    else if (minutes) out.push(low.length === 2 ? pad(day.getUTCMinutes(), 2) : String(day.getUTCMinutes()))
    else if (low[0] === 'm') {
      const mo = day.getUTCMonth()
      out.push(low.length === 1 ? String(mo + 1) : low.length === 2 ? pad(mo + 1, 2) : low.length === 3 ? MONTHS[mo].slice(0, 3) : low.length === 4 ? MONTHS[mo] : MONTHS[mo][0])
    } else if (low[0] === 'd') {
      const wd = day.getUTCDay()
      out.push(low.length === 1 ? String(day.getUTCDate()) : low.length === 2 ? pad(day.getUTCDate(), 2) : low.length === 3 ? DAYS[wd].slice(0, 3) : DAYS[wd])
    } else if (low[0] === 'h') {
      const h = ampm ? ((H + 11) % 12) + 1 : H
      out.push(low.length === 2 ? pad(h, 2) : String(h))
    } else if (low[0] === 's') out.push(low.length === 2 ? pad(day.getUTCSeconds(), 2) : String(day.getUTCSeconds()))
    else if (low.startsWith('.0')) out.push('.' + pad(Math.floor((day.getUTCMilliseconds() / 1000) * 10 ** (s.length - 1)), s.length - 1))
    else if (low === 'am/pm') out.push(H < 12 ? 'AM' : 'PM')
    else if (low === 'a/p') out.push(H < 12 ? 'A' : 'P')
    else out.push(s)
  })
  return out.join('')
}
