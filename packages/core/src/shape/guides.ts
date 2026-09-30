/**
 * shape/guides.ts — the DrawingML "guide formula" mini-language.
 *
 * A preset's geometry is a list of named guides, each a
 * `"<op> <a> <b> <c>"` string whose operands are numbers or earlier guide
 * names. Evaluating them left to right yields the variables the path template
 * references. Grammar: ECMA-376 Part 1 §20.1.9.11 (`ST_GeomGuideName` /
 * the operation set on `a:gd/@fmla`).
 *
 * Angles in these formulas are 60000ths of a degree (`cd4 = 5400000` = 90°).
 * `sin`/`cos`/`tan` take `(value, angle60k)` and return `value * fn(angle)`.
 */

export interface Guide {
  name: string
  // Formula string, op first. Examples: "*/ w 3 4", "pin 0 adj 50000", "val 10800000".
  fmla: string
}

export type GuideEnv = Record<string, number>

const DEG60K = 60000
const toRad = (a: number) => (a / DEG60K) * (Math.PI / 180)

/** Seed variables every preset can assume (`w`, `h` supplied by the caller). */
export function baseEnv(w: number, h: number): GuideEnv {
  const ss = Math.min(w, h)
  const ls = Math.max(w, h)
  return {
    w,
    h,
    ss,
    ls,
    l: 0,
    t: 0,
    r: w,
    b: h,
    hc: w / 2,
    vc: h / 2,
    wd2: w / 2,
    hd2: h / 2,
    ssd2: ss / 2,
    ssd4: ss / 4,
    ssd6: ss / 6,
    ssd8: ss / 8,
    // common angle guides
    cd4: 5400000,
    cd2: 10800000,
    '3cd4': 16200000,
    cd8: 2700000,
    '3cd8': 8100000,
    '5cd8': 13500000,
    '7cd8': 18900000,
  }
}

function operand(tok: string, env: GuideEnv): number {
  if (tok in env) return env[tok]
  const n = Number(tok)
  if (!Number.isNaN(n)) return n
  return 0
}

/** Evaluate one formula string against the running environment. */
export function evalFormula(fmla: string, env: GuideEnv): number {
  const parts = fmla.trim().split(/\s+/)
  const op = parts[0]
  const a = () => operand(parts[1], env)
  const b = () => operand(parts[2], env)
  const c = () => operand(parts[3], env)
  switch (op) {
    case 'val':
      return a()
    case '*/':
      return (a() * b()) / (c() || 1)
    case '+-':
      return a() + b() - c()
    case '+/':
      return (a() + b()) / (c() || 1)
    case '?:':
      return a() > 0 ? b() : c()
    case 'abs':
      return Math.abs(a())
    case 'min':
      return Math.min(a(), b())
    case 'max':
      return Math.max(a(), b())
    case 'sqrt':
      return Math.sqrt(Math.max(0, a()))
    case 'mod': {
      // vector magnitude: sqrt(a² + b² + c²)
      const x = a()
      const y = b()
      const z = c()
      return Math.sqrt(x * x + y * y + z * z)
    }
    case 'pin': {
      // pin x lo..hi  → clamp b into [a, c]
      const lo = a()
      const x = b()
      const hi = c()
      return x < lo ? lo : x > hi ? hi : x
    }
    case 'sin':
      return a() * Math.sin(toRad(b()))
    case 'cos':
      return a() * Math.cos(toRad(b()))
    case 'tan':
      return a() * Math.tan(toRad(b()))
    case 'at2':
      // 60000ths of a degree, DrawingML arg order at2(x, y)
      return (Math.atan2(b(), a()) * 180) / Math.PI * DEG60K
    case 'cat2':
      // c * cos(atan2(b, a))
      return c() * Math.cos(Math.atan2(b(), a()))
    case 'sat2':
      return c() * Math.sin(Math.atan2(b(), a()))
    default:
      return 0
  }
}

/**
 * Evaluate a guide list in order. `seed` supplies adjust values and any
 * overrides; the result is `baseEnv` + adjust values + every computed guide.
 */
export function evalGuides(
  w: number,
  h: number,
  guides: readonly Guide[],
  seed: GuideEnv = {},
): GuideEnv {
  const env: GuideEnv = { ...baseEnv(w, h), ...seed }
  for (const g of guides) env[g.name] = evalFormula(g.fmla, env)
  return env
}
