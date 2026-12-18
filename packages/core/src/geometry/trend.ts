/**
 * geometry/trend.ts — trendlines and error-bar amounts, as Excel / PowerPoint
 * compute them. Pure.
 *
 * Fits are least squares: `linear` y = m·x + b (optionally through a fixed
 * intercept), `poly` (order 2–6), and the log-transformed ones — `exp`
 * y = c·e^(b·x) (fit of ln y), `log` y = c·ln x + b, `power` y = c·x^b (fit
 * of ln y on ln x). R² is computed in the space the fit is made in (Excel).
 * `movingAvg` averages the last `period` points. On a category axis x is the
 * category number, 1…n.
 */

export type TrendType = 'linear' | 'exp' | 'log' | 'poly' | 'power' | 'movingAvg'

export interface TrendFit {
  /** y at x (NaN outside the model's domain). */
  at(x: number): number
  /** Coefficients, highest power first (`poly`, `linear`: [m, b]; `exp` / `power`: [c, b]; `log`: [c, b]). */
  coef: number[]
  r2: number
}

/** Solve the square system A·x = y (Gaussian elimination, partial pivoting). */
function solve(A: number[][], y: number[]): number[] | null {
  const n = y.length
  const M = A.map((r, i) => [...r, y[i]])
  for (let c = 0; c < n; c++) {
    let p = c
    for (let r = c + 1; r < n; r++) if (Math.abs(M[r][c]) > Math.abs(M[p][c])) p = r
    if (Math.abs(M[p][c]) < 1e-12) return null
    ;[M[c], M[p]] = [M[p], M[c]]
    for (let r = 0; r < n; r++) {
      if (r === c) continue
      const f = M[r][c] / M[c][c]
      for (let k = c; k <= n; k++) M[r][k] -= f * M[c][k]
    }
  }
  return M.map((r, i) => r[n] / r[i])
}

/** Least-squares polynomial of `order` (1 = a line), highest power first; `b0` pins the constant term. */
function polyFit(xs: number[], ys: number[], order: number, b0?: number): number[] | null {
  const k = order
  const cols = b0 == null ? k + 1 : k
  const pow = (x: number, j: number) => Math.pow(x, k - j) // j = 0 → x^k
  const A = Array.from({ length: cols }, () => new Array<number>(cols).fill(0))
  const v = new Array<number>(cols).fill(0)
  xs.forEach((x, i) => {
    const y = ys[i] - (b0 ?? 0)
    for (let r = 0; r < cols; r++) {
      v[r] += pow(x, r) * y
      for (let c = 0; c < cols; c++) A[r][c] += pow(x, r) * pow(x, c)
    }
  })
  const s = solve(A, v)
  if (!s) return null
  return b0 == null ? s : [...s, b0]
}

const horner = (c: number[], x: number) => c.reduce((a, k) => a * x + k, 0)

function rSquared(ys: number[], fit: number[]): number {
  const mean = ys.reduce((a, b) => a + b, 0) / (ys.length || 1)
  let ssr = 0
  let sst = 0
  ys.forEach((y, i) => {
    ssr += (y - fit[i]) ** 2
    sst += (y - mean) ** 2
  })
  return sst > 0 ? 1 - ssr / sst : 1
}

/**
 * Fit a trendline to the points (`xs[i]`, `ys[i]`). Points a model can't take
 * (y ≤ 0 for exp / power, x ≤ 0 for log / power) are left out, as Excel does
 * not plot such a trendline at all — null when too few points remain.
 */
export function fitTrend(
  type: Exclude<TrendType, 'movingAvg'>,
  xs: number[],
  ys: number[],
  opts: { order?: number; intercept?: number } = {},
): TrendFit | null {
  const pts = xs.map((x, i) => [x, ys[i]] as const).filter(([x, y]) => Number.isFinite(x) && Number.isFinite(y))
  const okX = type === 'log' || type === 'power'
  const okY = type === 'exp' || type === 'power'
  if (pts.some(([x, y]) => (okX && x <= 0) || (okY && y <= 0))) return null
  const X = pts.map(([x]) => (okX ? Math.log(x) : x))
  const Y = pts.map(([, y]) => (okY ? Math.log(y) : y))
  if (pts.length < 2) return null
  if (type === 'poly' || type === 'linear') {
    const order = type === 'linear' ? 1 : Math.max(2, Math.min(6, opts.order ?? 2))
    const c = polyFit(X, Y, order, opts.intercept)
    if (!c) return null
    return { at: (x) => horner(c, x), coef: c, r2: rSquared(Y, X.map((x) => horner(c, x))) }
  }
  // exp: ln y = ln c + b·x · power: ln y = ln c + b·ln x · log: y = c·ln x + b
  const c = polyFit(X, Y, 1, type === 'exp' && opts.intercept != null && opts.intercept > 0 ? Math.log(opts.intercept) : undefined)
  if (!c) return null
  const [m, b] = c
  const r2 = rSquared(Y, X.map((x) => m * x + b))
  if (type === 'log') return { at: (x) => (x > 0 ? m * Math.log(x) + b : NaN), coef: [m, b], r2 }
  const cc = Math.exp(b)
  if (type === 'exp') return { at: (x) => cc * Math.exp(m * x), coef: [cc, m], r2 }
  return { at: (x) => (x > 0 ? cc * Math.pow(x, m) : NaN), coef: [cc, m], r2 }
}

/** Moving average: from the `period`-th point on, the mean of the last `period` points. */
export function movingAverage(xs: number[], ys: number[], period: number): { x: number; y: number }[] {
  const p = Math.max(2, Math.round(period))
  const out: { x: number; y: number }[] = []
  for (let i = p - 1; i < ys.length; i++) {
    const w = ys.slice(i - p + 1, i + 1)
    if (w.some((v) => !Number.isFinite(v))) continue
    out.push({ x: xs[i], y: w.reduce((a, b) => a + b, 0) / p })
  }
  return out
}

export type ErrValType = 'fixedVal' | 'percentage' | 'stdDev' | 'stdErr' | 'cust'

/**
 * Error-bar extent per point: [low, high] around which each bar is drawn.
 * `stdDev` bars are centred on the series MEAN (val × sample SD each way);
 * `stdErr` is the sample SD / √n around each value (Excel; measured).
 */
export function errorRange(
  values: (number | null)[],
  valType: ErrValType,
  val: number,
  type: 'both' | 'plus' | 'minus',
  cust?: { plus?: (number | null)[]; minus?: (number | null)[] },
): ([number, number] | null)[] {
  const v = values.filter((x): x is number => x != null && Number.isFinite(x))
  const n = v.length
  const mean = v.reduce((a, b) => a + b, 0) / (n || 1)
  const sd = n > 1 ? Math.sqrt(v.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1)) : 0
  return values.map((y, i) => {
    if (y == null || !Number.isFinite(y)) return null
    let c = y
    let up = 0
    let dn = 0
    switch (valType) {
      case 'fixedVal':
        up = dn = val
        break
      case 'percentage':
        up = dn = Math.abs((y * val) / 100)
        break
      case 'stdDev':
        c = mean
        up = dn = val * sd
        break
      case 'stdErr':
        up = dn = n > 0 ? sd / Math.sqrt(n) : 0
        break
      case 'cust':
        up = cust?.plus?.[i] ?? 0
        dn = cust?.minus?.[i] ?? 0
        break
    }
    return [type === 'plus' ? c : c - dn, type === 'minus' ? c : c + up]
  })
}
