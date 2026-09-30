/**
 * mask.ts — pure mask + connected-component primitives over RGBA canvases.
 *
 * A pixel belongs to the foreground ("ink") when it is neither near-white nor
 * transparent. All geometry here is computed on binary masks, so every metric
 * is deterministic and independent of the rasteriser's anti-aliasing mode.
 */

export type Mask = Uint8Array // 1 = ink

export function toMask(rgba: Uint8Array | Buffer, w: number, h: number): Mask {
  const m = new Uint8Array(w * h)
  for (let i = 0, p = 0; i < w * h; i++, p += 4) {
    const near = rgba[p] > 240 && rgba[p + 1] > 240 && rgba[p + 2] > 240
    const transparent = rgba[p + 3] < 16
    m[i] = near || transparent ? 0 : 1
  }
  return m
}

/** A pixel is background when near-white or transparent (ink test on RGBA). */
export function isWhite(data: Uint8Array | Buffer, i: number): boolean {
  return data[i + 3] < 4 || (data[i] > 250 && data[i + 1] > 250 && data[i + 2] > 250)
}

export function count(m: Mask): number {
  let n = 0
  for (let i = 0; i < m.length; i++) n += m[i]
  return n
}

export function bboxOfMask(m: Mask, w: number, h: number): { x0: number; y0: number; x1: number; y1: number } | null {
  let minX = w
  let minY = h
  let maxX = -1
  let maxY = -1
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++)
      if (m[y * w + x]) {
        if (x < minX) minX = x
        if (x > maxX) maxX = x
        if (y < minY) minY = y
        if (y > maxY) maxY = y
      }
  return maxX < 0 ? null : { x0: minX, y0: minY, x1: maxX, y1: maxY }
}

export function centroid(m: Mask, w: number, h: number): [number, number] {
  let sx = 0
  let sy = 0
  let n = 0
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++)
      if (m[y * w + x]) {
        sx += x
        sy += y
        n++
      }
  return n === 0 ? [0, 0] : [sx / n, sy / n]
}

export function iou(a: Mask, b: Mask): number {
  let inter = 0
  let uni = 0
  for (let i = 0; i < a.length; i++) {
    if (a[i] & b[i]) inter++
    if (a[i] | b[i]) uni++
  }
  return uni === 0 ? 1 : inter / uni
}

export const flipH = (m: Mask, w: number, h: number): Mask => {
  const o = new Uint8Array(w * h)
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) o[y * w + x] = m[y * w + (w - 1 - x)]
  return o
}

export const flipV = (m: Mask, w: number, h: number): Mask => {
  const o = new Uint8Array(w * h)
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) o[y * w + x] = m[(h - 1 - y) * w + x]
  return o
}

export const rot180 = (m: Mask, w: number, h: number): Mask => {
  const o = new Uint8Array(w * h)
  for (let i = 0; i < w * h; i++) o[i] = m[w * h - 1 - i]
  return o
}

/** Shape pixels touching background in the 4-neighbourhood (border counts). */
export function outline(m: Mask, w: number, h: number): Mask {
  const o = new Uint8Array(w * h)
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) {
      if (!m[y * w + x]) continue
      const bg =
        x === 0 ||
        y === 0 ||
        x === w - 1 ||
        y === h - 1 ||
        !m[y * w + x - 1] ||
        !m[y * w + x + 1] ||
        !m[(y - 1) * w + x] ||
        !m[(y + 1) * w + x]
      if (bg) o[y * w + x] = 1
    }
  return o
}

/** Two-pass 3–4 chamfer distance (px) to the nearest set pixel of `seed`. */
export function distanceTransform(seed: Mask, w: number, h: number): Float32Array {
  const INF = 1e9
  const d = new Float32Array(w * h)
  for (let i = 0; i < d.length; i++) d[i] = seed[i] ? 0 : INF
  const at = (x: number, y: number) => (x < 0 || y < 0 || x >= w || y >= h ? INF : d[y * w + x])
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) {
      const i = y * w + x
      d[i] = Math.min(d[i], at(x - 1, y) + 3, at(x, y - 1) + 3, at(x - 1, y - 1) + 4, at(x + 1, y - 1) + 4)
    }
  for (let y = h - 1; y >= 0; y--)
    for (let x = w - 1; x >= 0; x--) {
      const i = y * w + x
      d[i] = Math.min(d[i], at(x + 1, y) + 3, at(x, y + 1) + 3, at(x + 1, y + 1) + 4, at(x - 1, y + 1) + 4)
    }
  for (let i = 0; i < d.length; i++) d[i] /= 3
  return d
}

/** Count enclosed background components (= holes). */
export function holeCount(m: Mask, w: number, h: number): number {
  const seen = new Uint8Array(w * h)
  const stack: number[] = []
  const push = (i: number) => {
    if (i >= 0 && i < w * h && !m[i] && !seen[i]) {
      seen[i] = 1
      stack.push(i)
    }
  }
  const drain = () => {
    while (stack.length) {
      const i = stack.pop()!
      const x = i % w
      if (x > 0) push(i - 1)
      if (x < w - 1) push(i + 1)
      if (i >= w) push(i - w)
      if (i < w * (h - 1)) push(i + w)
    }
  }
  // seed every border background pixel → floods the "outside"
  for (let x = 0; x < w; x++) {
    push(x)
    push((h - 1) * w + x)
  }
  for (let y = 0; y < h; y++) {
    push(y * w)
    push(y * w + w - 1)
  }
  drain()

  let holes = 0
  for (let i = 0; i < w * h; i++) {
    if (!m[i] && !seen[i]) {
      holes++
      seen[i] = 1
      stack.push(i)
      drain()
    }
  }
  return holes
}

/**
 * Connected components of a mask (4-neighbourhood, two-pass union-find).
 * Component ids are 1-based; `sizes[k]` = pixel count of component k.
 */
export function connectedComponents(m: Mask, w: number, h: number): { labels: Int32Array; count: number } {
  const labels = new Int32Array(w * h)
  const parent: number[] = [0]
  const find = (a: number): number => {
    let r = a
    while (parent[r] !== r) r = parent[r]
    while (parent[a] !== a) {
      const n = parent[a]
      parent[a] = r
      a = n
    }
    return r
  }
  const union = (a: number, b: number) => {
    const ra = find(a)
    const rb = find(b)
    if (ra !== rb) parent[ra] = rb
  }

  let next = 0
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) {
      const i = y * w + x
      if (!m[i]) continue
      const up = y > 0 ? labels[i - w] : 0
      const left = x > 0 ? labels[i - 1] : 0
      if (up && left) {
        labels[i] = up
        union(up, left)
      } else if (up) labels[i] = up
      else if (left) labels[i] = left
      else {
        labels[i] = ++next
        parent[next] = next
      }
    }

  // relabel roots densely
  const map = new Map<number, number>()
  let count = 0
  for (let i = 0; i < w * h; i++) {
    if (labels[i] === 0) continue
    const root = find(labels[i])
    let id = map.get(root)
    if (id == null) {
      id = ++count
      map.set(root, id)
    }
    labels[i] = id
  }
  return { labels, count }
}

