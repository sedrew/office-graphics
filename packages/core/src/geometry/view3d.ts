/**
 * geometry/view3d.ts — PowerPoint's 3-D chart projection of the plot cube. Pure.
 *
 * World: x along the categories (0…w), y up (0…h), z into the chart
 * (0 = front, d = back). The cube is the plot area's inner box w × h with the
 * chart's depth d; its projection is scaled to fill `fill` of the box, centred.
 * Measured on PowerPoint 16.93 (`charts/tests/three-d`):
 * - `rAngAx`: oblique — the back wall faces the viewer; the front is shifted
 *   by (−d·sin rotY, d·sin rotX).
 * - otherwise: turned about the vertical by rotY, tilted by rotX (orthographic
 *   at `perspective` 0, 1 pt rms). With perspective it is a pinhole camera
 *   with exactly that orientation; its distance is approximated as
 *   0.415·w / sin(perspective/4 °) from the cube centre (≈ 4 pt at the default
 *   view, more at strong perspective and large rotY — the exact rule is open).
 */
import type { Box, Pt } from './types.js'

export type Vec3 = [number, number, number]

export interface View3DSpec {
  /** Elevation, degrees. */
  rotX: number
  /** Turn about the vertical, degrees. */
  rotY: number
  /** `c:perspective` (0 = none). */
  perspective: number
  /** Right-angle axes (oblique, no perspective). */
  rAngAx: boolean
}

export interface Projection3D {
  project(p: Vec3): Pt
  /** Does a face through `centre` with outward `normal` look toward the viewer? */
  facing(centre: Vec3, normal: Vec3): boolean
  /** Distance from the viewer, for painter's order (larger = farther). */
  depth(p: Vec3): number
}

const rad = (deg: number) => (deg * Math.PI) / 180

export function projectCube(view: View3DSpec, cube: { w: number; h: number; d: number }, box: Box, fill = 0.973): Projection3D {
  const { w, h, d } = cube
  const e = rad(view.rotX)
  let raw: (p: Vec3) => [number, number]
  let facing: Projection3D['facing']
  let depth: Projection3D['depth']

  if (view.rAngAx) {
    const sr = Math.sin(rad(view.rotY))
    const se = Math.sin(e)
    raw = ([x, y, z]) => [x - (d - z) * sr, -y + (d - z) * se]
    // the direction toward the viewer in world terms
    const toward: Vec3 = [sr, se, -1]
    facing = (_c, n) => n[0] * toward[0] + n[1] * toward[1] + n[2] * toward[2] > 0
    depth = ([x, y, z]) => -(x * toward[0] + y * toward[1] + z * toward[2])
  } else {
    const r = -rad(view.rotY)
    const [cr, sr, ce, se] = [Math.cos(r), Math.sin(r), Math.cos(e), Math.sin(e)]
    // world → camera axes (x right, y up, z away from the viewer), no translation
    const turn = ([x, y, z]: Vec3): Vec3 => {
      const x1 = x * cr - z * sr
      const z1 = x * sr + z * cr
      return [x1, y * ce + z1 * se, -y * se + z1 * ce]
    }
    const cam = ([x, y, z]: Vec3): Vec3 => turn([x - w / 2, y - h / 2, z - d / 2])
    const dist = view.perspective > 0 ? (0.415 * w) / Math.sin(rad(view.perspective / 4)) : 0
    raw = (p) => {
      const [x, y, z] = cam(p)
      const s = dist ? dist / (dist + z) : 1
      return [x * s, -y * s]
    }
    facing = (c, n) => {
      const nc = turn(n)
      if (!dist) return nc[2] < 0
      const cc = cam(c)
      return nc[0] * -cc[0] + nc[1] * -cc[1] + nc[2] * (-dist - cc[2]) > 0
    }
    depth = (p) => cam(p)[2]
  }

  // fit the projected cube into the box
  const corners: Vec3[] = []
  for (const x of [0, w]) for (const y of [0, h]) for (const z of [0, d]) corners.push([x, y, z])
  const pts = corners.map(raw)
  const lo = [Math.min(...pts.map((p) => p[0])), Math.min(...pts.map((p) => p[1]))]
  const hi = [Math.max(...pts.map((p) => p[0])), Math.max(...pts.map((p) => p[1]))]
  const s = Math.min((box.w * fill) / (hi[0] - lo[0] || 1), (box.h * fill) / (hi[1] - lo[1] || 1))
  const ox = box.x + box.w / 2 - (s * (lo[0] + hi[0])) / 2
  const oy = box.y + box.h / 2 - (s * (lo[1] + hi[1])) / 2
  return {
    project: (p) => {
      const [x, y] = raw(p)
      return { x: ox + s * x, y: oy + s * y }
    },
    facing,
    depth,
  }
}
