declare function looksSame(
  image1: string | Buffer,
  image2: string | Buffer,
  options?: looksSame.LooksSameOptions,
): Promise<looksSame.LooksSameResult>

declare namespace looksSame {
  export interface LooksSameOptions {
    strict?: boolean
    tolerance?: number
    antialiasingTolerance?: number
    ignoreAntialiasing?: boolean
    ignoreCaret?: boolean
    ignoreRectangles?: boolean
    pixelThreshold?: number
    colorThreshold?: number
    highlightColor?: string
  }

  export interface LooksSameResult {
    equal: boolean
    diffBounds?: { left: number; top: number; right: number; bottom: number }
    diffClusters?: { left: number; top: number; right: number; bottom: number }[]
  }

  export interface CreateDiffOptions extends LooksSameOptions {
    reference: string | Buffer
    current: string | Buffer
    diff: string | Buffer
  }

  export function createDiff(options: CreateDiffOptions): Promise<void>
}

export = looksSame
