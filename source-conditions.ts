/**
 * Inside this repo the workspace packages resolve to their TypeScript source
 * (`src/`) through the `@office-graphics/source` export condition, so tests,
 * the docs site and scripts run without a build. Published tarballs ship
 * `dist/` only; consumers never set this condition and get `dist/`.
 *
 * Vite (vitest, vitepress) replaces its default conditions when any are set,
 * so the defaults are repeated here. tsc reads `customConditions` from
 * `tsconfig.base.json`; bun / tsx take `--conditions=@office-graphics/source`.
 */
export const SOURCE_CONDITION = '@office-graphics/source'

export const sourceResolve = {
  resolve: { conditions: [SOURCE_CONDITION, 'module', 'browser', 'development|production'] },
  ssr: { resolve: { conditions: [SOURCE_CONDITION, 'module', 'node', 'development|production'] } },
}
