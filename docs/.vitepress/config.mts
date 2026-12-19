import { defineConfig } from 'vitepress'
import { sourceResolve } from '../../source-conditions'

// GitHub Pages project site is served from https://<user>.github.io/<repo>/ —
// set `base` to "/<repo>/". Change this if the repository is renamed or if you
// deploy to a user/org site (then use "/").
const base = '/office-graphics/'

export default defineConfig({
  base,
  lang: 'en-US',
  title: 'office-graphics',
  description: 'Interactive playground for MS Office auto-shapes rendered to SVG',
  appearance: false, // light theme only, no toggle

  head: [['link', { rel: 'icon', href: `${base}favicon.svg` }]],

  themeConfig: {
    nav: [
      { text: 'Shapes', link: '/' },
      { text: 'Charts', link: '/charts' },
      { text: 'GitHub', link: 'https://github.com/sedrew/office-graphics' },
    ],
    socialLinks: [{ icon: 'github', link: 'https://github.com/sedrew/office-graphics' }],
    outline: false,
  },

  vite: {
    // The workspace packages resolve to their TS source through the
    // `@office-graphics/source` condition — Vite transpiles them on the fly,
    // no separate build step needed.
    resolve: sourceResolve.resolve,
    ssr: {
      ...sourceResolve.ssr,
      noExternal: ['@office-graphics/shapes', '@office-graphics/charts', '@office-graphics/core'],
    },
  },
})
