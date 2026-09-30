import DefaultTheme from 'vitepress/theme'
import type { Theme } from 'vitepress'
import ShapePlayground from './components/ShapePlayground.vue'
import ChartPlayground from './components/ChartPlayground.vue'
import './custom.css'

export default {
  extends: DefaultTheme,
  enhanceApp({ app }) {
    app.component('ShapePlayground', ShapePlayground)
    app.component('ChartPlayground', ChartPlayground)
  },
} satisfies Theme
