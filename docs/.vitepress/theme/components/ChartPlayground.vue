<script setup lang="ts">
import { computed, reactive, ref, watch, onMounted, onBeforeUnmount } from 'vue'
import {
  GROUPS,
  ALL_CHARTS,
  PALETTES,
  NUM_FORMATS,
  TICK_MARKS,
  LABEL_POSITIONS,
  DLBL_POSITIONS,
  renderIcon,
  renderStage,
  defaultState,
  type ChartDef,
  type AxisState,
} from '../charts.catalog'

/* ── chart-type picker state ─────────────────────────────────────────────── */
const currentId = ref(ALL_CHARTS[0].id)
const menuOpen = ref(false)
const current = computed<ChartDef>(() => ALL_CHARTS.find((c) => c.id === currentId.value)!)

function selectChart(id: string) {
  currentId.value = id as typeof currentId.value
  menuOpen.value = false
}

/* one icon per chart type, built once at fixed sample data */
const icons: Record<string, string> = {}
for (const c of ALL_CHARTS) icons[c.id] = renderIcon(c)

/* close menu on outside click */
const root = ref<HTMLElement | null>(null)
function onDocClick(e: MouseEvent) {
  if (root.value && !root.value.contains(e.target as Node)) menuOpen.value = false
}
onMounted(() => document.addEventListener('click', onDocClick))
onBeforeUnmount(() => document.removeEventListener('click', onDocClick))

/* ── formatting state (mirrors Excel/PowerPoint's Format panes) ──────────── */
const state = reactive(defaultState())

/* categories — a single comma-separated field, source of truth is state.categories */
const categoriesText = computed({
  get: () => state.categories.join(', '),
  set: (v: string) => { state.categories = v.split(',').map((s) => s.trim()).filter(Boolean) },
})

/* series — an editable text form (name / values / color) kept in sync with
 * state.series + state.seriesColors via a watcher, so partially-typed values
 * ("4.3, 6.") don't get clobbered on every keystroke. */
const rows = reactive(
  state.series.map((s, i) => ({ name: s.name, valuesText: s.values.join(', '), color: state.seriesColors[i] ?? '' })),
)
watch(
  rows,
  (rs) => {
    state.series = rs.map((r) => ({ name: r.name || 'Series', values: r.valuesText.split(',').map((v) => Number(v.trim()) || 0) }))
    state.seriesColors = rs.map((r) => r.color || null)
  },
  { deep: true },
)

function addSeries() {
  if (rows.length >= 4) return
  rows.push({ name: `Series ${rows.length + 1}`, valuesText: state.categories.map(() => 5).join(', '), color: '' })
}
function removeSeries(i: number) {
  if (rows.length <= 1) return
  rows.splice(i, 1)
}

/* ── Data tab: table vs raw JSON ──────────────────────────────────────────── */
const dataTab = ref<'table' | 'json'>('table')
const jsonText = ref('')
const jsonError = ref('')

function openJsonTab() {
  jsonText.value = JSON.stringify({ categories: state.categories, series: state.series }, null, 2)
  jsonError.value = ''
  dataTab.value = 'json'
}
function applyJson() {
  try {
    const parsed = JSON.parse(jsonText.value)
    if (!Array.isArray(parsed.categories) || !Array.isArray(parsed.series)) {
      throw new Error('Expected { "categories": [...], "series": [...] }')
    }
    const cats = parsed.categories.map((c: unknown) => String(c))
    const ser = parsed.series.map((s: { name?: unknown; values?: unknown[] }) => ({
      name: String(s.name ?? 'Series'),
      values: Array.isArray(s.values) ? s.values.map((v) => Number(v) || 0) : [],
    }))
    if (ser.length === 0) throw new Error('"series" must have at least one entry')
    state.categories = cats
    state.series = ser
    state.seriesColors = ser.map((_: unknown, i: number) => state.seriesColors[i] ?? null)
    rows.splice(0, rows.length, ...ser.map((s: { name: string; values: number[] }, i: number) => ({
      name: s.name,
      valuesText: s.values.join(', '),
      color: state.seriesColors[i] || '',
    })))
    jsonError.value = ''
    dataTab.value = 'table'
  } catch (e) {
    jsonError.value = e instanceof Error ? e.message : String(e)
  }
}

/* ── nullable-number helper for axis bounds/units ("" input = auto) ──────── */
function nullableNumber(obj: AxisState, key: 'min' | 'max' | 'majorUnit' | 'minorUnit') {
  return computed<number | string>({
    get: () => obj[key] ?? '',
    set: (v) => { obj[key] = v === '' || v == null ? null : Number(v) },
  })
}
const axisBMin = nullableNumber(state.axisB, 'min')
const axisBMax = nullableNumber(state.axisB, 'max')
const axisBMajorUnit = nullableNumber(state.axisB, 'majorUnit')
const axisBMinorUnit = nullableNumber(state.axisB, 'minorUnit')
const axisAMin = nullableNumber(state.axisA, 'min')
const axisAMax = nullableNumber(state.axisA, 'max')
const axisAMajorUnit = nullableNumber(state.axisA, 'majorUnit')
const axisAMinorUnit = nullableNumber(state.axisA, 'minorUnit')

/* ── stage render ─────────────────────────────────────────────────────────── */
function safe(fn: () => string) {
  try {
    return fn()
  } catch (e) {
    return `<!-- ${String(e)} -->`
  }
}
const stageSvg = computed(() => safe(() => responsive(renderStage(current.value, state, 640, 400))))

function responsive(svg: string) {
  return svg
    .replace(/(<svg[^>]*?)\s+width="[^"]*"/, '$1')
    .replace(/(<svg[^>]*?)\s+height="[^"]*"/, '$1')
    .replace(/<svg /, '<svg preserveAspectRatio="xMidYMid meet" ')
}

const isPie = computed(() => current.value.family === 'pie' || current.value.family === 'doughnut')
const hasAxisA = computed(() => current.value.axisKind === 'catVal' || current.value.axisKind === 'valVal')
const hasAxisB = computed(() => current.value.axisKind !== 'none')
const axisAIsValue = computed(() => current.value.axisKind === 'valVal')
const axisALabel = computed(() => (current.value.axisKind === 'valVal' ? 'Horizontal axis (value)' : 'Category axis'))
const axisBLabel = computed(() => (current.value.axisKind === 'valVal' ? 'Vertical axis (value)' : 'Value axis'))

/* ── right-panel accordion ────────────────────────────────────────────────── */
type Section = 'data' | 'title' | 'legend' | 'dataLabels' | 'series' | 'axes' | 'style'
const openSection = ref<Section>('data')
function toggle(section: Section) {
  openSection.value = section
}

const LEGEND_OPTIONS: { id: typeof state.legend.position; label: string }[] = [
  { id: 'none', label: 'None' },
  { id: 't', label: 'Top' },
  { id: 'b', label: 'Bottom' },
  { id: 'l', label: 'Left' },
  { id: 'r', label: 'Right' },
]
const ALIGN_OPTIONS: { id: typeof state.title.align; label: string }[] = [
  { id: 'l', label: 'Left' },
  { id: 'c', label: 'Center' },
  { id: 'r', label: 'Right' },
]
</script>

<template>
  <div ref="root" class="pg">
    <!-- left: dropdown button + stage -->
    <div class="pg-main">
      <div class="pg-picker">
        <button class="pg-btn" :class="{ open: menuOpen }" @click="menuOpen = !menuOpen">
          <span class="pg-btn-mini" v-html="icons[currentId]" />
          <span class="pg-btn-label">{{ current.name }}</span>
          <svg class="pg-caret" viewBox="0 0 20 20" width="18" height="18">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>

        <transition name="pg-pop">
          <div v-if="menuOpen" class="pg-menu">
            <div v-for="g in GROUPS" :key="g.label" class="pg-group">
              <div class="pg-group-label">{{ g.label }}</div>
              <div class="pg-group-grid">
                <button
                  v-for="c in g.items"
                  :key="c.id"
                  class="pg-icon"
                  :class="{ active: c.id === currentId }"
                  :data-name="c.name"
                  :title="c.name"
                  :aria-label="c.name"
                  @click="selectChart(c.id)"
                >
                  <span class="pg-icon-svg" v-html="icons[c.id]" />
                </button>
              </div>
            </div>
          </div>
        </transition>
      </div>

      <div class="pg-stage">
        <div class="pg-stage-inner" v-html="stageSvg" />
      </div>
    </div>

    <!-- right: formatting accordion -->
    <aside class="pg-panel">
      <!-- Data -->
      <section class="pg-acc" :class="{ open: openSection === 'data' }">
        <button class="pg-acc-head" @click="toggle('data')">
          <span>Data</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'data'" class="pg-acc-body">
          <div class="pg-tabs">
            <button class="pg-tab" :class="{ active: dataTab === 'table' }" @click="dataTab = 'table'">Table</button>
            <button class="pg-tab" :class="{ active: dataTab === 'json' }" @click="openJsonTab">JSON</button>
          </div>

          <template v-if="dataTab === 'table'">
            <div class="pg-field">
              <label>Categories</label>
              <input class="pg-input" type="text" v-model="categoriesText" placeholder="Q1, Q2, Q3, Q4" />
            </div>

            <div v-for="(row, i) in rows" :key="i" class="pg-series-row">
              <input class="pg-input pg-series-name" type="text" v-model="row.name" placeholder="Series name" />
              <input class="pg-color" type="color" v-model="row.color" :title="row.color ? 'Series color' : 'Use palette color'" />
              <input class="pg-input pg-series-values" type="text" v-model="row.valuesText" placeholder="values, comma separated" />
              <button class="pg-mini-btn" :disabled="rows.length <= 1" title="Remove series" @click="removeSeries(i)">×</button>
            </div>
            <button class="pg-add-btn" :disabled="rows.length >= 4" @click="addSeries">+ Add series</button>
            <p v-if="isPie" class="pg-hint">Pie / doughnut charts plot only the first series.</p>
          </template>

          <template v-else>
            <textarea class="pg-textarea" v-model="jsonText" spellcheck="false" rows="12"></textarea>
            <div class="pg-json-actions">
              <button class="pg-add-btn" @click="applyJson">Apply JSON</button>
              <span v-if="jsonError" class="pg-error">{{ jsonError }}</span>
            </div>
            <p class="pg-hint">Shape: <code>{ "categories": string[], "series": [{ "name": string, "values": number[] }] }</code></p>
          </template>
        </div>
      </section>

      <!-- Title -->
      <section class="pg-acc" :class="{ open: openSection === 'title' }">
        <button class="pg-acc-head" @click="toggle('title')">
          <span>Title</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'title'" class="pg-acc-body">
          <label class="pg-check">
            <input type="checkbox" v-model="state.title.show" />
            <span>Show title</span>
          </label>

          <template v-if="state.title.show">
            <div class="pg-field">
              <label>Text</label>
              <input class="pg-input" type="text" v-model="state.title.text" placeholder="Chart title" />
            </div>
            <div class="pg-field">
              <label>Alignment</label>
              <div class="pg-seg">
                <button v-for="o in ALIGN_OPTIONS" :key="o.id" class="pg-seg-btn" :class="{ active: state.title.align === o.id }" @click="state.title.align = o.id">{{ o.label }}</button>
              </div>
            </div>
            <label class="pg-check">
              <input type="checkbox" v-model="state.title.overlay" />
              <span>Overlay on plot</span>
            </label>
            <div class="pg-row2">
              <div class="pg-field">
                <label>Font size</label>
                <input class="pg-input" type="number" min="6" max="40" v-model.number="state.title.fontSize" />
              </div>
              <div class="pg-field">
                <label>Color</label>
                <input class="pg-color pg-color-wide" type="color" v-model="state.title.color" />
              </div>
            </div>
            <label class="pg-check">
              <input type="checkbox" v-model="state.title.bold" />
              <span>Bold</span>
            </label>
          </template>
        </div>
      </section>

      <!-- Legend -->
      <section class="pg-acc" :class="{ open: openSection === 'legend' }">
        <button class="pg-acc-head" @click="toggle('legend')">
          <span>Legend</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'legend'" class="pg-acc-body">
          <div class="pg-field">
            <label>Position</label>
            <div class="pg-seg">
              <button v-for="o in LEGEND_OPTIONS" :key="o.id" class="pg-seg-btn" :class="{ active: state.legend.position === o.id }" @click="state.legend.position = o.id">{{ o.label }}</button>
            </div>
          </div>
          <template v-if="state.legend.position !== 'none'">
            <label class="pg-check">
              <input type="checkbox" v-model="state.legend.overlay" />
              <span>Overlay on plot</span>
            </label>
            <div class="pg-field">
              <label>Font size</label>
              <input class="pg-input" type="number" min="6" max="24" v-model.number="state.legend.fontSize" />
            </div>
          </template>
        </div>
      </section>

      <!-- Data labels -->
      <section class="pg-acc" :class="{ open: openSection === 'dataLabels' }">
        <button class="pg-acc-head" @click="toggle('dataLabels')">
          <span>Data labels</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'dataLabels'" class="pg-acc-body">
          <div class="pg-check-grid">
            <label class="pg-check"><input type="checkbox" v-model="state.dataLabels.showValue" /><span>Value</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.dataLabels.showCategoryName" /><span>Category name</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.dataLabels.showSeriesName" /><span>Series name</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.dataLabels.showPercent" /><span>Percentage</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.dataLabels.showLegendKey" /><span>Legend key</span></label>
          </div>
          <div class="pg-field">
            <label>Label position</label>
            <select class="pg-select" v-model="state.dataLabels.position">
              <option v-for="o in DLBL_POSITIONS" :key="o.id" :value="o.id">{{ o.label }}</option>
            </select>
          </div>
          <div class="pg-field">
            <label>Number format</label>
            <select class="pg-select" v-model="state.dataLabels.numFmt">
              <option v-for="o in NUM_FORMATS" :key="o.id" :value="o.id">{{ o.label }}</option>
            </select>
          </div>
          <div class="pg-field">
            <label>Separator</label>
            <input class="pg-input" type="text" v-model="state.dataLabels.separator" placeholder=", " />
          </div>
        </div>
      </section>

      <!-- Series options (chart-type specific) -->
      <section class="pg-acc" :class="{ open: openSection === 'series' }">
        <button class="pg-acc-head" @click="toggle('series')">
          <span>Series</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'series'" class="pg-acc-body">
          <template v-if="current.family === 'bar'">
            <div class="pg-field">
              <label>Gap width <i class="pg-val">{{ state.seriesOptions.gapWidth }}%</i></label>
              <input class="pg-range" type="range" min="0" max="500" step="10" v-model.number="state.seriesOptions.gapWidth" />
            </div>
            <div class="pg-field">
              <label>Series overlap <i class="pg-val">{{ state.seriesOptions.overlap }}%</i></label>
              <input class="pg-range" type="range" min="-100" max="100" step="5" v-model.number="state.seriesOptions.overlap" />
            </div>
          </template>
          <template v-else-if="current.family === 'line' || current.family === 'area'">
            <label class="pg-check">
              <input type="checkbox" v-model="state.seriesOptions.smooth" />
              <span>Smooth lines</span>
            </label>
          </template>
          <template v-else-if="current.family === 'scatter'">
            <div class="pg-field">
              <label>Marker size <i class="pg-val">{{ state.seriesOptions.markerSize }}px</i></label>
              <input class="pg-range" type="range" min="2" max="20" step="1" v-model.number="state.seriesOptions.markerSize" />
            </div>
          </template>
          <template v-else-if="current.family === 'pie' || current.family === 'doughnut'">
            <div v-if="current.family === 'doughnut'" class="pg-field">
              <label>Hole size <i class="pg-val">{{ state.seriesOptions.holeSize }}%</i></label>
              <input class="pg-range" type="range" min="10" max="90" step="1" v-model.number="state.seriesOptions.holeSize" />
            </div>
            <div class="pg-field">
              <label>First slice angle <i class="pg-val">{{ state.seriesOptions.firstSliceAngle }}°</i></label>
              <input class="pg-range" type="range" min="0" max="360" step="5" v-model.number="state.seriesOptions.firstSliceAngle" />
            </div>
            <label class="pg-check">
              <input type="checkbox" v-model="state.seriesOptions.varyColors" />
              <span>Vary colors by point</span>
            </label>
          </template>
          <p v-else class="pg-hint">No additional series options for radar charts.</p>
        </div>
      </section>

      <!-- Axes -->
      <section v-if="hasAxisB" class="pg-acc" :class="{ open: openSection === 'axes' }">
        <button class="pg-acc-head" @click="toggle('axes')">
          <span>Axes</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'axes'" class="pg-acc-body">
          <template v-if="hasAxisA">
            <div class="pg-subhead">{{ axisALabel }}</div>
            <label class="pg-check"><input type="checkbox" v-model="state.axisA.visible" /><span>Show axis</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.axisA.majorGridlines" /><span>Major gridlines</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.axisA.minorGridlines" /><span>Minor gridlines</span></label>
            <label class="pg-check"><input type="checkbox" v-model="state.axisA.reverse" /><span>Values in reverse order</span></label>
            <div class="pg-row2">
              <div class="pg-field">
                <label>Major ticks</label>
                <select class="pg-select" v-model="state.axisA.majorTick">
                  <option v-for="o in TICK_MARKS" :key="o.id" :value="o.id">{{ o.label }}</option>
                </select>
              </div>
              <div class="pg-field">
                <label>Minor ticks</label>
                <select class="pg-select" v-model="state.axisA.minorTick">
                  <option v-for="o in TICK_MARKS" :key="o.id" :value="o.id">{{ o.label }}</option>
                </select>
              </div>
            </div>
            <div class="pg-field">
              <label>Label position</label>
              <select class="pg-select" v-model="state.axisA.labelPos">
                <option v-for="o in LABEL_POSITIONS" :key="o.id" :value="o.id">{{ o.label }}</option>
              </select>
            </div>
            <template v-if="axisAIsValue">
              <div class="pg-row2">
                <div class="pg-field"><label>Min</label><input class="pg-input" type="number" v-model="axisAMin" placeholder="auto" /></div>
                <div class="pg-field"><label>Max</label><input class="pg-input" type="number" v-model="axisAMax" placeholder="auto" /></div>
              </div>
              <div class="pg-row2">
                <div class="pg-field"><label>Major unit</label><input class="pg-input" type="number" v-model="axisAMajorUnit" placeholder="auto" /></div>
                <div class="pg-field"><label>Minor unit</label><input class="pg-input" type="number" v-model="axisAMinorUnit" placeholder="auto" /></div>
              </div>
              <label class="pg-check"><input type="checkbox" v-model="state.axisA.logScale" /><span>Logarithmic scale</span></label>
              <div class="pg-field">
                <label>Number format</label>
                <select class="pg-select" v-model="state.axisA.numFmt">
                  <option v-for="o in NUM_FORMATS" :key="o.id" :value="o.id">{{ o.label }}</option>
                </select>
              </div>
            </template>
            <hr class="pg-hr" />
          </template>

          <div class="pg-subhead">{{ axisBLabel }}</div>
          <label class="pg-check"><input type="checkbox" v-model="state.axisB.visible" /><span>Show axis</span></label>
          <label class="pg-check"><input type="checkbox" v-model="state.axisB.majorGridlines" /><span>Major gridlines</span></label>
          <label class="pg-check"><input type="checkbox" v-model="state.axisB.minorGridlines" /><span>Minor gridlines</span></label>
          <label class="pg-check"><input type="checkbox" v-model="state.axisB.reverse" /><span>Values in reverse order</span></label>
          <div class="pg-row2">
            <div class="pg-field">
              <label>Major ticks</label>
              <select class="pg-select" v-model="state.axisB.majorTick">
                <option v-for="o in TICK_MARKS" :key="o.id" :value="o.id">{{ o.label }}</option>
              </select>
            </div>
            <div class="pg-field">
              <label>Minor ticks</label>
              <select class="pg-select" v-model="state.axisB.minorTick">
                <option v-for="o in TICK_MARKS" :key="o.id" :value="o.id">{{ o.label }}</option>
              </select>
            </div>
          </div>
          <div class="pg-field">
            <label>Label position</label>
            <select class="pg-select" v-model="state.axisB.labelPos">
              <option v-for="o in LABEL_POSITIONS" :key="o.id" :value="o.id">{{ o.label }}</option>
            </select>
          </div>
          <div class="pg-row2">
            <div class="pg-field"><label>Min</label><input class="pg-input" type="number" v-model="axisBMin" placeholder="auto" /></div>
            <div class="pg-field"><label>Max</label><input class="pg-input" type="number" v-model="axisBMax" placeholder="auto" /></div>
          </div>
          <div class="pg-row2">
            <div class="pg-field"><label>Major unit</label><input class="pg-input" type="number" v-model="axisBMajorUnit" placeholder="auto" /></div>
            <div class="pg-field"><label>Minor unit</label><input class="pg-input" type="number" v-model="axisBMinorUnit" placeholder="auto" /></div>
          </div>
          <label class="pg-check"><input type="checkbox" v-model="state.axisB.logScale" /><span>Logarithmic scale</span></label>
          <div class="pg-field">
            <label>Number format</label>
            <select class="pg-select" v-model="state.axisB.numFmt">
              <option v-for="o in NUM_FORMATS" :key="o.id" :value="o.id">{{ o.label }}</option>
            </select>
          </div>
        </div>
      </section>

      <!-- Chart style -->
      <section class="pg-acc" :class="{ open: openSection === 'style' }">
        <button class="pg-acc-head" @click="toggle('style')">
          <span>Chart style</span>
          <svg class="pg-acc-caret" viewBox="0 0 20 20" width="16" height="16">
            <path d="M5 7l5 6 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </button>
        <div v-show="openSection === 'style'" class="pg-acc-body">
          <div class="pg-subhead">Color scheme</div>
          <button
            v-for="p in PALETTES"
            :key="p.id"
            class="pg-palette-row"
            :class="{ active: state.style.paletteId === p.id }"
            @click="state.style.paletteId = p.id"
          >
            <span class="pg-swatches">
              <i v-for="c in p.colors" :key="c" :style="{ background: c }" />
            </span>
            <span class="pg-palette-name">{{ p.name }}</span>
          </button>

          <hr class="pg-hr" />
          <div class="pg-row2">
            <div class="pg-field">
              <label>Chart background</label>
              <input class="pg-color pg-color-wide" type="color" v-model="state.style.chartFill" />
            </div>
            <div class="pg-field">
              <label class="pg-check"><input type="checkbox" v-model="state.style.plotFillEnabled" /><span>Plot area fill</span></label>
              <input v-if="state.style.plotFillEnabled" class="pg-color pg-color-wide" type="color" v-model="state.style.plotFill" />
            </div>
          </div>

          <label class="pg-check"><input type="checkbox" v-model="state.style.borderEnabled" /><span>Chart border</span></label>
          <template v-if="state.style.borderEnabled">
            <div class="pg-row2">
              <div class="pg-field"><label>Color</label><input class="pg-color pg-color-wide" type="color" v-model="state.style.borderColor" /></div>
              <div class="pg-field">
                <label>Width <i class="pg-val">{{ state.style.borderWidth }}pt</i></label>
                <input class="pg-range" type="range" min="0.5" max="6" step="0.5" v-model.number="state.style.borderWidth" />
              </div>
            </div>
          </template>

          <label class="pg-check"><input type="checkbox" v-model="state.style.roundedCorners" /><span>Rounded corners</span></label>
          <div v-if="state.style.roundedCorners" class="pg-field">
            <label>Corner radius <i class="pg-val">{{ state.style.cornerRadius }}px</i></label>
            <input class="pg-range" type="range" min="0" max="40" step="1" v-model.number="state.style.cornerRadius" />
          </div>
        </div>
      </section>
    </aside>
  </div>
</template>

<style scoped>
.pg {
  display: grid;
  grid-template-columns: 1fr 320px;
  gap: 22px;
  margin: 28px 0;
  font-size: 14px;
  color: var(--vp-c-text-1);
}
@media (max-width: 780px) {
  .pg {
    grid-template-columns: 1fr;
  }
}

.pg-main {
  display: flex;
  flex-direction: column;
  gap: 18px;
  min-width: 0;
}

/* ── dropdown button ─────────────────────────────────────────────────── */
.pg-picker {
  position: relative;
  z-index: 5;
}
.pg-btn {
  display: flex;
  align-items: center;
  gap: 12px;
  width: 100%;
  padding: 12px 16px;
  border-radius: var(--pg-radius-sm);
  border: 1px solid var(--pg-panel-border);
  background: var(--pg-panel-bg);
  cursor: pointer;
  transition: border-color 0.12s ease;
}
.pg-btn:hover,
.pg-btn.open {
  border-color: var(--pg-accent);
}
.pg-btn-mini,
.pg-btn-mini :deep(svg) {
  width: 40px;
  height: 32px;
  flex: none;
  display: block;
}
.pg-btn-label {
  font-weight: 600;
  flex: 1;
  text-align: left;
}
.pg-caret {
  color: var(--pg-accent);
  transition: transform 0.15s ease;
}
.pg-btn.open .pg-caret {
  transform: rotate(180deg);
}

.pg-menu {
  position: absolute;
  top: calc(100% + 8px);
  left: 0;
  right: 0;
  padding: 10px;
  background: var(--pg-panel-bg);
  border: 1px solid var(--pg-panel-border);
  border-radius: var(--pg-radius);
  display: grid;
  gap: 10px;
  max-height: min(64vh, 520px);
  overflow-y: auto;
}
.pg-group-label {
  font-size: 11px;
  font-weight: 700;
  letter-spacing: 0.07em;
  text-transform: uppercase;
  color: var(--vp-c-text-3);
  padding: 2px 4px 6px;
}
.pg-group-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(64px, 1fr));
  gap: 6px;
}
.pg-icon {
  position: relative;
  display: grid;
  place-items: center;
  aspect-ratio: 4 / 3;
  padding: 6px;
  border: 1px solid var(--pg-panel-border);
  border-radius: 10px;
  background: var(--pg-accent-weak);
  cursor: pointer;
  transition: border-color 0.1s ease, transform 0.1s ease;
}
.pg-icon:hover {
  border-color: var(--pg-accent);
}
.pg-icon.active {
  border-color: var(--pg-accent);
  background: #f9d6e8;
}
.pg-icon-svg,
.pg-icon-svg :deep(svg) {
  width: 100%;
  height: 100%;
  display: block;
}
.pg-icon::after {
  content: attr(data-name);
  position: absolute;
  top: calc(100% + 6px);
  left: 50%;
  transform: translateX(-50%) translateY(-3px);
  padding: 3px 8px;
  border-radius: 7px;
  background: var(--vp-c-text-1);
  color: #fff;
  font-size: 11px;
  font-weight: 600;
  white-space: nowrap;
  opacity: 0;
  pointer-events: none;
  transition: opacity 0.12s ease, transform 0.12s ease;
  z-index: 20;
}
.pg-icon:hover::after {
  opacity: 1;
  transform: translateX(-50%) translateY(0);
}
.pg-icon:hover {
  z-index: 5;
}

.pg-pop-enter-active,
.pg-pop-leave-active {
  transition: opacity 0.14s ease, transform 0.14s ease;
}
.pg-pop-enter-from,
.pg-pop-leave-to {
  opacity: 0;
  transform: translateY(-6px);
}

/* ── stage ───────────────────────────────────────────────────────────── */
.pg-stage {
  border-radius: var(--pg-radius);
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  padding: 20px;
  display: grid;
  place-items: center;
  min-height: 360px;
}
.pg-stage-inner {
  width: 100%;
}
.pg-stage-inner :deep(svg) {
  width: 100%;
  height: auto;
  max-height: 420px;
}

/* ── right panel: accordion ──────────────────────────────────────────── */
.pg-panel {
  align-self: start;
  position: sticky;
  top: 90px;
  display: flex;
  flex-direction: column;
  gap: 10px;
  padding: 10px;
  max-height: calc(100vh - 110px);
  overflow-y: auto;
  border-radius: var(--pg-radius);
  border: 1px solid var(--pg-panel-border);
  background: var(--pg-panel-bg);
}

.pg-acc {
  border-radius: var(--pg-radius-sm);
  overflow: hidden;
  flex: none;
}
.pg-acc-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  width: 100%;
  padding: 10px 12px;
  border: none;
  background: var(--pg-accent-weak);
  color: var(--vp-c-text-1);
  font-weight: 700;
  font-size: 13px;
  cursor: pointer;
  border-radius: var(--pg-radius-sm);
}
.pg-acc.open .pg-acc-head {
  border-radius: var(--pg-radius-sm) var(--pg-radius-sm) 0 0;
}
.pg-acc-caret {
  color: var(--pg-accent);
  transition: transform 0.15s ease;
}
.pg-acc.open .pg-acc-caret {
  transform: rotate(180deg);
}
.pg-acc-body {
  display: flex;
  flex-direction: column;
  gap: 12px;
  padding: 12px;
  border: 1px solid var(--pg-panel-border);
  border-top: none;
  border-radius: 0 0 var(--pg-radius-sm) var(--pg-radius-sm);
}

.pg-subhead {
  font-size: 11px;
  font-weight: 700;
  letter-spacing: 0.05em;
  text-transform: uppercase;
  color: var(--pg-accent);
}
.pg-hr {
  border: none;
  border-top: 1px solid var(--pg-panel-border);
  margin: 2px 0;
  width: 100%;
}

.pg-field {
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.pg-field > label {
  font-weight: 600;
  font-size: 12px;
  color: var(--vp-c-text-2);
  display: flex;
  justify-content: space-between;
}
.pg-row2 {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 10px;
}
.pg-check {
  display: flex;
  align-items: center;
  gap: 8px;
  font-weight: 600;
  font-size: 13px;
  cursor: pointer;
}
.pg-check input {
  accent-color: var(--pg-accent);
}
.pg-check-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px 10px;
}

.pg-input,
.pg-select {
  width: 100%;
  padding: 7px 9px;
  border-radius: 9px;
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  color: inherit;
  font: inherit;
  font-size: 12px;
  box-sizing: border-box;
}
.pg-input:focus,
.pg-select:focus {
  outline: 2px solid var(--pg-accent-weak);
  border-color: var(--pg-accent);
}

.pg-color {
  width: 30px;
  height: 30px;
  padding: 2px;
  border-radius: 8px;
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  cursor: pointer;
}
.pg-color-wide {
  width: 100%;
}

.pg-textarea {
  width: 100%;
  box-sizing: border-box;
  padding: 9px 10px;
  border-radius: 9px;
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  color: inherit;
  font: 11.5px/1.5 ui-monospace, 'SF Mono', Menlo, monospace;
  resize: vertical;
}
.pg-textarea:focus {
  outline: 2px solid var(--pg-accent-weak);
  border-color: var(--pg-accent);
}
.pg-json-actions {
  display: flex;
  align-items: center;
  gap: 10px;
  flex-wrap: wrap;
}
.pg-error {
  font-size: 11.5px;
  font-weight: 600;
  color: #c0392b;
}

.pg-tabs {
  display: flex;
  gap: 4px;
  padding: 3px;
  border-radius: 999px;
  background: var(--pg-track);
  width: fit-content;
}
.pg-tab {
  padding: 5px 14px;
  border-radius: 999px;
  border: none;
  background: transparent;
  color: var(--vp-c-text-2);
  font-size: 12px;
  font-weight: 700;
  cursor: pointer;
}
.pg-tab.active {
  background: #fff;
  color: var(--pg-accent);
}

.pg-range {
  -webkit-appearance: none;
  appearance: none;
  width: 100%;
  height: 6px;
  border-radius: 999px;
  background: var(--pg-track);
  outline: none;
}
.pg-range::-webkit-slider-thumb {
  -webkit-appearance: none;
  appearance: none;
  width: 16px;
  height: 16px;
  border-radius: 50%;
  background: var(--pg-accent);
  border: 3px solid #fff;
  cursor: pointer;
}
.pg-range::-moz-range-thumb {
  width: 14px;
  height: 14px;
  border-radius: 50%;
  background: var(--pg-accent);
  border: 3px solid #fff;
  cursor: pointer;
}
.pg-val {
  font-style: normal;
  font-variant-numeric: tabular-nums;
  color: var(--pg-accent);
}

.pg-series-row {
  display: grid;
  grid-template-columns: 62px 30px 1fr 22px;
  gap: 6px;
  align-items: center;
}
.pg-mini-btn {
  width: 22px;
  height: 28px;
  border-radius: 7px;
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  color: var(--vp-c-text-2);
  cursor: pointer;
  line-height: 1;
}
.pg-mini-btn:disabled {
  opacity: 0.35;
  cursor: default;
}
.pg-add-btn {
  align-self: flex-start;
  padding: 6px 12px;
  border-radius: 999px;
  border: 1px solid var(--pg-panel-border);
  background: var(--pg-accent-weak);
  color: var(--pg-accent);
  font-weight: 600;
  font-size: 12px;
  cursor: pointer;
}
.pg-add-btn:disabled {
  opacity: 0.5;
  cursor: default;
}
.pg-hint {
  margin: 0;
  font-size: 11.5px;
  color: var(--vp-c-text-3);
}
.pg-hint code {
  font-size: 10.5px;
}

.pg-seg {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}
.pg-seg-btn {
  padding: 6px 11px;
  border-radius: 999px;
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  color: var(--vp-c-text-2);
  font-size: 12px;
  font-weight: 600;
  cursor: pointer;
  transition: border-color 0.1s ease, color 0.1s ease, background 0.1s ease;
}
.pg-seg-btn.active {
  border-color: var(--pg-accent);
  background: var(--pg-accent-weak);
  color: var(--pg-accent);
}

.pg-palette-row {
  display: flex;
  align-items: center;
  gap: 10px;
  width: 100%;
  padding: 8px 10px;
  border-radius: 10px;
  border: 1px solid transparent;
  background: transparent;
  cursor: pointer;
  transition: border-color 0.1s ease, background 0.1s ease;
}
.pg-palette-row:hover {
  background: var(--pg-accent-weak);
}
.pg-palette-row.active {
  border-color: var(--pg-accent);
  background: var(--pg-accent-weak);
}
.pg-swatches {
  display: flex;
  flex: none;
}
.pg-swatches i {
  width: 14px;
  height: 14px;
  margin-left: -4px;
  border-radius: 50%;
  border: 1.5px solid #fff;
  box-shadow: 0 0 0 1px var(--pg-panel-border);
}
.pg-swatches i:first-child {
  margin-left: 0;
}
.pg-palette-name {
  font-size: 12.5px;
  font-weight: 600;
}
</style>
