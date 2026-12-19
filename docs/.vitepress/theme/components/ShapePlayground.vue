<script setup lang="ts">
import { computed, reactive, ref, onMounted, onBeforeUnmount } from 'vue'
import { renderShapeSVG, type ShapeSpec } from '@office-graphics/shapes'
import { GROUPS, ALL_SHAPES, type ShapeDef } from '../shapes.catalog'

/* ── state ────────────────────────────────────────────────────────────── */
const currentId = ref(ALL_SHAPES[0].id)
const menuOpen = ref(false)
const values = reactive<Record<string, any>>({})

const current = computed<ShapeDef>(() => ALL_SHAPES.find((s) => s.id === currentId.value)!)

function resetValues(def: ShapeDef) {
  for (const k of Object.keys(values)) delete values[k]
  for (const p of def.params) values[p.key] = p.default
}
resetValues(current.value)

function selectShape(id: string) {
  currentId.value = id
  resetValues(current.value)
  menuOpen.value = false
}

/* gallery: every shape at its defaults, filterable; a click opens it above */
const query = ref('')
const galleryGroups = computed(() => {
  const q = query.value.trim().toLowerCase()
  return GROUPS.map((g) => ({
    label: g.label,
    items: q ? g.items.filter((s) => s.name.toLowerCase().includes(q) || s.id.toLowerCase().includes(q)) : g.items,
  })).filter((g) => g.items.length)
})
const galleryCount = computed(() => galleryGroups.value.reduce((n, g) => n + g.items.length, 0))
function openFromGallery(id: string) {
  selectShape(id)
  root.value?.scrollIntoView({ behavior: 'smooth', block: 'start' })
}

/* strip width/height from <svg> so the shape scales to its container via viewBox */
function responsive(svg: string) {
  return svg
    .replace(/(<svg[^>]*?)\s+width="[^"]*"/, '$1')
    .replace(/(<svg[^>]*?)\s+height="[^"]*"/, '$1')
    .replace(/<svg /, '<svg preserveAspectRatio="xMidYMid meet" ')
}

function safeRender(spec: ShapeSpec) {
  try {
    return responsive(renderShapeSVG(spec, { padding: 14 }).svg)
  } catch (e) {
    return `<!-- ${String(e)} -->`
  }
}

const svg = computed(() => safeRender(current.value.build(values)))

/* one preview per shape, built at its default params */
const previews = computed<Record<string, string>>(() => {
  const m: Record<string, string> = {}
  for (const s of ALL_SHAPES) {
    const d: Record<string, any> = {}
    for (const p of s.params) d[p.key] = p.default
    m[s.id] = safeRender(s.build(d))
  }
  return m
})

/* close menu on outside click */
const root = ref<HTMLElement | null>(null)
function onDocClick(e: MouseEvent) {
  if (root.value && !root.value.contains(e.target as Node)) menuOpen.value = false
}
onMounted(() => document.addEventListener('click', onDocClick))
onBeforeUnmount(() => document.removeEventListener('click', onDocClick))
</script>

<template>
  <div ref="root" class="pg">
    <!-- left: dropdown button + stage -->
    <div class="pg-main">
      <div class="pg-picker">
        <button class="pg-btn" :class="{ open: menuOpen }" @click="menuOpen = !menuOpen">
          <span class="pg-btn-mini" v-html="previews[currentId]" />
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
                  v-for="s in g.items"
                  :key="s.id"
                  class="pg-icon"
                  :class="{ active: s.id === currentId }"
                  :data-name="s.name"
                  :title="s.name"
                  :aria-label="s.name"
                  @click="selectShape(s.id)"
                >
                  <span class="pg-icon-svg" v-html="previews[s.id]" />
                </button>
              </div>
            </div>
          </div>
        </transition>
      </div>

      <div class="pg-stage">
        <div class="pg-stage-inner" v-html="svg" />
      </div>
    </div>

    <!-- right: argument panel -->
    <aside class="pg-panel">
      <header class="pg-panel-head">
        <h3>Parameters</h3>
        <span class="pg-badge">{{ current.params.length }} args</span>
      </header>

      <div v-for="p in current.params" :key="p.key" class="pg-field">
        <div class="pg-field-top">
          <label :for="`f-${p.key}`">{{ p.label }}</label>
          <span v-if="p.type === 'range'" class="pg-val">
            {{ Number(values[p.key]).toFixed(p.step < 1 ? 2 : 0) }}<i v-if="p.unit"> {{ p.unit }}</i>
          </span>
        </div>

        <div v-if="p.type === 'range'" class="pg-range-row">
          <input
            :id="`f-${p.key}`"
            class="pg-range"
            type="range"
            :min="p.min"
            :max="p.max"
            :step="p.step"
            v-model.number="values[p.key]"
          />
          <input
            class="pg-number"
            type="number"
            :min="p.min"
            :max="p.max"
            :step="p.step"
            v-model.number="values[p.key]"
          />
        </div>

        <select v-else :id="`f-${p.key}`" class="pg-select" v-model="values[p.key]">
          <option v-for="o in p.options" :key="String(o)" :value="o">{{ o }}</option>
        </select>
      </div>

      <button class="pg-reset" @click="resetValues(current)">Reset</button>
    </aside>
  </div>

  <!-- gallery: all shapes at once -->
  <section class="gal">
    <header class="gal-head">
      <h2 class="gal-title">All shapes <span class="gal-count">{{ galleryCount }}</span></h2>
      <input v-model="query" class="gal-search" type="search" placeholder="Filter by name…" aria-label="Filter shapes" />
    </header>
    <div v-for="g in galleryGroups" :key="g.label" class="gal-group">
      <h3 class="gal-group-label">{{ g.label }} <span>{{ g.items.length }}</span></h3>
      <div class="gal-grid">
        <button
          v-for="s in g.items"
          :key="s.id"
          class="gal-card"
          :class="{ active: s.id === currentId }"
          :title="`${s.name} — open in the playground`"
          @click="openFromGallery(s.id)"
        >
          <span class="gal-svg" v-html="previews[s.id]" />
          <span class="gal-name">{{ s.name }}</span>
          <code class="gal-id">{{ s.id }}</code>
        </button>
      </div>
    </div>
    <p v-if="!galleryCount" class="gal-empty">No shape matches “{{ query }}”.</p>
  </section>
</template>

<style scoped>
.pg {
  display: grid;
  grid-template-columns: 1fr 300px;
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
  width: 30px;
  height: 30px;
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
  grid-template-columns: repeat(5, 1fr);
  gap: 6px;
}
.pg-icon {
  position: relative;
  display: grid;
  place-items: center;
  aspect-ratio: 1;
  padding: 8px;
  border: 1px solid transparent;
  border-radius: 12px;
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
/* hover tooltip with the shape name (below the icon so the scroll box
   doesn't clip it on the first row) */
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
  padding: 26px;
  display: grid;
  place-items: center;
  min-height: 320px;
}
.pg-stage-inner {
  width: 100%;
  max-width: 460px;
}
.pg-stage-inner :deep(svg) {
  width: 100%;
  height: auto;
  max-height: 360px;
}

/* ── argument panel ──────────────────────────────────────────────────── */
.pg-panel {
  align-self: start;
  position: sticky;
  top: 90px;
  display: flex;
  flex-direction: column;
  gap: 16px;
  padding: 20px;
  border-radius: var(--pg-radius);
  border: 1px solid var(--pg-panel-border);
  background: var(--pg-panel-bg);
}
.pg-panel-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
}
.pg-panel-head h3 {
  margin: 0;
  font-size: 15px;
  font-weight: 700;
}
.pg-badge {
  font-size: 11px;
  font-weight: 600;
  color: var(--pg-accent);
  background: var(--pg-accent-weak);
  padding: 3px 9px;
  border-radius: 999px;
}

.pg-field {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.pg-field-top {
  display: flex;
  align-items: baseline;
  justify-content: space-between;
}
.pg-field-top label {
  font-weight: 600;
}
.pg-val {
  font-variant-numeric: tabular-nums;
  color: var(--vp-c-text-2);
  font-size: 12px;
}
.pg-val i {
  font-style: normal;
  opacity: 0.7;
}

.pg-range-row {
  display: grid;
  grid-template-columns: 1fr 64px;
  gap: 10px;
  align-items: center;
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
.pg-number,
.pg-select {
  width: 100%;
  padding: 7px 9px;
  border-radius: 9px;
  border: 1px solid var(--pg-panel-border);
  background: #fff;
  color: inherit;
  font: inherit;
  font-size: 12px;
}
.pg-number:focus,
.pg-select:focus {
  outline: 2px solid var(--pg-accent-weak);
  border-color: var(--pg-accent);
}

.pg-reset {
  margin-top: 4px;
  padding: 9px 14px;
  border-radius: 999px;
  border: 1px solid var(--pg-panel-border);
  background: var(--pg-accent-weak);
  color: var(--pg-accent);
  font-weight: 600;
  cursor: pointer;
  transition: background 0.12s ease;
}
.pg-reset:hover {
  background: #f9d6e8;
}

/* ── gallery ─────────────────────────────────────────────────────────── */
.gal {
  margin: 40px 0 20px;
  font-size: 14px;
}
.gal-head {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  margin-bottom: 8px;
}
.gal-title {
  margin: 0 !important;
  padding: 0 !important;
  border: 0 !important;
  font-size: 20px;
}
.gal-count,
.gal-group-label span {
  font-size: 11px;
  font-weight: 600;
  color: var(--pg-accent);
  background: var(--pg-accent-weak);
  padding: 2px 9px;
  border-radius: 999px;
  vertical-align: middle;
}
.gal-search {
  flex: 0 1 260px;
  min-width: 0;
  padding: 8px 12px;
  border-radius: 999px;
  border: 1px solid var(--pg-panel-border);
  background: var(--pg-panel-bg);
  color: inherit;
  font: inherit;
}
.gal-search:focus {
  outline: 2px solid var(--pg-accent-weak);
  border-color: var(--pg-accent);
}
.gal-group-label {
  margin: 22px 0 10px !important;
  font-size: 12px !important;
  font-weight: 700;
  letter-spacing: 0.07em;
  text-transform: uppercase;
  color: var(--vp-c-text-2);
}
.gal-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(118px, 1fr));
  gap: 10px;
}
.gal-card {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  padding: 10px 8px 9px;
  border: 1px solid var(--pg-panel-border);
  border-radius: 12px;
  background: #fff;
  cursor: pointer;
  min-width: 0;
  transition: border-color 0.1s ease, transform 0.1s ease;
}
.gal-card:hover {
  border-color: var(--pg-accent);
  transform: translateY(-1px);
}
.gal-card.active {
  border-color: var(--pg-accent);
  background: var(--pg-accent-weak);
}
.gal-svg,
.gal-svg :deep(svg) {
  width: 100%;
  height: 78px;
  display: block;
}
.gal-name {
  font-size: 12px;
  font-weight: 600;
  line-height: 1.25;
  text-align: center;
  color: var(--vp-c-text-1);
}
.gal-id {
  max-width: 100%;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 10px !important;
  color: var(--vp-c-text-3);
  background: none !important;
  padding: 0 !important;
}
.gal-empty {
  color: var(--vp-c-text-2);
}
</style>
