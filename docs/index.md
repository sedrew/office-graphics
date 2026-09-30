---
title: Shape playground
pageClass: playground-page
aside: false
---

# Shape playground

All **179 preset shapes** the engine implements (of the ~187 in the full MS
Office set), grouped in the dropdown — the list holds icons only, hover one to
see its name. Every shape is drawn as an SVG from `shapes`
(`ShapeSpec → core/shape → PathCmd[] → SVG`). The panel on the right exposes
that shape's arguments as sliders and number inputs; different shapes have a
different number of them.

<ShapePlayground />

The gallery above renders every preset at once at its default parameters —
filter by name, click a card to load it into the playground.

Fill and stroke are fixed to pastel pink — only the geometric preset
parameters (`w`, `h`, `adj` fractions, corner profile, …) are editable. The
full shape map lives in
[`docs/.vitepress/theme/shapes.catalog.ts`](https://github.com/sedrew/office-graphics/blob/main/docs/.vitepress/theme/shapes.catalog.ts).
