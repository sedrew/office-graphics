# Нереализованная функциональность (GAPS)

Составлено 2026-12-18 по `CLAUDE.md`, `SPEC-COVERAGE.md`, `SVG-COVERAGE.md`,
TODO в коде и сверке с типами / рендером (`charts/src/spec.ts`,
`paint/marks/*`, `shapes/src`, `core/src`). Поле, которое есть в спеке, но
нигде не читается, считается нереализованным.

Сложность: **S** — часы, локально в одном модуле; **M** — день, несколько
модулей + тесты; **L** — несколько дней, нужны замеры PowerPoint;
**XL** — отдельная подсистема.

Приоритет: **P1** — начато в текущей ветке и не доведено; **P2** — частое в
реальных файлах Office, дёшево; **P3** — ценно для паритета, но дорого;
**P4** — редкое / вне ECMA-376.

## 1. Диаграммы — 3D (начато в `feat/charts-3d`)

| # | Что отсутствует | Где | Сложн. | Приор. |
|---|---|---|---|---|
| 1.1 ✅ | Горизонтальные объёмные полосы (`bar3DChart` `barDir="bar"`) — рисуются плоскими | `paint/marks/bar3d.ts`, `cube3d.ts` | M | P1 |
| 1.2 ✅ | Формы столбцов `shape` = `cylinder` `cone` `coneToMax` `pyramid` `pyramidToMax` (уровень группы и `ser/shape`) — рисуются параллелепипедами | `bar3d.ts`, `cube3d.ts`, `spec.ts` (`Series.shape`) | M–L | P1 |
| 1.3 ✅ | `area3DChart` (`standard` / `stacked` / `percentStacked`) — эталоны сняты, рендера нет | новый mark, `spec.ts` | L | P1 |
| 1.4 ✅ | `line3DChart` — лента в глубину | новый mark | L | P1 |
| 1.5 ✅ | `grouping="standard"` у `bar3D` — уже реализован (ряды в глубину); запись в спеке устарела | `bar3d.ts` | — | — |
| 1.6 | Перспектива `pie3DChart` (по умолчанию 30 → 76–95 %), затенение верха по наклону, подписи круговой 3D (bestFit) | `core/geometry/pie3d.ts`, `pie3d.ts` | L | P1 |
| 1.7 | Перспектива декартовых 3D — правило положения камеры приближённое (≈4 pt) | `core/geometry/view3d.ts` | L | P3 |
| 1.8 🟡 | Раскладка 3D: резерв под ось рядов ✅ (ширина имени + 1,5 pt вместо свеса подписи); внутренняя рамка теперь совпадает с PowerPoint во всех 14 типах survey. Открыто: правило вписывания глубокого куба (с осью рядов PowerPoint масштабирует куб крупнее, чем «97,3 % рамки» — standard 82,7 %, цилиндры 84,3 %), деления на передней кромке пола | `core/geometry/view3d.ts` | L | P1 |
| 1.9 ✅ | `floor` / `sideWall` / `backWall`: `spPr` (заливка, линия), `thickness`, `pictureOptions` | `spec.ts`, `cube3d.ts` | M | P1 |
| 1.10 | `view3D/hPercent` (высота 3D-области, автомасштаб) | `view3d.ts` | M | P2 |
| 1.11 ✅ | `gapDepth` у `line3D` / `area3D` | зависит от 1.3–1.4 | S | P1 |
| 1.12 | `serAx` у линий / областей / поверхности; `serAx/tickLblSkip`, `tickMarkSkip` | `resolve-axes.ts`, `cube3d.ts` | M | P2 |
| 1.13 | Поверхность: автошаг полос как у PowerPoint, свет, пустые значки легенды у каркаса (74 % / 35 %) | `paint/marks/surface.ts` | M | P2 |
| 1.14 | `bubble3D`, `showNegBubbles` (группа и `dPt`) | `line.ts` (scatter/bubble) | M | P3 |
| 1.15 | `sp3d` / `scene3d` в `c:spPr` рядов (рельеф столбцов и секторов) | — | XL | P4 |

## 2. Диаграммы — линии и элементы группы

| # | Что отсутствует | Где | Сложн. | Приор. |
|---|---|---|---|---|
| 2.1 ✅ | `lineChart/hiLowLines`, `lineChart/upDownBars` — есть только у `stockChart` | `spec.ts` (`LinePlot`), `paint/marks/line.ts` (переиспользовать stock) | S–M | P2 |
| 2.2 ✅ | `dropLines` (`lineChart`, `areaChart`, `stockChart`, 3D) | `spec.ts`, `line.ts`, `area` | S | P2 |
| 2.3 ✅ | `barChart/serLines` — линии рядов между накопленными столбцами | `spec.ts`, `bar.ts` | S–M | P2 |
| 2.4 | `stockChart` с объёмом (вторая ось), маркер закрытия `dot` | `line.ts` / stock | M | P3 |
| 2.5 | Узор (`pattFill`) на линиях диаграмм | `surface/paint-svg.ts` | S–M | P3 |

## 3. Диаграммы — оформление частей

| # | Что отсутствует | Где | Сложн. | Приор. |
|---|---|---|---|---|
| 3.1 ✅ | `title/spPr` — заливка и рамка заголовка диаграммы | `spec.ts` (`Title`), `paint/chart.ts` | S | P2 |
| 3.2 ✅ | `legend/spPr` — заливка и рамка легенды | `spec.ts` (`Legend`), `parts/legend.ts` | S | P2 |
| 3.3 | Заголовок оси: `title/layout`, `title/spPr`, собственный `bodyPr/@rot` (сейчас всегда ±90°) | `parts/axis.ts` | S–M | P2 |
| 3.4 | Поворот заголовка диаграммы (`bodyPr/@rot`) | `paint/chart.ts` | S | P2 |
| 3.5 | `bodyPr/@vert` (`wordArtVert` — «столбиком», частый у вертикальной оси), `@anchor`, `@wrap`, `l/t/r/bIns`, `spAutoFit` | текст, подписи | M | P3 |
| 3.6 ✅ | `manualLayout/wMode`, `hMode` = `edge` (w/h как правая/нижняя граница) | `resolve.ts` / layout | S | P2 |
| 3.7 | `dispUnitsLbl`: `layout`, `spPr` | `parts/axis.ts` | S | P3 |
| 3.8 | `trendlineLbl`: `layout`, `tx`, `spPr` | `parts/trend-draw.ts` | S | P3 |
| 3.9 | Эффекты (`effectLst`) в `spPr` элементов диаграммы (ряды, область, подписи, легенда) и `effectRef` из `c:style` | `surface/paint-svg.ts` + `shapes/effect-svg` логика | M–L | P3 |
| 3.10 | Эффекты рисунка (`a:blip`) в заливках диаграмм | `paint-svg.ts` | S–M | P3 |
| 3.11 | `c:style`: градиенты стилей 17–32, 41–48 приближены (без глянца) | `chart-style.ts` | M | P3 |
| 3.12 | `c14:style` (101–148) — правила, отличные от ECMA | `chart-style.ts` | M | P3 |

## 4. Диаграммы — данные, числа, подписи

| # | Что отсутствует | Где | Сложн. | Приор. |
|---|---|---|---|---|
| 4.1 ✅ | `numFmt/@sourceLinked="1"` + `numCache/formatCode`, `pt/@formatCode` | `spec.ts`, `numfmt.ts`, подписи / оси | S–M | P2 |
| 4.2 | `chartSpace/date1904` | `numfmt.ts`, ось дат | S | P2 |
| 4.3 | `dateAx/minorUnit` + `minorTimeUnit`; `catAx/auto`, `dateAx/auto` | `resolve-axes.ts`, `core/geometry/time.ts` | M | P3 |
| 4.4 | `dPt/marker`, `dPt/invertIfNegative`, `c14:invertSolidFillFmt` | `markers.ts`, `bar.ts` | S–M | P2 |
| 4.5 | `showDLblsOverMax`; `dLblPos` у пузырьков / областей / радара / поверхности | `parts/data-labels.ts` | S–M | P3 |
| 4.6 | `c15:datalabelsRange`, `showDataLabelsRange`, `dlblFieldTable` (`CELLREF`) | label-content | M | P3 |
| 4.7 | `splitType` отсутствует у `ofPie` → по MS-OI: последние ⌈N/3⌉ точек; у нас «последние 3» по замеру PowerPoint 16.93 — противоречие, нужна проба с ручным XML без `splitType` | `resolve.ts` (`resolveOfPie`) | S | P2 |
| 4.8 | `dispBlanksAs` — зависимость допустимых значений от типа (§3 SPEC-COVERAGE) | `resolve.ts` | S | P3 |
| 4.9 | Текст: `u` кроме одинарного, `dblStrike`, `rPr/gradFill` / `ln` / `effectLst` / `highlight`, шрифты темы `+mn-lt`, `lnSpc` / `spcBef` / `spcAft`, `lstStyle` | `text-runs.ts`, `surface/svg.ts` | M–L | P3 |
| 4.10 | Маркеры: `picture`, авто-размер у точечной (~10,5 pt) | `markers.ts` | S–M | P3 |
| 4.11 | `chartSpace/lang`, `clrMapOvr`, `c16r2:formatcode2`, `dispNaAsBlank` | разное | S–M | P4 |
| 4.12 | `c:userShapes` (часть `chartDrawing`) — фигуры поверх диаграммы | новый слой (может использовать `shapes`) | L | P4 |
| 4.13 | Типы Office 2016 (`cx:`: водопад, гистограмма, Парето, box&whisker, treemap, sunburst, воронка, карта) | новый пакет/модуль | XL | P4 |
| 4.14 | Комбинированные диаграммы без эталона PowerPoint (python-pptx не умеет combo) | `tests/gen-reference.py` | M | P3 |
| 4.15 | `computeChartLayout` рендерит SVG и выбрасывает (нужен null-surface) | `charts/src/index.ts:103` | S–M | P3 |

## 5. Фигуры (`shapes` / `core/shape`)

| # | Что отсутствует | Где | Сложн. | Приор. |
|---|---|---|---|---|
| 5.1 ✅ | Line-callout'ы (`callout1–3`, `borderCallout*`, `accentCallout*`, `accentBorderCallout*`) игнорируют `adj` | `core/shape/presets.ts` (перевести на `DEF_DRIVEN`) | S–M | P2 |
| 5.2 ✅ | `flowChartPredefinedProcess`, `flowChartInternalStorage` — нет внутренних линий | `core/shape/presets.ts` / `DEF_DRIVEN` | S | P2 |
| 5.3 ✅ | `toDrawingML` пишет только `glow` `innerShdw` `outerShdw` `reflection` `softEdge`; нет `blur`, `prstShdw`, `fillOverlay`, `effectDag`, `outerShdw/@rotWithShape` (CLAUDE.md утверждает «every effect» — расходится с кодом) | `shapes/src/drawingml.ts` | S–M | P2 |
| 5.4 | `path="shape"` градиент — ступенчатое приближение 64 копиями | `fill-svg.ts` | M | P3 |
| 5.5 | `blip` `hsl` / `tint` — приближение цветовой матрицей (нелинейно) | `fill-svg.ts` | — (предел SVG) | P4 |
| 5.6 | Текст в фигуре (`txBody`) — считается только `textRect` | новый модуль (можно через `@vyaz/core`) | XL | P3 |
| 5.7 | Ссылки на стиль темы `p:style` (`lnRef` `fillRef` `effectRef` `fontRef`) | `shapes/spec.ts`, `core/color` (тема есть) | M | P2 |
| 5.8 | `scene3d` (камера, свет, backdrop), `sp3d` (рельеф, выдавливание, контур, материал) | — | XL | P4 |
| 5.9 | WordArt `prstTxWarp`, объёмный текст | — | XL | P4 |
| 5.10 | Булевы операции над путями теряют кривые; offset кривых Безье — нет точной аппроксимации | `core/path/ops.ts:230`, `core/path/index.ts:18` | M–L | P4 |

## Порядок работ

1. P1 из раздела 1, по готовности замеров: 1.5 → 1.1 → 1.2 → 1.9 → 1.3/1.4.
2. P2: 3.1, 3.2, 5.3, 2.1, 2.2, 2.3, 4.7, 4.1, 4.2, 3.6, 5.1, 5.2, 5.7.
3. Остальное — по решению владельца.

Замечание о тестах: `packages/*/tests/` в `.gitignore` (кроме `shapes`), так
что тесты `charts` и `core` в git не попадают. Новые тест-файлы к пунктам
добавляются точечно `git add -f`.

## Сделано в этой сессии (2026-12-18)

Отмечены ✅ в таблицах выше. Коммиты на `feat/charts-3d`:

| Коммит | Пункт | Сверка с PowerPoint 16.93 |
|---|---|---|
| `1d1b023` | WIP: вся незакоммиченная работа ветки | — |
| `5bd4920` | 3.1, 3.2 — `spPr` заголовка и легенды | рамка заголовка совпадает попиксельно |
| `832b509` | 2.1–2.3 — `dropLines`, `hiLowLines`, `upDownBars` у линий, `serLines` у накопленных полос | проба `grouplines`: drop / series lines совпадают, порядок слоёв по замеру |
| `1371b50` | 5.1, 5.2 — line-callout'ы и два flowchart из определений ECMA-376 | паритет геометрии 100 %, `compare.sh` 100 % |
| `97bb851` | 5.3 — `toDrawingML` со всеми эффектами | `compare.sh`: новые эффекты 99,7–100 %, весь корпус ≥ 98,0 % |
| `9ede9c7` | 1.1 — горизонтальные 3D-полосы | 97,3–97,8 % |
| `be1ac6f` | 1.2 — цилиндры, конусы, пирамиды | 84–97 % |
| `963983c` | 1.9 — заливки и линии пола / стенок 3D | 95,2–97,9 % |
| `7dd5def` | 1.3, 1.4, 1.11 — `area3D`, `line3D` | 86–93 % (остаток — вписывание куба, 1.8) |
| `3e52c2c` | 1.8 (частично) — место под ось рядов 3D | внутренняя рамка = PowerPoint во всех 14 типах |
| `4aa52e2` | 4.1 — `sourceLinked` + `Series.formatCode` | — |
| `80af047` | 3.6 — `wMode` / `hMode` = `edge` | — |

Пробы PowerPoint, добавленные в `packages/charts/tests/three-d/` (каталог в
`.gitignore`, лежат только локально): наборы `grouplines`, `hbar`, `walls`
(`cases-*.json`, `ours-*.ts`, операции в `To3D.bas`), `ours-survey.ts`.

