# SVG-рендер: что и как рисуется

Выжимка из [SPEC-COVERAGE.md](SPEC-COVERAGE.md) — только про SVG-вывод:
что рисуется, какой SVG-конструкцией и где SVG даёт лишь приближение.
Экспорт в DrawingML (`toDrawingML`), устройство Office и раскладка диаграмм
(шкалы, оси, легенда) — в основном файле.

✅ рисуется · 🟡 частично / приближённо · ❌ не рисуется

## 0. Два SVG-рендера

| | Фигуры | Диаграммы |
|---|---|---|
| Вызов | `renderShapeSVG(spec, opts)` → `{ svg, width, height }` | `renderChartSVG(spec, opts)` → `{ svg, width, height }` |
| Где | `shapes/src/render.ts`, `fill-svg.ts`, `effect-svg.ts` | `charts/src/surface/svg.ts` (`SvgSurface`), `surface/paint-svg.ts` |
| Как устроен | один `<path>` фигуры + `<defs>` (градиенты, узоры, фильтры, клипы) | `paint/*` рисует через абстрактную `Surface`; SVG — единственная реализация (Canvas / PDF — новый файл) |

Общее для обоих:

- **Единицы — pt.** Одна единица пользователя SVG = 1 pt; `width` / `height` в pt.
- **Самодостаточный файл.** Все определения лежат в `<defs>` внутри файла. Рисунки — те `src`, что передал вызывающий (обычно data URI). Шрифты не встраиваются: в `<text>` указано имя семейства.
- **Детерминированный вывод.** id определений строятся от `opts.id` (фигуры) или от содержимого (одинаковые градиенты диаграммы переиспользуются). Одинаковый вход даёт байт-в-байт одинаковый SVG — на этом держатся golden-корпусы `expected.svg`.
- **Путь `PathCmd[]` → `d`** — общий сериализатор `core/path/toD` для фигур и диаграмм.
- **Цвет.** Все цвета до SVG разрешаются в `#RRGGBB` (`core/color`: тема, карта цветов, 28 преобразований). Прозрачность идёт в `fill-opacity` / `stroke-opacity` / `stop-opacity` / `flood-opacity`; ни `currentColor`, ни CSS-переменных нет.
- **Используемый набор SVG:**
  - элементы: `path` `rect` `circle` `line` `polyline` `polygon` `text` `image` `g` (+ `transform`), `clipPath`;
  - заливки: `linearGradient` / `radialGradient` (`objectBoundingBox` и `userSpaceOnUse`, `gradientTransform`, `spreadMethod="reflect"`), `pattern` (`userSpaceOnUse`, `patternTransform`);
  - фильтры: `filter` (`color-interpolation-filters="sRGB"`) с примитивами `feGaussianBlur` `feDropShadow` `feOffset` `feFlood` `feComposite` `feMerge` `feComponentTransfer` `feColorMatrix` `feBlend`;
  - `use` (фигура один раз в `<defs>` — её копии для теней и отражения), `mask` (затухание отражения), `mix-blend-mode` + `isolation` (`fillOverlay`).
- **Где проверено:**
  - resvg (`@resvg/resvg-js`) — golden-корпусы растеризуют `expected.png` через него;
  - браузеры — тот же набор возможностей;
  - SVG 2 `href` у `<image>`, без `xlink:`.

## 1. Фигуры (`renderShapeSVG`)

### Геометрия

| Свойство | SVG | Как в SVG |
|---|---|---|
| `prstGeom` — 187 пресетов + `snipRect` / `cube2` / `arc2` | ✅ | `<path d>` из `core/shape` |
| `prstGeom/avLst` | 🟡 | Line-callout'ы (`callout1–3`, `borderCallout*`, `accentCallout*`, `accentBorderCallout*`) игнорируют `adj` |
| `custGeom` (M L A Q C Z, `path/@fill`, `@stroke`) | ✅ | Пути в одном `<path>`; дуги остаются SVG-дугами `A` |
| Грани 3D-пресетов (`darken*` / `lighten*`) | ✅ | Отдельные `<path>` поверх силуэта, цвет — основной × k, обведены той же линией |
| Внутренние линии пресетов (`fill="none"`) | 🟡 | `<path fill="none">` с линией фигуры; `flowChartPredefinedProcess` / `InternalStorage` — только силуэт |
| `xfrm/@rot`, `@flipH`, `@flipV` | ✅ | `transform` на `<g>`: `rotate(…)` / `scale(±1 ±1)` вокруг центра |
| Поля и область под эффекты | ✅ | `viewBox` = бокс фигуры ∪ её контур ∪ запас фильтра (+ `opts.padding`) |

### Заливка

| Свойство | SVG | Как в SVG | Насколько похоже на PowerPoint |
|---|---|---|---|
| `noFill` / `solidFill` (+ `alpha`) | ✅ | `fill` / `fill-opacity` | точно |
| `gradFill` линейный, 2 стопа на 0 / 100 % | ✅ | `linearGradient` из 25 sRGB-стопов: PowerPoint смешивает в линейном RGB по smoothstep 3t² − 2t³ | ≤ 5 / 255 |
| `gradFill` линейный, другие стопы | ✅ | `linearGradient` со стопами как есть (sRGB) | точно |
| `lin/@scaled` 1 (по умолчанию) | ✅ | Оси 0 / 90 / 180 / 270° — `objectBoundingBox` + `rotate`; под другим углом — `userSpaceOnUse` в единичном квадрате + `gradientTransform="matrix(w 0 0 h x y)"` (из угла в угол при 45°) | Δ 1,4 |
| `lin/@scaled` 0 | ✅ | `userSpaceOnUse`, настоящий угол, вектор на всю проекцию бокса | Δ 0,8 |
| `tileRect` | ✅ | Вектор на под-прямоугольник + `spreadMethod="reflect"` (PowerPoint зеркалит и без `@flip`) | Δ 1,2–2,6 |
| `@rotWithShape="0"` | ✅ | Градиент / плитка поворачиваются обратно: `gradientTransform` / `patternTransform="rotate(−rot …)"` | — |
| `path="circle"` | ✅ | `radialGradient userSpaceOnUse`: `cx cy` — центр бокса, `r` — полудиагональ, `fx fy` — фокус `fillToRect`; 2 стопа — 25 sRGB-стопов с весом t^1,87 | Δ 0,8–0,9 |
| `path="rect"` | ✅ | Слой под контуром, обрезанный `clipPath` фигуры: `<rect>` плоской зоны + 4 `<polygon>` со своим `linearGradient`; швы по диагоналям | Δ 0,5–1,8 |
| `path="shape"` | 🟡 | Слой из 64 копий контура `<path transform="scale(…)">` вокруг фокуса, каждая со своим цветом — ступенчатое приближение плавного перехода | Δ 1,3–3,4 |
| `pattFill` — 54 узора | ✅ | `<pattern>` 8 × 8 pt (пиксель = 1 pt), `x` / `y` = −`opts.at`: сетка привязана к началу слайда, как в PowerPoint | структура пиксель в пиксель |
| `blipFill` растяжение (+ `fillRect`) | ✅ | `<image preserveAspectRatio="none">` в боксе с отступами, слой обрезан контуром | Δ 1,6–1,9 |
| `blipFill/srcRect` | ✅ | `<image>` больше бокса так, чтобы обрезанная часть легла в бокс, + `clipPath` прямоугольника | Δ 1,0 |
| `blipFill/tile` (`tx ty sx sy algn flip`) | ✅ | `<pattern userSpaceOnUse>` размером с плитку (с `flip` — 2 × 1 / 1 × 2 / 2 × 2 ячейки, отражённые `scale(-1 …)`); 100 % = px · 72 / dpi (без DPI — 144) | Δ 1,2–8 (сглаживание на краях плиток) |
| `blipFill/blip` эффекты | 🟡 | Один `<filter>` на `<image>`, примитивы по порядку — таблица ниже | — |
| `grpFill` | ✅ | Заливка группы (`opts.groupFill`) по боксу группы | — |

Эффекты рисунка → примитивы фильтра:

| Эффект | SVG | Примитивы | Δ |
|---|---|---|---|
| `alphaBiLevel` / `alphaCeiling` / `alphaFloor` | ✅ | `feComponentTransfer` / `feFuncA` — крутая линейная ступенька | 3,8–4,5 |
| `alphaInv` | ✅ | `feFuncA table="1 0"` + `feFlood` цвета + `feComposite in` | 0,6 |
| `alphaMod` | ✅ | Вложенная цепочка `cont`, затем `feComposite in` (α × α) | 2,9 |
| `alphaModFix` / `alphaRepl` | ✅ | `feFuncA slope` / `slope=0 intercept` | 1,7 |
| `biLevel` | ✅ | `feColorMatrix` → яркость BT.709 + ступенька по каналам | 4,3 |
| `clrChange` | ✅ | Точное совпадение цвета: дискретные таблицы на 256 уровней по каналам → маска → `feFlood` + `feComposite` + `feMerge` | 4,0 |
| `clrRepl` | ✅ | `feFlood` + `feComposite in` (α сохраняется) | 1,6 |
| `duotone` | ✅ | Один `feColorMatrix`: яркость → линейно между двумя цветами | 2,3 |
| `fillOverlay` | ✅ | `feFlood` + `feBlend` (`normal` `multiply` `screen` `darken` `lighten`) — полупрозрачное становится непрозрачным, как в PowerPoint | 3,7 |
| `grayscl` | ✅ | `feColorMatrix`, веса BT.709 | 3,3 |
| `lum` | ✅ | `feComponentTransfer`, измеренная линейная формула | 2,1–4,6 |
| `hsl` | 🟡 | Нелинейная попиксельная математика HSL не выражается фильтрами: берём **аффинную `feColorMatrix`, ближайшую по МНК** к точной формуле (`fitColorMatrix`, сетка 6³) | 2,8–3,2; поворот оттенка 10–21 |
| `tint` | 🟡 | То же приближение матрицей | 34 |
| `blur` | 🟡 | `feGaussianBlur` (σ = rad / 2) — по спецификации; PowerPoint 16.93 вместо этого не рисует ничего | — |

Точные попиксельные функции `tintPixel` / `hslPixel` экспортируются из `core`
для тех, кто может заранее обработать растр.

### Линия

| Свойство | SVG | Как в SVG |
|---|---|---|
| `@w`, сплошная заливка, `alpha` | ✅ | `stroke` / `stroke-width` / `stroke-opacity` |
| Градиент на линии | ✅ | `linearGradient userSpaceOnUse` по внешним краям линии (бокс + w / 2) |
| Узор на линии | ✅ | `stroke="url(#pattern)"` |
| `prstDash` (11) / `custDash` | ✅ | `stroke-dasharray`; штрихи PowerPoint включают концы — при круглых / квадратных концах штрих укорачивается, зазор удлиняется на w |
| `@cap` | ✅ | `stroke-linecap` |
| Соединение, `miter/@lim` | ✅ | `stroke-linejoin` (по умолчанию `round`, как в PowerPoint), `stroke-miterlimit` |
| `@cmpd` (`dbl` `thickThin` `thinThick` `tri`) | ✅ | Отдельные `<path>` — смещённые контуры нужной толщины |
| `@algn="in"` | ✅ | Контур, смещённый внутрь на w / 2 |
| `headEnd` / `tailEnd` | ✅ | Линия укорачивается под стрелку; стрелка — отдельный `<path>` (залитый или обведённый `arrow`) |

### Эффекты (`effectLst`, `effectDag`)

Фигура определяется один раз — `<g id="…-shape">` в `<defs>`, уже повёрнутая и
отражённая. Эффекты слоями вокруг неё, все фильтры `filterUnits="userSpaceOnUse"`
в координатах страницы. Сверено с PowerPoint 16.93 на 127 фигурах (98,3 %).

| Слой (снизу вверх) | SVG | Как в SVG |
|---|---|---|
| `reflection` | ✅ | `<g mask>` → `<g filter=blur>` → `<use href="#…-comp" transform="matrix(…)">`. `-comp` = свечение + фигура; матрица = наклон / масштаб вокруг `algn` + смещение. `<mask>` — прямоугольник с `linearGradient` (белый, `stop-opacity` от `stA` до `endA` между `stPos` и `endPos` по `fadeDir`) |
| `outerShdw`, `prstShdw` | ✅ | На каждую тень `<g filter>` → `<use transform="matrix(…)">`. Фильтр: `feFlood` + `feComposite in SourceAlpha` + `feGaussianBlur` (σ = `blurRad` / 3) — размытие после преобразования, в координатах страницы. Пресет — одна или две таких копии |
| `glow` | ✅ | `<g filter>` над `<use>`: круглое расширение (размытие + крутой порог альфы) → размытие → цвет; только свечение, без исходника |
| фигура: `fillOverlay` | ✅ | `<g style="isolation:isolate">` с `<use>` фигуры и прямоугольником заливки под `clip-path` контура, `style="mix-blend-mode:overlay / multiply / screen / darken / lighten"` |
| фигура: `blur` | ✅ | `<g filter>` с `feGaussianBlur`; `grow="0"` — плюс `clip-path` бокса фигуры. От этого результата строятся тень и свечение |
| фигура: `innerShdw` | ✅ | Инвертированная альфа → размытие → `feOffset` против `dir` → цвет → `feComposite in` → `feMerge` поверх; регион фильтра — смещение + 3σ |
| фигура: `softEdge` | ✅ | Альфа фигуры: круглое сужение на (`rad` − 1,1) → `feGaussianBlur` σ = 0,34·`rad` → `feComposite in` над всей фигурой (с внутренней тенью) |
| `effectDag` | ✅ | Заменяет всё: `<g filter>` над `<use>`, граф примитивов (`sib` — `feMerge` выходов детей, `tree` — цепочка). Сама фигура не рисуется; перспектива теней и отражение внутри графа не поддержаны |

Фильтры считаются в sRGB (`color-interpolation-filters="sRGB"`): со значением
по умолчанию `linearRGB` полупрозрачная тень светлее, чем в PowerPoint и CSS.
`viewBox` охватывает всё нарисованное: преобразованные копии теней и отражения,
запас 3σ под размытия и свечение.

### Не рисуется

Текст в фигуре (`txBody`: считается только `textRect`), `scene3d` / `sp3d`
(объём есть только у граней 3D-пресетов), ссылки на стиль темы (`p:style`,
в том числе `effectRef`).

## 2. Диаграммы (`renderChartSVG` → `SvgSurface`)

### Примитивы поверхности

| Вызов `Surface` | SVG |
|---|---|
| `rect` / `circle` / `polygon` / `path` | `<rect>` (+ `rx`) / `<circle>` / `<polygon>` / `<path>`; секторы и кольца — дуги `A` |
| `line` / `polyline` | `<line>` / `<polyline fill="none">` |
| `text` | `<g transform="translate(x y) [rotate(°)]">` + по `<text>` на каждый кусок текста с абсолютными `x` / `y` от измерителя; стиль — `font-family` `font-size` `font-weight` `font-style` `letter-spacing` `text-decoration` |
| `group` | `<g transform="translate / rotate">` |
| `clipRect` | `<clipPath>` прямоугольника + `<g clip-path>` (столбцы, линии, области, точки, тренды — по области построения) |
| `layer` (только `debug: true`) | `<g data-layer>` + `id` / `data-role` / `data-series` / `data-category` … на элементах; выключено — вывод тот же, без затрат |

### Заливки и линии

| Что | SVG | Как в SVG |
|---|---|---|
| Сплошная (+ `alpha`) | ✅ | `fill` / `fill-opacity` |
| Линейный градиент, `scaled` | ✅ | `linearGradient` в процентах бокса элемента (`objectBoundingBox`), один на одинаковое содержимое; 2 стопа на краях → 25 стопов (smoothstep в линейном RGB) |
| Линейный, `scaled: false` / `tileRect` | ✅ | `userSpaceOnUse` по боксу элемента (+ `reflect`) |
| Градиент по контуру `circle` | ✅ | `radialGradient userSpaceOnUse` на бокс каждого столбца / сектора (так в PowerPoint) |
| Градиент по контуру `rect` / `shape`, рисунок | ✅ | Слой под элементом, обрезанный `clipPath` с геометрией самого элемента; элемент рисуется `fill="none"` поверх |
| `pattFill` | ✅ | `<pattern>` 8 × 8 pt от начала диаграммы |
| Рисунок-плитка | ✅ | `<pattern>` с `<image>` |
| Эффекты рисунка (`a:blip`) | ❌ | Только в `shapes` |
| Узор на линии | ❌ | — |
| Линия: штрихи, концы, соединения, предел острия | ✅ | `stroke-dasharray` (с поправкой на концы) / `stroke-linecap` / `stroke-linejoin` / `stroke-miterlimit` |
| Составная линия, стрелки | ✅ | `<g>`: полосы — отдельные `<path>`, стрелки — залитые / обведённые пути |
| Эффекты (`effectLst`) в `spPr` элементов | ❌ | — |

### Подписи данных

| Что | Как в SVG |
|---|---|
| Текст | `<text>` по кускам; многострочный текст центрирован |
| Рамка (`spPr`) | `<rect>` или `<path>` формы `c15:spPr` (`roundRect` `ellipse` `wedge*Callout` через `core/shape`), хвост выноски — к точке данных |
| Ключ легенды | `<rect>` 5,5 pt |
| Выноска (leader) | `<polyline>`: точка → середина ближней стороны рамки, горизонтальный «локоть» 3,5 pt |
| Поворот (`txPr/@rot`) | `rotate` на `<g>` подписи |

### Текст и шрифты

- Позиции всех кусков текста считает измеритель: `mockMeasure` (фиксированная ширина символа 0,5 em) или `createRichTextMeasure()` на `@vyaz/core`. SVG-движок только ставит глифы в готовые точки, поэтому размеры зависят от того, совпадают ли его шрифты с шрифтами измерителя.
- Шрифты в SVG не встраиваются. Для пиксельной сверки корпусы используют Unifont (`tests/fixtures/unifont-17.0.05.otf`): у него фиксированная ширина и нет хинтинга, так что текст почти не влияет на разницу.

## 3. Приближения и ограничения SVG

| Что | Почему | Чем заменено |
|---|---|---|
| Правило смешивания градиента PowerPoint (линейный RGB / t^1,87) | В SVG только линейная интерполяция в sRGB (или linearRGB без кривой) | 25 стопов, ошибка ≤ 5 / 255 |
| `path="shape"` | Нет градиента «по контуру» | 64 вложенных копии контура |
| `hsl`, `tint` (`a:blip`) | Нет попиксельной HSL-математики в фильтрах | Ближайшая аффинная `feColorMatrix` |
| `clrChange` | Нет сравнения цветов | Дискретные таблицы на 256 уровней по каналам |
| Узоры | Сглаживание на краях пикселей зависит от растеризатора | Пиксель узора = 1 pt, сетка от начала слайда |
| Текст | Шрифты не встраиваются, переносы делает измеритель | Абсолютные позиции кусков текста |
| `fillOverlay over` на градиентной основе | overlay удваивает крутизну — расхождение самой градиентной заливки (до 8 / 255) становится заметным | — (67 %; на сплошной основе и в остальных режимах — 98 %) |
| `scene3d` / `sp3d`, текст фигуры | Не реализовано | — |

## 4. Проверка

| Что | Где | Как |
|---|---|---|
| SVG фигур | `shapes/tests/cases/<кейс>/` | `expected.svg` — побайтное сравнение; `expected.png` (resvg) — `looks-same`; если есть `reference.png` из PowerPoint — процент совпадения (`pixelmatch`). `bun run test:shapes:cases[:update]` |
| SVG диаграмм | `charts/tests/cases/<кейс>/` | то же + анализ по элементам (`debug: true`) ниже порога совпадения. `bun run test:cases[:update]` |
| Сверка с рендером PowerPoint | `shapes/tests/powerpoint/{lines,fills,effects}.sh` + `*-ours.ts`; `charts/tests/three-d/run.sh <набор>` + `ours-labels.ts`; `charts/tests/fills/` | PNG / PDF PowerPoint против нашего SVG, растеризованного resvg |

SVG из самого PowerPoint для Mac скриптом не получить (в AppleScript нет такого
формата, `Slide.Export "svg"` падает) — сверяем растры.
