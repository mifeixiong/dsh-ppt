# rahoo.online 逆向与整合记录

本文记录把 rahoo.online（封面生成器 / cover-generator）的可复用能力搬进 dsh-ppt 的过程、证据与边界，供后续维护者判断"哪些是原站逻辑、哪些是重写、为什么这么改"。

## 1. 目标站是什么

- 入口 `https://rahoo.online`，`<title>cover-generator</title>`，Vue 3 + Element Plus + Vite 构建的单页应用，服务端只是静态托管，**没有任何接口调用**（bundle 里不存在 `/api` 路径，唯一持久化是 `localStorage`）。
- 顶栏五个工作台：封面 / 一图流 / 通行证 / 幻灯片 / 动态立绘 / 素材生成。切换是 tab 状态，不是路由；只有封面模板会跳到 `/cover/:componentName`。
- 技术构成：Three.js 场景（动态立绘、终末地一图流背景）、Canvas 2D 生成器（素材生成）、Vue 组件排版（封面、通行证卡、幻灯片卡）。

## 2. 产物清单（本地快照）

下载到 `_recon/rahoo/assets/`（98 个文件，约 2.6 MB）：

| 类别 | 文件 | 说明 |
| :--- | :--- | :--- |
| 入口 | `index-D8l_hobo.js` / `style-lDoEVe7z.css` | Vue / Element Plus 运行时 + 路由 |
| 封面 | `coverA..L`、`privateCoverA..E`、`coverPreviewPanel` | 14 套封面模板 |
| 素材生成 | `ConcentricCircle`、`HalftoneDots`、`HudLines`、`ScaleCircle`、`Barcode`、`WaveTexture`、`LinePattern`、`DotMatrix`、`PolygonGrid`、`Contour`、`NormalShape`、`NestedPolygons`、`GlobeSphere`、`SquareGrid`、`Rays`、`Y2Kring`、`RingArray`、`FakeCode`、`AsciiArt`、`DynamicLight`、`PolygonMap`、`VectorExtrusion` | 22 个生成器 |
| 图表演示 | `infographicA/B`、`skillTimelineTable` | 时间轴 / 技能表 |
| 卡片 | `keynotePlayer`、`endfieldBadge`、`endfieldDynamicIllust` | 结算卡、通行证、动态立绘 |
| 通用 | `SvgExportButton`、`canvasZoom`、`patternRenderer`、`colorConverter`、`fullCanvas` | 导出、缩放、贴图叠加 |

服务端没有 sourcemap（`*.js.map` 全部 404），逆向只能基于压缩后的 ESM 与运行时行为。

## 3. 关键发现：原站自己就能导出 SVG

每个"素材生成"工具都同时维护两条渲染路径：

1. `M(ctx, w, h)`：Canvas 2D 绘制，用于屏幕预览；
2. `F()`：返回 `<svg …>` 字符串，挂在 `SvgExportButton` 的 `get-svg` 上。

两条路径共用同一组参数（`U = { count, minRadius, ... }`），几何计算完全一致，例如同心圆：

```js
const step = (maxRadius - minRadius) / (count - 1)
for (let i = 0; i < count; i++) {
  const r = minRadius + step * i
  const w = minStroke + ((maxStroke - minStroke) / (count - 1)) * i
  path = `M … A ${r} ${r} 0 ${large} 1 …`
}
```

这意味着**移植成本主要在参数与几何，而不是像素算法**：只要把 `F()` 的数学搬到 TypeScript，就能得到与原站等价且可缩放的矢量结果。

## 4. 搬进 dsh-ppt 的部分

### 4.1 `src/pattern.ts`：11 个生成器

| id | 原站工具 | 参数（原站同名） | 移植方式 |
| :--- | :--- | :--- | :--- |
| `concentric` | 同心圆 | count / minRadius / maxRadius / minStroke / maxStroke / arcAngle / startAngle / lineType / dashLength / gapLength | 逐行对照 `F()` |
| `ticks` | 刻度圆 | count / radius / rayLength / alignment / arcAngle / rotation / strokeWidth / dashGap / majorInterval / majorScale / waveFreq / waveAmp / jitter | 逐行对照 |
| `wave` | 波浪 | spacing / amplitude / frequency / lineWidth | 逐行对照（采样步长同为 5px） |
| `lines` | 重复线 | direction / angle / spacing / lineWidth | 逐行对照（含 dot 与 diagonal 分支） |
| `sphere` | 经纬球 | axisW / axisH / meridians / parallels / latTilt / lineWidth | 逐行对照（纬线用 clipPath 裁剪） |
| `spectrum` | 条形码（频谱模式） | count / barWidth / gap / minH / maxH / mode | 逐行对照 |
| `halftone` | 半调 | spacing / minDot / maxDot / pattern(grid,hex,diag) / gradientType / angle / shape | 结构对照：网点半径 = max − (max − min) × ease(t)，ease 为 smoothstep |
| `dots` | 点阵 | spacing / dotSize / layout / gradient / shape | 同上，点阵版本 |
| `grid` | 方形网格 | spacing / major / stroke / majorStroke / dots | 结构对照 |
| `contour` | 等高线 | cells / levels / octaves / scale | 重写：原站包含 marching-squares 与自定义噪声，这里用 value noise + 标准 marching squares 复刻同一视觉族 |
| `code` | 模拟编码 | rows / cols / cell / gap / alpha 区间 / wordGap | 结构对照（单元格随机透明度 + 词组间隔） |

两处刻意的差异：

1. **画布**：原站固定 2000×2000（正方形），这里按请求尺寸输出，并用 `min(width, height) / 1000` 缩放设计单位，所以同一套参数在 1280×720 上不会溢出；
2. **随机**：原站用 `Math.random()` 或未播种的噪声，这里统一走 mulberry32，`seed` 相同则字节相同——重跑一版 deck 不会换掉背景。

第二批（同日）补入，注册表总数到 20：`rays`（四种射线模式）、`nestedPolygons`（逐圈旋转 + 渐变描边）、`normalShape`（六种符号 × 四种排布）、`ringArray`（圆周/螺旋 + 尺寸与旋转递变）、`y2kRing`（倾斜椭圆环 + 四芒星 + 卫星）、`hudLines`（用 dash 缺口复刻 HUD 弧，不再复刻原站的 fillet 几何）、`polygonGrid`（改为 fbm 噪声驱动填充，这是原站没有的用法）、`barcode`（Code39 + 尺规 + 频谱三模式，Code39 宽度表为公开标准）、`polygonMap`（等轴测 SVG 棱柱地形，替代原站的 three.js 曲面）。

仍未移植：`ascii`（需要上传图片做亮度采样）、`vectorExtrusion`（依赖 Clipper2 偏移布尔）、`dynamicLight`（动画，按需求排除）。

### 4.2 `src/cover.ts`：4 套封面模板

原站封面是 Vue 组件 + 立绘 + Canvas 贴图，无法整体搬运（依赖用户上传立绘、游戏素材与 `html2canvas` 式导出）。搬的是**设计语言**：

- 满幅底色 + 超大"幽灵字"（opacity ≈ 0.07）压在构图后层；
- 一条极粗的主标题，配一个方括号小标题；
- 技术感元信息行（分辨率 / 版本 / 编号），配四角直角标记；
- 一代纹理（点阵、刻度环、网格、等高线）从版心一侧溢出；
- 单一强调色，且只出现在编号、方括号与语义标尺上。

四套模板 `ghost-type` / `scan-sheet` / `hud-field` / `catalog-serif` 分别对应原站的深色赛博、黑白扫描、仪表场与纸本图录四种取向。产物是**可以直接粘进 deck.html 的 `<section class="ppt-slide" data-page="1">`**，文字是 `data-ppt-kind="text"` 叶子（PPTX 里可编辑），装饰是单个 `data-ppt-kind="svg"` 叶子（PPTX 里是一个具名矢量图形）。

为了通过 `html_create` 的静态与浏览器双重校验，模板遵守：

- 只使用白名单 CSS（无 transform / filter / mask / clip-path / box-shadow）；
- 文本叶子带 `padding:0 0 0.2em`：兜底字体的内容区比行高更高，不留这点余量会被 `scrollHeight > clientHeight` 判成文本溢出；
- 幽灵字按字符宽度估算字号（`fitFontSize`），保证左右不越界；所有叶子都落在 1280×720 内。

## 5. 没搬的部分与理由

| 能力 | 结论 |
| :--- | :--- |
| 动态立绘 / 终末地一图流（Three.js 场景） | 依赖 WebGL 与游戏素材，PPTX 无法承载；若要做动态背景，正确入口是 `ppt_create` 的 `effects`（原生转场 + 入场动画） |
| 棱柱地形的交互雕刻 / GLB 导出 | 已用等轴测 SVG 复刻静态版；雕刻与 GLB 需要 three.js，留待真需要 3D 资产时再评估 |
| keynotePlayer（结算卡幻灯片 + 雷达图 + 视频导出） | 面向游戏角色卡，与 1280×720 商务 deck 的版式契约冲突；雷达图这类图表应走 outline 的 `data` 页与 pptxgenjs 原生图表 |
| 信息图表（infographicA/B、技能轴） | 与主题库的 `timeline` / `data` 版式重叠，价值低于维护成本 |
| 上传立绘 / 图片合成 | dsh-ppt 已有 `image_search` + 素材冻结纪律，重复造轮子没有意义 |

## 6. 复现证据

- 快照：`_recon/rahoo/assets/`（98 个 chunk）；
- 渲染样例：`_recon/rahoo/gen/`（11 个 SVG + 4 套封面 PNG，由 headless Edge 按 1280×720 截屏）；
- 校验：`tests/unit/pattern.spec.ts`、`tests/unit/cover.spec.ts` 直接调用 `validateDeckHtmlSource`，封面在真实布局下还必须通过 `renderHtmlPreview` 的叶子越界与文本溢出门槛。
