# 多 Agent 协作流程

把「一份 PPT 由多个 agent 分工完成」变成可照做的流程。

分工形态：一个 agent 搜图、一个 agent 找材料、一个 agent 出框架（大纲 + Art Direction）、主 agent 整合并把 PPTX 交付出去。

本文只描述插件里真实存在的工具面。核心表的每个工具名都来自 `src/schemas.ts` 的 `PPT_CORE_TOOL_NAMES`，文档车道那 7 个来自 `PPT_OFFICE_TOOL_NAMES`（并集即允许面 `PPT_MODE_TOOL_NAMES`），逐字核对过。

---

## 0. 先看硬边界：PPT 模式的工具面是 23 项核心 + 一条可选的 Office 文档车道

下表的每个工具名都来自 `src/schemas.ts`：核心 23 项是 `PPT_CORE_TOOL_NAMES`，文档车道 7 项是 `PPT_OFFICE_TOOL_NAMES`，两者并集 `PPT_MODE_TOOL_NAMES` 就是 PPT 模式的允许面。

| 工具 | 用途 |
| :--- | :--- |
| `read` | 读文本文件 |
| `write` | 新建或整份替换文本文件 |
| `edit` | 定点改文本文件 |
| `apply_patch` | 用统一补丁格式批量新增、修改或删除文本文件（DSH 0.4 的 `dsh-tool-fs` 与 `read` / `write` / `edit` 同组注册） |
| `read_image` | 把 PNG/JPEG/WebP/GIF 读进上下文（审稿靠它） |
| `todo_write` | 列任务清单，显示进度 |
| `ask_user_question` | 用途、受众、页数、语言、品牌等澄清 |
| `web_search` | 联网检索 |
| `pwsh` / `bash` | 本机 shell；**Windows 上是 `pwsh`，macOS 与 Linux 上是 `bash`** |
| `python` | 有界非交互 Python（数据分析、Matplotlib Agg 图表、Pillow/OpenCV 图像处理） |
| `browser_visit` | 打开公开 HTTP(S) 页面或插件生成的本地 HTML 预览（只读研究页） |
| `browser_find` | 在只读研究页里找可见文本/交互元素，返回带版本号的引用 |
| `browser_click` | 点 `browser_find` 返回的引用 |
| `browser_scroll_down` / `browser_scroll_up` | 在只读研究页里滚动 |
| `image_search` | 免费匿名的 Openverse 检索，自动回退 Wikimedia Commons；不需要 API key |
| `ppt_fonts` | 查询字体：默认 `scope=registry` 返回插件批准注册表与推荐；`scope=installed` 额外返回本机全部已安装字体面（PANOSE、字距族、字符集、字重、字形数、嵌入许可，CJK 覆盖按 U+3400–U+9FFF 统计，默认最多 200 个、可用 `limit` 调到 2000）。**它不是纯只读工具**：带 `install_path` 且未设 `dry_run: true` 时会把字体文件安装到当前用户字体目录（Windows 还会写 HKCU 注册表） |
| `ppt_themes` | 只读查询内置主题库：无参数调用返回目录；带 `theme_id` 时只返回该主题的完整配方（配色、排印规则、签名手法、海报排印方案、生成式纹样、禁用习惯、素材处理、渐变），不再附带全量目录；`page_types` 返回按页型展开的逐页视觉方案（构图、疏密、底色角色、标题处理、帧策略、具体色值、可选渐变与 poster_move）；`motif_id` 返回生成的 SVG 纹样。`motif_id` 与 `page_types` 互斥 |
| `ppt_outline` | 校验大纲与 Art Direction，原子生成 `outline.json` 与 `design-plan.json`；给了 `theme_id` 时同时校验主题一致性 |
| `html_create` | 校验 HTML（含 `data-art-*` 契约：页面级属性、`visual-anchor` 文本叶与面积、`frame`、`data-art-on` 显式底色），支持 `html` 或同目录 `draft_path`，写入 `deck.html` 与逐页预览 |
| `ppt_create` | 转换 HTML 或 SVG 设计稿；出稿恰好需要一个源。写 `report.json` 与 `visual-review.template.json`；HTML 车道还写起步 `visual-review.json`（重置前把已有非模板审稿归档为 `visual-review.previous.json`），SVG 车道不写也不重置 `visual-review.json`。`overwrite` 默认 false（目标已存在时以 `PPT_OUTPUT_EXISTS` 拒绝）；`overwrite=true` 先在临时文件里构建并在本机可用质量层上校验（结构层必须通过；渲染 / 自动视觉层可为 `not_available`），通过后把 PPTX、`report.json` 与 HTML 车道 `visual-review.json`（及归档）作为一个事务原子提交，失败逆序回滚并恢复既有 `preview/pptx`、联系表、高风险页与模板，成功才清理备份；也负责 `finalize_visual_review=true`（与 `effects` 互斥） |
| `ppt_image` | 用真实渲染器打开 PPTX，输出逐页 PNG 与联系表；`refresh_quality=true` 时重算机器质量报告并刷新 `visual-review.template.json`（HTML 车道同时写起步 `visual-review.json`）。原生渲染审批由配置 `nativeRenderApproval` 控制（默认 `ask`，`allow` 直接放行）；失败信息会附带 ACL / 审批修复提示 |
| `ppt_update` | 两种模式：`element_edits` 原地编辑现有 PPTX 元素（`mode=element-edit`，不重建参考稿，只重写改动页，`visual-review.json` 不被重置）；或 `pages` + 修订后的 `html_path` / `svg_path` 整页重排（`mode=patch` / `full`） |

文档车道（来源是 `dsh-office-tools`，宿主挂载它时才出现；插件只允许、不自己注册）:

| 工具 | 用途 |
| :--- | :--- |
| `word_create` / `word_read` / `word_update` | 在会话工作区里写、读、追加 Word（.docx）：讲稿、评审意见、逐页备注的正式稿 |
| `excel_create` / `excel_read` / `excel_update` | 在会话工作区里写、读、改 Excel（.xlsx）：数据表、口径对照、预算与清单 |
| `ppt_read` | 读取已有 PPTX 的段落、表格、备注、图片说明与逐元素英寸几何，返回文字线框；**只读不渲染** |

车道边界：`ppt_create` 在 PPT 模式里永远是本插件的出稿管线（同名工具被预设作用域遮蔽），office 的 `ppt_create` 只在其他预设里可用；`ppt_read` 读的是既有文件的文字与几何，不是渲染证据，视觉判断仍以 `ppt_image` 为准。车道缺席时（headless、或 profile 没挂 office bundle）不要声称能写 docx/xlsx。

headless 组合说明：`dsh --profile headless` 保留 DSH 的 stock headless runner（stdin、`--json`、`--session-id`、权限/审批选项、`--add-dir`、输出与退出码由它负责）。PPT 组合由 `cordis.patch.yml` 的 headless-only 行提供：persona、`ask_user_question`、`tool-todo` / `tool-web` 配置在 host 面，`ppt-tools` 由 `@mifeixiong/dsh-ppt/headless` 桥接行在每个顶层 Agent 作用域挂载并校验；会话不记录 agent preset，所以 `--session-id` 可以续跑。headless 工具面为 23 项核心工具，没有 Office 文档车道。headless / CI 要放行 `ppt_image` 的原生 Keynote / PowerPoint 渲染，需在 profile 的 `ppt` 行 config 设 `nativeRenderApproval: allow`（默认 `ask` 会逐次请求宿主审批）；被 ACL 拒绝时按 `ppt_image` 返回的修复提示改用 `--permission-mode danger-full-access`、可写工作区或检查目录 ACL。

### 0.1 默认使用 HTML 设计稿

逐页选择视觉锚点与本地资产，按大纲和 Art Direction 写 HTML（逐页带 `data-art-composition` / `data-art-density` / `data-art-background`，锚点用 `data-art-role="visual-anchor"` 标在文本叶上，框用 `data-art-role="frame"`；需要显式指定文字底色时用 `data-art-on`，见 2.3 的 HTML 契约），然后校验预览、转 PPTX、审看成品。

### 0.2 SVG 设计稿

需要自由矢量图形（示意图、流程图、海报化构图、形状内渐变、箭头）时，写一份受限 SVG 到工件目录，再让 `ppt_create` 带 `svg_path` 出稿：图元逐个翻译成 DrawingML（`custGeom`、`gradFill`、`headEnd/tailEnd`），文本按字体度量反解基线，不开浏览器、不栅格化。页数必须与 `outline.json` 一致；不支持的图元会带页号与元素 id 报错，`warnings` 里给出对比度、越界与字体缺失告警。格式与契约见 [SVG 车道](svg-lane.md)。

两条必须记住的限制：

1. **PPT 模式本身不含「派生 teammate」或跨 agent 通信的工具。** 上表 23 项核心工具里没有派生、消息投递、共享任务板这一类工具。分工是**会话层编排**——由具备 Agent Teams 的会话派生子 agent，或人工并行开多个会话。插件不负责调度，只负责给出这 23 项核心工具、可选的 7 项文档车道和一套强校验的工件契约。角色之间的隔离靠任务书里的写入范围约定，不靠工具面隔离。
2. 无论角色怎么划，**能用的工具都不会超出上表**。继承自宿主但不在允许面内的工具会在挂载时被 deny；后续由其他插件挂载的外来工具也会在审计时被动态 deny 并记录告警（`run_code` 是宿主 PTC 传输，不在审计范围内），表外工具调用不会成功。

---

## 1. 工件目录与暂存区

`ppt_outline` 是**唯一**会分配工件目录的东西，返回的路径形如：

```
ppt-output/<title-slug>/          ← <root>，下称工件目录
  outline.json
  design-plan.json
  deck.html
  deck.pptx
  assets/images/                  ← 冻结后的图片素材
  assets/source-manifest.json     ← 素材来源记账
  preview/                        ← HTML 预览、pptx 逐页图、联系表、高风险页副本
  report.json                     ← 机器质量报告（四层）
  visual-review.json              ← 人工/模型审稿结论
```

`<title-slug>` 由 `artifact_title` 归一化而来；同名目录已存在时自动加 `-2`、`-3`。校验失败重试时把上次返回的 `artifact_dir` 传给 `ppt_outline`，会原地重写 `outline.json` / `design-plan.json`，不再分配 `-2` / `-3` 目录（见 4.1）。

框架定稿**之前**没有工件目录，所以三个子角色一律在暂存区工作：

```
ppt-output/_staging/<topic>/
  research/    ← 材料 agent 独占
  images/      ← 搜图 agent 独占
  frame/       ← 框架 agent 独占
```

三个子目录互不重叠，是并行的前提。

---

## 2. 角色表

### 2.1 材料 agent

| 项 | 内容 |
| :--- | :--- |
| 输入 | 用户需求原文；主 agent 转达的澄清结论（用途、受众、页数、语言、品牌） |
| 输出 | `ppt-output/_staging/<topic>/research/sources.md`：结论、事实、每条事实的来源链接；可选 `research/facts.json`：结构化数据点，每条带来源 |
| 工具 | `web_search`、`browser_visit`、`browser_find`、`browser_scroll_down`、`browser_scroll_up`、`browser_click`、`read`、`write`、`pwsh`/`bash`、`python` |
| 写入边界 | 只写 `research/` 子目录 |
| 禁止 | 不写工件目录下任何文件；不为凑页数编造数据；核不动的数据点标 `unverified`，不要假装确定 |

### 2.2 搜图 agent

| 项 | 内容 |
| :--- | :--- |
| 输入 | 框架 agent 或主 agent 给的配图需求（逐页的图片意图与检索词）；材料 agent 的来源清单 |
| 输出 | 候选池 `ppt-output/_staging/<topic>/images/candidates.json`：每条候选记录来源页、图片 URL、提供方、许可名称、许可 URL、作者、检索词；可选把缩略图下到 `images/raw/` 供 `read_image` 目检 |
| 工具 | `image_search`、`browser_visit`、`read`、`read_image`、`write`、`pwsh`/`bash`、`python` |
| 写入边界 | 只写 `images/` 子目录 |
| 禁止 | 不写 `<root>/assets/images/`；不写 `assets/source-manifest.json`；框架定稿前不把任何候选写进大纲载荷 |

关于 `image_search` 的能力边界，说清楚：

- 它返回的是**候选元数据**（图片来源页、图片 URL、提供方、许可名称等），**不把图片落到工件目录**，也不做许可核验——候选里带的许可信息按其字面记录即可，不要当成已核验结论。
- 因此「搜索」和「冻结」是两件事。搜索属于搜图 agent，**冻结属于主 agent**（见 4.3）。
- 它只有两个免费来源：Openverse，失败时回退 Wikimedia Commons。两个都拿不到结果就是「图源不可用」，走 5.1 的降级路径。

### 2.3 框架 agent（大纲 + Art Direction）

| 项 | 内容 |
| :--- | :--- |
| 输入 | 用户需求；材料 agent 的 `sources.md` / `facts.json`；搜图 agent 的候选池（用来判断哪几页适合上图片锚点） |
| 输出 | `ppt-output/_staging/<topic>/frame/outline-payload.json`（slides 数组，每页恰好 `page`、`type`、`title`、`content`、`style`）与 `frame/art-direction.json`（deck 级 concept/audience_effect/palette/typography/rhythm + 逐页 Art Direction） |
| 工具 | `read`、`write`、`ppt_themes`、`ppt_fonts`（只做查询，不传 `install_path`——安装字体会写用户字体目录，不属于框架 agent 的写入范围）、`web_search`（补背景）、`python`（配平篇幅与数据） |
| 写入边界 | 只写 `frame/` 子目录 |
| 禁止 | 不调用 `ppt_outline`、`html_create`、`ppt_create`、`ppt_image`；不写 `deck.html`；不把候选池里的具体文件当成 `asset` 引用 |

框架 agent 的稿子必须逐页写全这 8 个字段，缺一项会被 Art Direction 校验打回：

`job`、`takeaway`、`composition`、`density`、`background_role`、`title_treatment`、`visual_anchor`、`frame_policy`。

先用 `ppt_themes` 定主题再排页，比从零设计省事得多：传 `theme_id` 与 `page_types` 会直接返回逐页的 `composition` / `density` / `background_role` / `title_treatment` / `frame_policy`、该页应使用的具体色值（含反色页要换用的 `accent_inverted`）、主题允许时的那一条渐变（`gradient.css` + `fallback` + 页数限制），以及海报页的 `poster_move`。主题仍是起点：`concept`、`audience_effect` 与每页 `job`、`takeaway` 必须按实际内容自己写；`signature`、`poster_moves`、`type_treatment`、`avoid`、`image_treatment` 是这套主题的设计纪律，照做。海报页至少用两种不同 move，正文页保持安静，规则线与文字基线保持 24px 以上间距。页面底色写在 `.ppt-slide` 上（纯色或主题渐变），会导出为 PPTX 原生底色，不要用铺满整页的 shape 伪装。需要品牌色时，用 `browser_visit` 读公开品牌规范取色，并按同一纪律自建（正文与强调色对每一层底色与渐变 stop 都 ≥4.5:1，深色页准备独立的反色强调色）。

设计还要遵守 [设计法则层](design-rules.md) 的九条可机器校验法则：一页最多三种文字色，层级用字重、字号与颜色建立而不是加装饰；彩色底上不用灰字，也不用白色降透明度；正文每行落在 45–75 个拉丁字符（约 20–35 个中文字符）的读长里；多行正文行高 ≥1.3×；一页最多六种字号、两种字族；全大写标签（≤20px）带 ≥0.02em 字距；≤26px 的文字字重不低于 400。`html_create` 回渲后会逐页返回 `RUI_*` design findings，处理方式和 `ART_*` 一致：在 `ppt_create` 之前清掉；`strict_design=true` 时这些告警直接变成校验失败。

两类海报效果会原样进入 PPTX，可放心使用：短标签/单词的纯旋转（`transform:rotate(-8deg..8deg)`，原点居中，禁止 scale/skew/translate，每套 deck ≤2 处，正文不转）；低透明度中英文叠字（`opacity:0.06–0.18`，z-index 低于标题，每页最多一组，必须是真实文本）。两者都经过浏览器与 PPTX 双向验证，不再被 HTML 白名单拒绝。

装饰库也已扩展：`ppt_themes(theme_id, motif_id=...)` 返回同心圆、半调波点、HUD 线条、刻度圆、条形码、波浪纹理、重复线条、点阵、多边形网格、等高线、常见图形、嵌套多边形、经纬球、方形网格、射线、棋盘格、警示条纹共 17 类自包含 SVG（base / inverse 两版）。每页最多一个 motif，放在角落/边缘/背景层，不压正文，一套 deck 2–3 页即可；直接用返回的 SVG，不要手写复杂图形。

另外三条会直接触发校验失败或告警的硬约束，框架 agent 交稿前自查：

1. `art_direction.slides` 的页数必须等于大纲页数，`page` 必须从 1 连续递增。
2. `rhythm.background_sequence` 必须逐页对上该页的 `background_role`（数量和顺序都要一致）。
3. `typography` 的四个角色（display / body / latin / code）的字体族必须来自 `ppt_fonts` 返回的批准注册表或 `scope=installed` 返回的本机已安装字体家族（本机已安装家族现在可直接指定，支持族名、PostScript 名与字重/样式后缀）；既不在注册表、本机也没安装的字体族会被确定性替换，替换结果以 `ppt_outline` 返回值为准。

还有两条会被质量层记为设计告警，别踩：`frame_policy = grouped` 的页数别超过 `rhythm.max_grouped_frame_slides`；相邻页不要连续重复同一种 `composition`，除非该页显式标了「有意重复」。

HTML 的 `data-art-*` 契约（`html_create` 会按 `design-plan.json` 校验，缺失或写错直接失败）：

- **页面级**：`.ppt-slide` 的 `data-art-composition`、`data-art-density`、`data-art-background` 必须与计划页一致。
- **锚点**：计划有锚点时 `data-art-role="visual-anchor"` 恰好 1 个，`kind: none` 时不能有；锚点必须是**文本叶**，面积按元素盒（`getBoundingClientRect`）计算，用元素盒满足计划的 `min_area_ratio`，不足时给 `ART_VISUAL_ANCHOR_TOO_SMALL` 告警。
- **框**：`data-art-role="frame"` 数量须符合 `frame_policy`（`none` 0 个、`single` ≤1 个、`grouped` ≥2 个；`grouped` 不足时给 `ART_GROUPED_FRAMES_NOT_REALIZED` 告警）。
- **`data-art-on` 是显式底色声明，不是开关**：写在文本叶上，取值为 `#RRGGBB` / `#RGB`，或同页某个 `data-ppt-id`（借用该元素祖先链上的实色底）。
- **对比度 / 灰字检测的“底”**：文字叶下方实际绘制在它下面的实色兄弟层或背景层会被识别为底色（按 z-index 与 DOM 顺序取最上层，嵌套包裹层里的填充也算；背景图渐变与 `opacity < 0.2` 的幽灵装饰不参与）；`data-art-on` 可显式覆盖。
- **版式重复检测**：相邻页 4×4 占用剪影（`ART_SILHOUETTE_REPEATED`）会排除 `opacity < 0.2` 的幽灵层、`data-art-role="frame"` 的框，以及覆盖 ≥90% 页面的背景图 / 满版 `svg` 纹样。

### 2.4 主 agent（整合与交付）

| 项 | 内容 |
| :--- | :--- |
| 输入 | 三方产物 + 澄清结论 |
| 输出 | `<root>/outline.json`、`design-plan.json`、`deck.html`、`deck.pptx`、`preview/**`、`report.json`、`visual-review.template.json`、`visual-review.json`、`deck-patch.json`（改稿时） |
| 工具 | 全部 23 项核心工具，外加宿主挂载 `dsh-office-tools` 时的 7 项文档车道；**但只有主 agent 调用 `ppt_outline`、`html_create`、`ppt_create`、`ppt_image`** |
| 写入边界 | 工件目录的唯一 owner |
| 禁止 | 手写或手改 `outline.json` / `design-plan.json` / `deck.html` / `report.json`；手工修补 OOXML；用 `rasterize-element` 兜底（除非用户显式授权） |

---

## 3. 写入边界总表

| 路径 | 唯一写者 | 写入方式 |
| :--- | :--- | :--- |
| `ppt-output/_staging/<topic>/research/**` | 材料 agent | `write` |
| `ppt-output/_staging/<topic>/images/**` | 搜图 agent | `write` / `pwsh` / `python` |
| `ppt-output/_staging/<topic>/frame/**` | 框架 agent | `write` |
| `<root>/outline.json`、`<root>/design-plan.json` | `ppt_outline` | 主 agent 调用，原子写；任何人不手写 |
| `<root>/deck.html`、`<root>/preview/*.png` | `html_create` | 主 agent 调用，原子写；目录内已有 `deck.html` 会直接拒绝 |
| `<root>/deck.pptx` | `ppt_create`（`overwrite=true` 才允许替换既有稿，失败回滚旧稿）/ `ppt_update`（原地编辑或整页拼回） | 主 agent 调用 |
| `<root>/preview/pptx/**`、`preview/contact-sheet-NNN.png`、`preview/high-risk-page-NNN.png` | `ppt_image` | 主 agent 调用 |
| `<root>/report.json` | 机器质量层 | `ppt_create` / `ppt_image(refresh_quality=true)` / `ppt_update` / finalize 时写；`ppt_create(overwrite=true)` 失败时随事务回滚到旧报告 |
| `<root>/visual-review.template.json` | 机器质量层 | `ppt_create` / `ppt_image(refresh_quality=true)` / `ppt_update` 时写出或刷新；只是起步模板；`ppt_create(overwrite=true)` 失败时恢复旧模板 |
| `<root>/visual-review.json` | 主 agent | 从模板复制后 `write` 一次，之后 finalize 只读不写；`ppt_update` 的结构层检查与 SVG 出稿不写也不重置它；HTML 出稿 / `ppt_image(refresh_quality=true)` 会写起步稿（重置前把已有非模板审稿归档为 `visual-review.previous.json`），需重新审稿 |
| `<root>/visual-review.previous.json` | 机器质量层 | HTML 车道重置 `visual-review.json` 前归档上一份非模板审稿（`status: "not_performed"` 且 `reviewed_assets` / `findings` 为空的模板占位不归档）；随 `ppt_create(overwrite=true)` 的事务一起提交或回滚 |
| `<root>/deck-patch.json` | `ppt_update` | 记录 `mode`（`patch` / `full` / `element-edit`）、改动页、`changes` / 媒体与告警 |
| `<root>/assets/images/**`、`<root>/assets/source-manifest.json` | 主 agent | 下载落盘 + `write`，必须在 `html_create` 之前 |

一句话记法：**子角色只碰暂存区，工件目录里的每个文件都只有一个写者**。

---

## 4. 依赖顺序与质量门

```
默认完整制作（HTML）
Gate A  核对需求、用户给的大纲、项目资料和资产索引
Gate B  逐页映射事实、图片与数据来源
Gate C  ppt_outline → outline.json / design-plan.json
Gate D  冻结素材到 assets/images，记录来源与工况
Gate E  html_create(html 或 draft_path) → deck.html / 逐页预览
Gate F  ppt_create(html_path, outline_path, output_path[, overwrite=true]) → deck.pptx（+ report.json + visual-review.template.json）
Gate G  ppt_image(pptx_path, backend=auto, refresh_quality=true)  → 逐页图 + 联系表 + 重算机器四层 + visual-review.template.json
   ↓
Gate H  从 visual-review.template.json 复制 visual-review.json → read_image 逐页审稿 → 写 visual-review.json → ppt_create(..., finalize_visual_review=true)
```

### 4.1 Gate C：`ppt_outline` 的返回值要逐项看

`ppt_outline` 成功后会返回：`artifact_dir`、`outline_path`、`design_plan_path`（带 Art Direction 时才有）、`design_status`（`directed` 或 `legacy`）、`page_count`、`type_counts`、`fonts`、`warnings`、`blocking_warnings`。

校验失败需要重试时，把上次返回的 `artifact_dir` 作为入参传回 `ppt_outline`（此时 `artifact_title` 可省略）：插件会原地重写同一目录的 `outline.json` / `design-plan.json`，不会产生 `-2` / `-3` 孤儿目录；已有 `assets/source-manifest.json` 保持不变。

判断条件：

- `design_status = legacy`：Art Direction 没生效，退回了旧模式，设计保真层只会按 legacy 模式评估。先排查 art_direction 载荷是否真的传了、是否校验通过，再往下走。
- `warnings` 非空：逐条读完，重点是字体回退。**此后一切字体以返回的 `fonts` 为准**，HTML 里不要再写没被返回的字体族。
- `blocking_warnings` 非空：这份大纲有必须先解决的问题，别进入下一阶段。
- `page_count` 与 `type_counts`：页数与需求不符当场返工，不要拖到 HTML 或 PPTX 阶段才发现。

### 4.2 Gate C 之前的铁律：搜图产出只能进候选池

`ppt_outline` 没成功返回路径之前，`<root>` 不存在。此时：

- 候选池文件只能待在 `_staging/<topic>/images/`，可以被框架 agent 读来定配图意图，但**不得**被当成 `asset` 写进任何大纲载荷。
- 大纲里表达配图意图的正确做法是写 `query`（检索词），把具体文件留到 Gate D 再定。大纲的图片项是「`query` 或 `asset` 二选一」的强校验结构。
- 判断条件很直白：**框架 agent 交稿时，载荷里出现的任何本地文件路径都应该是错的**——那时候还没有目录能装它。

### 4.3 Gate D 为什么要单独一步

`html_create` 会校验 HTML 里的本地素材引用：`img[src]`、`svg image` 的 `href` / `xlink:href`、以及 CSS `url(...)`，指向的文件必须真实存在，且不能逃出工件目录。所以素材必须先落到 `<root>/assets/images/`，HTML 才能引用。

顺带把外链这件事说透：外链图片在 HTML 校验阶段不会被拦，但在 `ppt_create` 阶段会被拒——PPTX 内的图片必须是本地冻结文件，外部关系（`TargetMode="External"`）被明令禁止。**所以不要用外链凑数，那只是把失败推迟到更贵的阶段。**

冻结时同步写 `<root>/assets/source-manifest.json`，每条素材至少记全：原始图片 URL、来源页、抓取时间、作者、许可名称、许可 URL、本地相对路径、sha256。许可名称抓不到就写 `unknown`，不猜。

### 4.4 Gate H 的审稿硬规则

`visual-review.json` 不是自由文本，它有结构强校验。写成下面这样才可能被 finalize 接受：

| 字段 | 要求 |
| :--- | :--- |
| `version` | 必须 `1` |
| `status` | `passed` / `failed` / `not_available` 三选一（`not_performed` 是模板的未完成状态，finalize 会拒绝并列出合法枚举） |
| `checklist` | 字符串数组，每条 1–500 字符，最多 120 条（基础检查 + 设计探针 + 逐页 Art Direction 项） |
| `reviewed_assets` | 字符串数组，最多 200 条，路径必须真实存在 |
| `findings` | `{page?, severity: warning\|error, message}` 数组，最多 500 条 |
| `completed_at` | 可选，带时区的 ISO 时间 |

`status = passed` 还额外要求：

1. `report.json` 的 `render_status === "passed"`（当前稿有可用的回渲）；
2. `reviewed_assets` 非空，并且**覆盖 `report.json` 里 `artifacts.contact_sheets` 与 `artifacts.high_risk_previews` 的全部路径**（一个都不能漏）；
3. `findings` 里没有 `error`。

所以审稿顺序是：先 `read_image` 看完全部联系表，再看封面、目录、数据页、复杂对比页、结束页，再看 `artifacts.high_risk_previews`（机器结构层或自动视觉层报过告警的那几页，由 `ppt_image` 从逐页图里复制出来）。看得不完整就不要写 `passed`——写 `not_available` 比写假通过诚实，而且 finalize 接受它。

finalize 不重建 PPTX：`ppt_create(finalize_visual_review=true)` 只校验 `visual-review.json` 并重算四层质量报告。因此它与非空 `effects` 数组互斥，同时传入会以 `PPT_CREATE_INPUT_INVALID` 报错；要改动效请用 `html_path` / `svg_path` 重新出稿。

`visual-review.template.json` 是机器写出的起步模板（`status: "not_performed"`，带 checklist 与空的 `reviewed_assets` / `findings`），复制为 `visual-review.json` 再填。`applyVisualReview` 校验失败时，错误信息会重述完整 schema 与 `status` 枚举。HTML 车道在重置 `visual-review.json` 前，会把已有且非模板（`status: "not_performed"` 且 `reviewed_assets` / `findings` 为空才算模板占位）的审稿归档为 `visual-review.previous.json`；SVG 车道不写也不重置 `visual-review.json`。

### 4.5 改稿：优先用 `element_edits` 原地编辑

只改文字、颜色、填充或位置/尺寸时，用 `ppt_update(element_edits=[...])`：

- 每条 edit 用 `page`（1-based）与 `id`（PPTX 形状名 / `data-ppt-id`）定位，可组合 `text`、`replace {find, with, all?}`、`fill`（`#RRGGBB` 或字符串 `"none"`；工具 schema 不接受 `null`）、`text_color`、`x` / `y` / `w` / `h`（1280×720 画布像素，1px = 9525 EMU）。**只匹配 `p:spTree` 的直接子级顶层 `<p:sp>` 形状**：`p:grpSp` 组内子形状不支持（其坐标属于组的 `chOff` / `chExt`，不是 1280×720 画布），按组内子形状名定位会报 `PPT_UPDATE_ELEMENT_NOT_FOUND`。
- 不重建参考稿，只重写 XML 真正变化的幻灯片；其余页、母版、主题、媒体与 PowerPoint 手改逐字节保留。返回 `mode: "element-edit"`、`updated_pages`、`unchanged_pages`、`edits_applied`、`warnings`；`deck-patch.json` 记录 `source: "element-edit"` 与 `changes: [{page, id, fields}]`。
- 与 `pages`、`html_path`、`svg_path`、`effects` 互斥；`outline_path` 可省略（省略时若同目录有 `outline.json` 会自动读取并校验页码，没有也继续）。
- `report.json` 重算结构层；`visual-review.json` 不被重置（只刷新 `visual-review.template.json`），改完仍需 `ppt_image(refresh_quality=true)` 重新回渲并按模板重写审稿。
- 找不到指定顶层形状（含只存在于组内的子形状名）抛 `PPT_UPDATE_ELEMENT_NOT_FOUND`；元素没有文本体、`replace` 未命中、没有可着色 run 等记 `warnings`；无实际改动时包字节不变（`edits_applied: 0`）。

需要增删元素、重排版式或改页数时，才用 `pages` + 修订后的 `html_path` / `svg_path` 整页重排。整页替换会重写该页，可能丢失该页在 PowerPoint 里的手改。

---

## 5. 降级路径

### 5.1 图源不可用 → 退回零外链的纯矢量设计

**信号**：Openverse 与 Wikimedia Commons 都没给出可用候选；候选的许可信息全部缺失到无法记账；下载失败或返回的不是图片格式。

**动作**：

1. 停掉所有图片相关计划。把配图意图从载荷里撤掉（image 项改成 `point` / `data`，或把该页的视觉锚点换成 `typography` / `diagram` / `data`），**回框架 agent 改 `frame/` 载荷后重新调 `ppt_outline`**——已经生成的 `outline.json` 不许手改。
2. HTML 里删干净所有 `img`、`svg image`、CSS `url(...)` 引用。整套设计的视觉重量交给 CSS 渐变、几何形状、内联 SVG 图形、大字排版与数据排版。
3. 照常走 Gate E 之后的流程。零外链稿子在 `html_create` 阶段没有本地素材依赖，在 `ppt_create` 阶段没有 `PPT_CREATE_ASSET_MISSING` 风险。

这不是纸面预案：**一次实际交付中图源整体不可用，最终整套页面改成零外链的矢量设计后按常规质量门交付。** 关键判断是——宁可用矢量化设计保交付，也不要拿外链或来源不明的图凑数。

### 5.2 其余故障与降级动作

| 故障 | 判断信号 | 降级动作 |
| :--- | :--- | :--- |
| 回渲后端不可用 | `ppt_image` 结果里 render 层为 `not_available`，且各后端尝试都失败 | `model_visual` 只能记 `not_available`，总体状态停在 `unverified`；交付说明里明确写「未回渲验证」，附 HTML 预览图 |
| 字体既不在批准注册表、本机也未安装 | `ppt_outline` 的字体替换告警；或 `html_create` 报 `PPT_DEPENDENCY_MISSING` | 一律采用 `ppt_outline` 返回的最终字体，不自行指定；需要新字体时先用 `ppt_fonts(install_path=...)` 安装到本机 |
| Art Direction 校验失败 | `PPT_ART_DIRECTION_INVALID`（页数不匹配、`background_sequence` 与逐页 `background_role` 不一致、字体族既不在注册表也未安装等） | 按返回的 issues 逐条改，重新调 `ppt_outline`；不复用半成品 |
| 大纲有 chart 但数据未落实 | `html_create` 报「大纲里仍有数据待补的 chart」 | 回框架 agent 补 `data_ref` 或同页 `data` 项，或把这页降级为 `point` |
| 材料不可得 | 材料 agent 交不出带来源的事实 | 降级为「只用用户提供的材料」，交付说明里标注来源缺失，绝不编造 |
| 需要重做某几页 / 微调元素 | 用户给出页码或逐页审稿标记；或只想改文字 / 颜色 / 位置 | 微调用 `ppt_update(element_edits=[...])`（原地、保留手改与未改页）；结构改版再修订原设计稿，HTML 重新验证并刷新预览，然后 `ppt_update(pages=[...], html_path/svg_path)` |
| Windows 渲染被 ACL 拒绝 | `ppt_image` attempt 的 message 含 `windows-acl-run` / `grantWrite` / `Win32 5` / access denied 的修复提示 | 改用 `--permission-mode danger-full-access`、换可写工作区，或检查产物目录及上级目录的 ACL |
| 原生渲染审批被拒 | message 含审批被拒（approval / denied by host / user）的修复提示 | 在 profile 的 `ppt` 行 config 设 `nativeRenderApproval: allow`，或在交互 profile 中完成审批 |
| 搜图 agent 整体失败 | 候选池为空或全不可用 | 主 agent 自己补一次 `image_search`；仍不可用则走 5.1 |
| 材料 agent 整体失败 | `research/` 为空 | 主 agent 用 `web_search` / `browser_visit` 自采；时间不允许就退到用户材料 |

---

## 6. 一页版执行清单

主 agent 视角，照抄即可。

**默认流程（HTML）**

1. `ask_user_question` 补齐用途、受众、页数、语言、品牌。
2. `todo_write` 建清单，把三个子角色的任务与写入范围写清楚。
3. 派发材料 agent（写 `research/`）与搜图 agent（写 `images/`），两者并行，互不干涉。
4. 框架 agent 交 `frame/outline-payload.json` + `frame/art-direction.json`；主 agent 检查 8 个逐页字段是否齐全、页数与 `background_sequence` 是否对齐。
5. `ppt_fonts` 复核字体可用性 → `ppt_outline` 落盘，记下返回的 `artifact_dir`、`outline_path`、`design_plan_path`、`design_status`、`fonts`；`blocking_warnings` 非空就地返工。
6. 冻结素材到 `<root>/assets/images/`，写 `assets/source-manifest.json`（图源不可用就跳去零外链矢量方案）。
7. 写 HTML（逐页声明 `data-art-composition` / `data-art-density` / `data-art-background` 与 Art Direction 一致；`data-art-role="visual-anchor"` 标在文本叶上且元素盒面积满足 `min_area_ratio`；`frame` 符合 `frame_policy`；需要显式文字底色时用 `data-art-on`）→ `html_create`，带上 `design_plan_path`；逐条读完返回的 `ART_*` / `RUI_*` design findings（设计法则见 [设计法则层](design-rules.md)），`ppt_create` 之前清掉。
8. `ppt_create` 出 `deck.pptx`（目标已存在时需 `overwrite=true`：成功才原子提交并清理备份，失败回滚 PPTX / `report.json` / `visual-review.json` / 预览 / 模板）。
9. 如转换报告尚无可用的成品回渲，调用 `ppt_image(backend=auto, refresh_quality=true)`；它会刷新 `visual-review.template.json`。
10. `read_image` 看完全部联系表 + 封面/目录/数据页/复杂对比页/结束页 + 全部高风险页。
11. 从 `visual-review.template.json` 复制为 `visual-review.json` 再 `write`（`status`、`reviewed_assets`、`findings` 按 4.4）。
12. `ppt_create(..., finalize_visual_review=true)` 重算四层。
13. 只有总体状态为 `verified` 才对外声明通过；否则写明是哪一层没执行或失败。

**微调**：只需改文字 / 颜色 / 位置时用 `ppt_update(element_edits=[...])`（见 4.5），之后重新执行第 9–12 步；`element_edits` 不会重置 `visual-review.json`，但改动后的稿必须重新回渲审稿。


---

## 7. 与实现对照

- 工具白名单：`src/schemas.ts` 的 `PPT_MODE_TOOL_NAMES`（本机 shell 项随平台在 `pwsh` / `bash` 之间切换）。
- 工件目录与来源记账结构：`src/artifacts.ts`。
- Art Direction 的字段与强校验：`src/art-direction.ts`。
- 设计法则、阈值与审稿探针：`src/design-rules.ts`（说明见 [设计法则层](design-rules.md)）。
- 四层状态与审稿文件契约：`src/quality.ts`。
- 视觉审稿模板与 schema 提示：`src/quality.ts`（`visual-review.template.json` / `applyVisualReview`）。
- 元素原地编辑：`src/element-edit.ts`（`applyElementEdits`，由 `ppt_update(element_edits=[...])` 调用）。
- 回渲与联系表：`src/ppt-image.ts`。
- 原生渲染审批与失败提示：`src/index.ts`（`nativeRenderApproval`）、`src/ppt-image.ts`（`renderFailureHint`）。
- 审稿归档与覆盖事务：`src/quality.ts`（`archiveVisualReview` / `isTemplateVisualReview`）、`src/tools.ts`（`commitFilesAtomically` 与 `overwrite` 备份 / 回滚）。

本文提到的每个工具名，都可以在 `src/schemas.ts` 里逐字找到；本文没有描述表外工具能力。

---

## 8. 分支与归属：独立项目，main 即发布线

这个项目在 `mifeixiong/dsh-ppt` 独立维护（自 0.4.0 起从 `yejiming/dsh-ppt` 分离，
原始著作权与 MIT 署名保留）。**改动直接并入 `main` 并推送，交付即完成。**

- 改完 → 合并进 `main` → 推送，交付即完成；`main` 就是这条发布线。
- 与原仓库不再有同步或 PR 关系，也不为了等任何人合并而把分支停在半成品状态。
- GitHub 直连不可达时，`git` 要显式走代理：
  `git -c http.proxy=http://127.0.0.1:7897 push origin main`。
- 主工作区可能压着在途改动；要动这个仓库时用 `git worktree` 开一棵隔离工作树，
  别在主工作区上叠加提交。
