# DSH PPT · 一句话生成专业可编辑 PPT

**中文** | [English](README.en.md)

<p align="center">
  <img src="assets/banner.jpeg" alt="DSH PPT Banner" width="100%">
</p>

<p align="center">
  <img src="https://img.shields.io/github/stars/mifeixiong/dsh-ppt?style=flat-square" alt="Stars">
  &nbsp;
  <img src="https://img.shields.io/badge/license-MIT-blue?style=flat-square" alt="License">
</p>
<p align="center">
  <strong>专为职场人打造的 DeepSeek 智能 PPT 创作助手</strong><br>
  <em>一句话生成 · 原生可编辑 PPTX · 智能排版与配色 · 免版权配图 · 自动数据图表 · AI 视觉审稿质检</em>
</p>

<p align="center">

[产品亮点](#产品亮点) · [快速上手](#快速上手) · [依赖与环境要求](#依赖与环境要求) · [内置主题库](#内置主题库) · [放映动效与字体](#放映动效与字体) · [使用场景](#使用场景) · [产物说明](#产物说明) · [多 Agent 协作流程](#多-agent-协作流程) · [常见问题](#常见问题) · [参考项目](#参考项目与致谢) · [开源协议](#开源协议)

</p>

## 关于本项目

> **DSH PPT 是 [mifeixiong/dsh-ppt](https://github.com/mifeixiong/dsh-ppt) 独立维护的开源项目。**
>
> 项目源自 [yejiming/dsh-ppt](https://github.com/yejiming/dsh-ppt)（MIT）：原始著作权归原作者所有。自 0.4.0 起，本项目作为独立仓库、独立包名与插件 id 发布，不再属于原仓库的 fork 网络，也不与它同步或向它提交 PR。
>
> 包名 `@mifeixiong/dsh-ppt`，插件 id `io.github.mifeixiong.dsh-ppt`；`package.json` 的 `repository` / `homepage` / `bugs` / `dsh.install`、`dsh-plugin.json` 的 `id` / `source.repository`，以及入口源码 `src/index.ts` / 构建产物 `lib/index.mjs` 里的头部声明，全部指向本项目。项目尚未发布到 npm，安装走 GitHub 规格。

## 产品亮点

做 PPT 总是耗费大量时间找模板、调对齐、排版面？市面上的 AI PPT 要么生成无法修改的“整页死图”，要么模板僵硬千篇一律。

**DSH PPT 让 PPT 制作回归内容本身：**

- **默认完整制作流程**：`ppt_outline` 定内容和视觉方向，`html_create` 验证逐页设计稿，`ppt_create` 转成可编辑 PPTX，再审看成品。自由路径、形状内渐变和箭头可用 SVG 设计稿。
- 🧩 **SVG 车道：矢量稿直接变原生形状**：给 `ppt_create` 一份受限 SVG（`<path>`/`<polygon>`/`<rect rx>`/渐变/虚线/箭头/文本/图片），它把每个图元翻译成 DrawingML——自由路径是 `custGeom`，渐变是形状内 `gradFill`，箭头是 `headEnd/tailEnd`，文本按字体度量反解基线。不开浏览器、不栅格化，图元在 PowerPoint 里仍是可改的对象。格式、契约与边界见 [SVG 车道](docs/svg-lane.md)。
- 📝 **真正原生可编辑**：生成的不是整页死图，而是标准的 `.pptx` 文件。文字、图形、图表均可在 PowerPoint、Keynote 或 WPS 中随意二次修改与微调。
- ✏️ **改稿只改当页，微调直接改元素**：`ppt_update(element_edits=[...])` 原地编辑现有 PPTX 的文字、颜色、填充与位置/尺寸（不重建参考稿，只重写实际改动的幻灯片，保留你在 PowerPoint 里的手改与未改页字节，`mode=element-edit`）；结构改版再用 `ppt_update(pages=[...])` 只重排改过的页，其余页字节不动。证据落在 `deck-patch.json`。页数增减才退回整份重建（`mode=full`）。
- 📄 **与 `dsh-office-tools` 合成的文档车道**：PPT 模式不只出稿——宿主挂了 office bundle 时，同一会话里还多出 7 项文档工具：`word_*` 写讲稿与评审意见，`excel_*` 写数据表与口径对照，`ppt_read` 读既有 PPTX 的段落/表格/备注/元素几何。出稿仍只有一条路径（`ppt_create` 在预设作用域里遮蔽 office 的同名写入器）。见 [Office 文档车道](#office-文档车道和-ppt-一起交付附件)。
- 🎨 **专业级版式与审美**：告别套路化模板，AI 根据主题内容智能定制色彩搭配、字体层级与页面构图，呈现高级商务质感。
- 🎭 **13 套内置主题库**：每套主题都是一份经过校验的设计配方——配色取自 IBM Carbon、Tailwind、Radix、Microsoft Fluent 2 等公开色板，渐变取自 Color Hunt 与 uiGradients 的精选方案；字体角色取自插件批准注册表，最终字体由 `ppt_outline` 按本机已安装字体确定性解析或替换，并附带动效节奏、排印规则、签名手法、禁用习惯与逐页版式配方。另有 17 类生成式 SVG 纹样（同心圆、半调波点、HUD、刻度圆、条形码、波浪、点阵、多边形网格、等高线、经纬球、射线、棋盘格、警示条纹等）可按主题配色现取现用。其中机能信号（`techwear-signal`）以纸白网格为底层、信号黄块面与黄黑双色调照片为中层、裁切超大标题与坐标微标签为前层，三层叠印；调用 `ppt_themes` 直接选用，配色与渐变的文字对比度全部经 WCAG AA（≥4.5:1）实算验证，页面底色（含原生渐变）会原样进入 PPTX。
- 📈 **智能图表与精选配图**：自动搜索合规免版权商业配图，并根据数据自动绘制高品质图表，告别枯燥的大段纯文本。
- 👁️ **AI 视觉闭环审稿**：AI 会把做好的 PPT 真正“渲染并审阅一遍”，自动发现并纠正文字溢出、重叠与排版瑕疵。`ppt_create` / `ppt_image(refresh_quality=true)` / `ppt_update` 会写出或刷新 `visual-review.template.json` 起步模板；`ppt_create(overwrite=true)` 先把新稿写到临时文件并校验，失败时回滚既有 PPTX、`report.json`、`visual-review.json`、预览 / 联系表 / 高风险页与模板，成功后才清理备份；HTML 车道重置前会把已有非模板审稿归档为 `visual-review.previous.json`。
- ⚖️ **Refactoring UI 设计法则引擎**：以《Refactoring UI》的层级、色彩与排印法则为底、按幻灯片场景校准出的 9 条可机器判定规则（7 条直接对应书中条款，字号上限与字族上限 2 条是插件约定）——三级文字色、彩色底上不用灰字、4.5:1 / 3:1 对比度、每行字数、行高、字重下限、字号与字族上限、全大写标签字距，全部对逐页回渲结果实算。`html_create` 返回 `RUI_*` 诊断并写入 `design-validation.json`，另有 3 条判断项交给 AI 审稿；完整规则、阈值与审稿项见 [设计法则层](docs/design-rules.md)。
- ✨ **放映文字动画**：文字与图形可以按页配置入场动画——淡入、飞入、缩放、旋转、擦除等 29 种效果，支持按段落逐条构建、点击步编排与整页转场。
- 🔤 **任意本机字体**：不再局限于内置字体表，插件会枚举本机全部已安装字体（含 PANOSE、字距族、字符集与嵌入许可），也能把磁盘上的字体文件一键装进当前用户字体目录。
- 🔒 **本地安全与隐私保护**：所有制作与渲染过程在本地安全运行，素材来源与授权清晰记录，商业汇报更放心。

## 快速上手

### 1. 运行环境准备

- **DeepSeek Harness 0.4.0-alpha.1 或更高的 0.4.x 版本**（本插件的 `engines.dsh` 声明为 `^0.4.0-alpha.1`。DSH 用 `semver.satisfies(运行时版本, 范围, { includePrerelease: true })` 判定：从 `0.4.0-alpha.1` 起、到 `0.5.0-0` 之前的所有 0.4.x 版本都满足，包括 0.4.x 的 alpha/beta/rc 预发布与正式版；`0.5.0` 及以上的预发布（如 `0.5.0-alpha.1`）、低于 `0.4.0-alpha.1` 的版本以及 0.2/0.3 不满足。不满足时插件会被拒绝加载，除非在 profile 里用 `dsh plugin allow-version` 授予精确版本豁免——豁免意味着自担崩溃或数据损坏风险）
- 电脑已安装以下任意办公软件（用于高保真渲染与视觉质检）：
  - **macOS**：Keynote 或 Microsoft PowerPoint
  - **Windows**：Microsoft PowerPoint
  - **通用 / Linux**：LibreOffice

### 2. 快速安装

本项目尚未发布到 npm，直接从 GitHub 仓库安装（`dsh plugin add` 接受 `github:` 规格）：

```bash
# 通过 DSH 插件管理器安装，web / headless profile 都适用
dsh plugin --profile web add github:mifeixiong/dsh-ppt
dsh plugin --profile headless add github:mifeixiong/dsh-ppt

# 需要可复现的安装时，钉到具体提交（本机三个 profile 就是钉提交的）
dsh plugin --profile web add github:mifeixiong/dsh-ppt#<commit-sha>
```

### 3. 开始创作

#### 方式一：Web 界面（推荐）
启动 Web 控制台后，新建会话并选择 **「PPT 模式」**，像和设计师沟通一样直接向 AI 提出需求：
```bash
dsh --profile web
```

#### 方式二：命令行极速生成
也可以直接在命令行输入一句话指令，快速生成整套演示文稿：
```bash
dsh --profile headless "为管理层制作一份6页的AI项目季度复盘与规划汇报"
```

#### Headless 行为

`dsh --profile headless "..."` 保留 DSH 自带的 stock headless runner：stdin 任务、`--json`、`--session-id`、`--permission-mode` / `--approval-policy`、`--add-dir`、输出与退出码都由它负责，本插件不再替换或接管这些行为。headless 的会话不通过 preset registry 组合（DSH 0.4 的 stock runner 创建的 Agent 不挂 agent preset，也不会接管记录了 preset 的会话）；`cordis.patch.yml` 里仅在 headless 生效的 host-plane 行补齐同一套工具面——persona、`ask_user_question`、`ppt-tools` 行，以及 `tool-todo` / `tool-web` 的配置。`@mifeixiong/dsh-ppt/headless` 桥接行监听 `agent/created`（跳过 subagent）：在顶层 Agent 的作用域里挂载 `ppt-tools`，再校验可见工具面（`PPT_MODE_TOOL_NAMES` 加宿主 PTC 传输 `run_code`；`web_search` 视为路由门控可缺省），不匹配时以 `PPT_CAPABILITY_UNAVAILABLE` 交给 stock runner 的失败路径输出并以退出码 1 结束。会话不写入 `agent-preset/selected`，因此 `--session-id` 可以续跑 headless 创建的会话。Web 仍走自己的 preset registry 与 `standard` 默认预设，PPT 预设照常可选。headless 的工具面为 23 项核心工具（无 Office 文档车道）。

headless / CI 里若要让 `ppt_image` 启动原生 Keynote / PowerPoint 渲染，需在 profile 的 `ppt` 行 config 设 `nativeRenderApproval: allow`（默认 `ask` 会逐次请求宿主审批，在无交互审批的 headless 下会被拒；排障见[Windows headless PowerPoint 渲染排障](#windows-headless-powerpoint-渲染排障)）。

#### 生成路径：先设计，再出稿

- **HTML（默认）**：`ppt_outline` → 制作 HTML → `html_create` → `ppt_create(html_path, ...)`。长稿可先写 HTML 草稿文件，再传 `draft_path`。先检查预览与 `ART_*` / `RUI_*` 提示。
- **SVG（矢量）**：`ppt_outline` → 制作受限 SVG → `ppt_create(svg_path, ...)`。出稿必须传入一种设计源，只有大纲不会生成 PPTX。
- **成品审稿（默认工作流）**：核对真实 PPTX 回渲，必要时调用 `ppt_image(refresh_quality=true)`，查看联系表和逐页图并修订后，从 `visual-review.template.json` 起步写 `visual-review.json`（`status` 取 `passed` / `failed` / `not_available`，`findings` 形如 `{"page":1,"severity":"error","message":"..."}`，`reviewed_assets` 覆盖全部联系表与高风险页图），再 finalize。`passed` 还要求 `report.json` 的 `render_status === "passed"`、`reviewed_assets` 非空且覆盖全部联系表与高风险页图、且不含 `error` findings。缺少回渲或审稿证据时，以 `report.json` 的实际状态为准。
- **安全覆盖已有稿**：`ppt_create` 默认 `overwrite: false`，目标路径已有 PPTX 时以 `PPT_OUTPUT_EXISTS` 拒绝；传 `overwrite: true` 时先把新稿、报告与审稿写到临时文件，并在本机可用的质量层上校验（结构层必须通过；渲染 / 自动视觉层可能为 `not_available`，这不代表视觉质量已保证）。通过后把 PPTX、`report.json` 与 HTML 车道的 `visual-review.json`（以及归档的 `visual-review.previous.json`）作为一个事务原子提交，失败时逆序回滚；成功后才清理备份。失败时还会恢复既有 `preview/pptx`、联系表、高风险页预览与 `visual-review.template.json`。HTML 车道重置 `visual-review.json` 前会把已有且非模板的审稿归档为 `visual-review.previous.json`（模板占位不归档）；SVG 车道不写也不重置 `visual-review.json`。

## 依赖与环境要求

插件在 DSH 宿主进程里运行：生成、回渲与质检全部落在本机工作目录内，离开本机的只有图片检索和 `browser_visit`。下面每一项都对应源码里的真实行为，不是推荐配置。

### 必需

| 项目 | 要求 | 说明 |
| :--- | :--- | :--- |
| DeepSeek Harness | `0.4.0-alpha.1`（0.4.x） | 插件以 `engines.dsh: ^0.4.0-alpha.1` 判定兼容性；DSH 的判定是 `semver.satisfies(运行时版本, 范围, { includePrerelease: true })`，覆盖 `0.4.0-alpha.1` 起至 `0.5.0-0` 之前的所有 0.4.x（含 0.4.x 的 alpha/beta/rc 预发布与正式版），不覆盖 `0.5.0` 及以上的预发布或更低版本。存在 `engines.dsh` 时 DSH 只按它判定、忽略 peer 范围；不满足时插件被拒绝加载（可用 `dsh plugin allow-version` 授予精确版本豁免），PPT 模式与 23 项核心工具都不会挂载。另声明 20 项 `@deepseek-ai/*` 对等依赖（19 项 DSH 包为 `^0.4.0-alpha.1`，`@deepseek-ai/cordis` 为 `^4.2.2-alpha.3`）与必需 peer `sharp ^0.35.3` |
| Node.js | `^24.22.3` 或 `>= 26.13.1` | DSH 0.4 宿主的要求，`package.json` 的 `engines.node` 同步声明 |
| 操作系统 | Windows / macOS / Linux | `package.json` 的 `os` 只声明 `win32`、`darwin`、`linux`；其它平台在插件加载期抛 `PPT_PLATFORM_UNSUPPORTED` |
| Chromium 系浏览器 | 本机已安装 Chrome、Chromium 或 Edge | HTML 校验渲染、`browser_visit` 与 HTML 预览截图都靠它。不需要 `playwright install`：插件只探测本机可执行文件，再用 `chromium.launch({ executablePath })` 显式启动 |
| `sharp` | 必需（`peerDependencies`，见下文） | 图片元数据校验、回渲图归一化与联系表拼版 |

运行时 npm 依赖：

| 依赖 | 加载方式 | 用途 |
| :--- | :--- | :--- |
| `pptxgenjs` | 静态导入 | 把校验后的页面结构写成原生 PPTX |
| `fflate` | 静态导入 | 读写 PPTX/OOXML 的 ZIP 容器，含转场与文字动画的 XML 改写 |
| `fontkit` | 静态导入 | 解析字体文件、判定字形覆盖、生成字体子集 |
| `zod` | 静态导入 | 校验大纲、Art Direction 与质检载荷 |
| `schemastery` | 静态导入 | 声明插件 Config schema |
| `playwright-core` | 静态导入 | 驱动本机 Chromium 系浏览器 |
| `happy-dom` | 动态 `import()` | 只在 `html_create` 校验 HTML 时按需加载，不参与宿主启动 |

除 `happy-dom` 外，以上依赖全部在模块顶层静态导入。它们是**加载期硬依赖**：任何一项缺失都会让插件整体加载失败，而不是某个工具单独降级。

`sharp` 是**必需的对等依赖**：`package.json` 把它声明在 `peerDependencies` 里（`^0.35.3`），不放进 `dependencies`，也不带 `optional` 标记——原生副本由 DSH 宿主提供，插件复用宿主单例。`src/image-search.ts`、`src/python.ts`、`src/ppt-image.ts`、`src/quality.ts` 都在模块顶层静态 `import sharp from 'sharp'`，没有 try/catch 兜底，缺失时插件整体加载失败；包管理器安装时也会把缺失的 peer 报告出来。

### 可选（增强能力）

**PPT 渲染器。** 缺了不影响出 PPTX，但会失去全部逐页回渲证据与视觉质检，`ppt_image` 返回 `not_available`。候选程序与回退顺序见下一节。

**Python 分析运行时。** 只有 `python` 工具需要，用于绘制数据图表与图像处理。可执行文件默认为 Windows `python`、macOS / Linux `python3`，可用配置项 `pythonExecutable` 覆盖。必须先装好 `matplotlib`、`Pillow`、`opencv-python`：同一可执行文件与工作区首次执行前会跑一次 `import matplotlib, PIL, cv2` 预检，成功结果会缓存（失败不缓存，下次重试），失败抛 `PYTHON_DEPENDENCY_MISSING`。执行环境固定 `MPLBACKEND=Agg`，不弹窗。

### 插件配置（Config）

`@mifeixiong/dsh-ppt` 宿主行的 Config（`src/index.ts`）：

| 配置项 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `presetId` | `ppt` | headless 桥接校验的预设 id |
| `pythonExecutable` | Windows `python` / 其它 `python3` | `python` 工具使用的解释器 |
| `browserExecutable` | 空（自动探测） | Chromium 系浏览器可执行文件 |
| `fontDirs` | `[]` | 在系统字体目录之外追加的字体目录 |
| `outputRoot` | `ppt-output` | 工件输出根目录 |
| `nativeRenderApproval` | `ask` | `ppt_image` 启动原生应用（Keynote / PowerPoint）前是否向宿主请求审批：`ask`（默认，逐次询问）或 `allow`（直接放行，适合 headless / CI） |

headless / CI 里放行原生渲染，可在 profile 的 `cordis.patch.yml` 里给 `ppt` 行补 config：

```yaml
- id: ppt
  config:
    nativeRenderApproval: allow
```

### 外部程序与回退顺序

| 程序 | 用途 | Windows | macOS | Linux | 缺失时的行为 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Chrome / Chromium / Edge | HTML 校验渲染、`browser_visit`、HTML 预览截图 | `%ProgramFiles%`、`%ProgramFiles(x86)%`、`%LOCALAPPDATA%` 下的 `Google\Chrome\Application\chrome.exe`、`Chromium\Application\chrome.exe`、`Microsoft\Edge\Application\msedge.exe` | `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome`、`/Applications/Chromium.app/Contents/MacOS/Chromium`、`~/Applications/Google Chrome.app/...` | `/usr/bin/google-chrome`、`/usr/bin/google-chrome-stable`、`/usr/bin/chromium`、`/usr/bin/chromium-browser`、`/snap/bin/chromium` | 抛 `BROWSER_NOT_READY`，诊断项 `browser` 为 `failed` |
| PowerShell | Windows 上驱动 PowerPoint COM 完成回渲 | `powershell.exe`、`powershell`、`pwsh.exe`、`pwsh` | — | — | Windows 的 `powerpoint` 后端不可用，回落 LibreOffice |
| Microsoft PowerPoint（桌面版） | 把 PPTX 回渲为逐页 PNG | 经 COM 启动；探测阶段不要求 `POWERPNT.EXE` 路径存在 | 经 AppleScript 启动，输出走 `screencapture` 截屏 | — | 该后端不可用 |
| Keynote | macOS 首选回渲：直接导出每页 PNG | — | `/Applications/Keynote.app`、`~/Applications/Keynote.app` | — | macOS 回落 LibreOffice |
| `osascript` | macOS 上驱动 Keynote / PowerPoint | — | `/usr/bin/osascript` | — | macOS 的 `keynote` 与 `powerpoint` 后端都不可用 |
| `screencapture` | macOS 的 PowerPoint 兜底：截屏放映窗口 | — | `/usr/sbin/screencapture` | — | macOS 的 `powerpoint` 后端不可用 |
| LibreOffice（`soffice`） | 跨平台回渲第一步：PPTX → PDF | `soffice.exe`、`soffice`，以及 `%ProgramFiles%`、`%ProgramFiles(x86)%`、`%LOCALAPPDATA%` 下的 `LibreOffice\program\soffice.exe` | `soffice`、`/Applications/LibreOffice.app/Contents/MacOS/soffice` | `soffice`、`libreoffice`、`/usr/bin/soffice`、`/usr/bin/libreoffice` | LibreOffice 后端不可用 |
| Poppler（`pdftoppm`） | 回渲第二步：PDF → PNG | `pdftoppm.exe`、`pdftoppm` | `pdftoppm` | `pdftoppm` | **整个 LibreOffice 后端不可用**：`soffice` 与 `pdftoppm` 必须同时存在 |
| Python | 数据图表与图像处理 | `python` | `python3` | `python3` | `python` 工具抛 `PYTHON_DEPENDENCY_MISSING` |

浏览器探测顺序：配置项 `browserExecutable` → `playwright-core` 记录的浏览器路径 → 上表中的系统候选。

`backend=auto` 时的回渲顺序：

- **macOS**：`keynote` → `libreoffice` → `powerpoint`（截屏兜底，会额外提示动画与多显示器配置可能影响截帧）
- **Windows**：`powerpoint`（PowerPoint COM，由 PowerShell 驱动）→ `libreoffice`
- **Linux**：只有 `libreoffice`

所有候选都不可用时**不抛错**：`ppt_image` 返回 `not_available`，质检报告写入 `render_status: not_available` 并追加一条 `RENDERER_NOT_AVAILABLE` 警告，自动视觉层同步为 `not_available`。也就是说没有渲染器仍能产出 PPTX，但拿不到任何逐页回渲证据。

`ppt_image` 的 `backend` 枚举按当前平台裁剪（例如 Linux 上只有 `libreoffice` / `auto`）。只有当本次调用确实会启动原生应用（Keynote 或 PowerPoint，且该应用在本机存在）时，插件才通过 `tools/pre-execute` 向用户请求授权；LibreOffice 在沙箱内无头渲染，不触发该审批。配置 `nativeRenderApproval: allow` 时跳过该审批（headless / CI 用，见[插件配置](#插件配置config)）。

### 网络与隐私

只有两个出口：

| 操作 | 目标 | 凭据 | 失败时的行为 |
| :--- | :--- | :--- | :--- |
| `image_search` | 先请求 `api.openverse.org/v1/images/`，结果不足时补 `commons.wikimedia.org/w/api.php` | 不需要 API key | 不抛错：返回已拿到的结果并附 `degraded:unavailable` 之类的告警，同时给出三条替代路径（`read_image` 复用已冻结素材、`browser_visit` 从公开页面抓取、注入自定义 provider）。只有显式打开 `strictOnUnavailable` 才抛 `IMAGE_SEARCH_FAILED` |
| `browser_visit` | 模型指定的任意公网 http(s) 页面 | 不需要凭据 | 抛 `BROWSER_URL_BLOCKED`（URL 被判定为不可访问）或 `BROWSER_NOT_READY`（没有可用浏览器） |

`image_search` 的请求约束：15 秒超时、`redirect: 'error'`（不跟随重定向）、单响应上限 2 MiB、结果按查询缓存 10 分钟（降级结果不缓存，下次会真正重试）。

`browser_visit` 与 `image_search` 的候选图片 URL 共用同一套 SSRF 防护：只允许 `http` / `https`；拒绝带用户名或密码的 URL；只允许 80 / 443 端口；拒绝 `localhost`、`*.localhost`、`*.local`、`*.internal`；域名解析后逐个校验地址，环回、私有段、链路本地（含云元数据地址）、CGNAT、组播与保留段一律拒绝（IPv4 与 IPv6，包括 IPv4-mapped/compatible、NAT64、6to4 等内嵌形式）。浏览器上下文里的每个请求都经过同一条拦截路由，命中即中止；WebSocket（`ws://` / `wss://`）同样被拦截并关闭。

HTML 侧没有外链：`html_create` 拒绝非本地资源引用和含远程 / data / file 资源的 CSS；PPT 模式里 `dsh-tool-web` 的 `fetch` 已关闭，该工具只做搜索。

其余能力——PPTX 生成、字体解析与子集化、回渲、自动质检、联系表拼版——全部在本机工作目录内完成。

### 平台差异矩阵

| 能力 | Windows | macOS | Linux | 不满足时的行为 |
| :--- | :--- | :--- | :--- | :--- |
| HTML 渲染与浏览器访问 | Chrome / Chromium / Edge 任一 | 同左 | 同左 | 抛 `BROWSER_NOT_READY` |
| PPTX 回渲（`auto`） | PowerPoint COM → LibreOffice | Keynote → LibreOffice → PowerPoint 截屏 | 仅 LibreOffice | 不抛错；`render_status=not_available` 加 `RENDERER_NOT_AVAILABLE` |
| LibreOffice 后端前置条件 | `soffice` 与 `pdftoppm` 同时存在 | 同左 | 同左 | 该后端不可用；Linux 上等于回渲能力归零 |
| Python 图表与图像处理 | `python` 加 matplotlib / Pillow / opencv-python | `python3` 加同上 | `python3` 加同上 | 抛 `PYTHON_DEPENDENCY_MISSING` |
| 系统字体目录 | `%SystemRoot%\Fonts`、`%LOCALAPPDATA%\Microsoft\Windows\Fonts` | `/System/Library/Fonts`、`/System/Library/Fonts/Supplemental`、`/System/Library/AssetsV2/com_apple_MobileAsset_Font7`、`...Font8`、`/Library/Fonts`、`~/Library/Fonts` | `/usr/share/fonts`、`/usr/local/share/fonts`、`~/.local/share/fonts`、`~/.fonts` | 配置项 `fontDirs` 只在这批目录之外**追加**；HTML 声明了未安装的批准主字体时抛 `PPT_DEPENDENCY_MISSING` |
| 字体安装（自定义字体） | 复制到 `%LOCALAPPDATA%\Microsoft\Windows\Fonts`，再用 `reg.exe` 写 HKCU 注册值 | 复制到 `~/Library/Fonts` | 复制到 `~/.local/share/fonts`，再尽力执行 `fc-cache -f` | 只影响自定义字体的可用性，不影响出片；Windows 上缺 `reg.exe` 时该步骤报错 |

### 性能与资源限制

- **字体发现缓存**：`discoverRegisteredFonts` 按字体目录的 mtime 签名缓存结果（最多 8 个缓存项）；目录中增删字体会让签名变化并重新扫描，重复 `ppt_outline` 不再反复打开每个字体文件。
- **SVG 形状重写**：每页只建一次 `<p:sp>` 名称索引，再从页尾向前一次性拼接替换，避免逐个形状重复扫描整页；输出与逐个替换逐字节一致。
- **PPTX 质量分析**：`report.json` 的结构、图像与 CJK 检查共用一次 ZIP 解压；解压时限制单条目 ≤ 64 MiB、总解压量 ≤ 256 MiB（超出抛 `PPT_RESOURCE_LIMIT`）；逐页图像分析并发上限为 4。
- **Python 预检**：成功结果按「可执行文件 + 工作区」缓存，失败不缓存。

### Windows headless PowerPoint 渲染排障

- `ppt_image` 只在本次调用确实会启动原生应用（Keynote / PowerPoint，且该应用在本机存在）时才通过 `tools/pre-execute` 请求审批；headless / CI 没有交互审批时，先在 profile 的 `ppt` 行 config 设 `nativeRenderApproval: allow`（见[插件配置](#插件配置config)）。
- 返回信息含 `windows-acl-run`、`grantWrite`、`Win32` 5（`Win32 5`）或 access denied / EACCES / EPERM：沙箱 ACL 拒绝了写授权。可改用 `--permission-mode danger-full-access`、换一个可写工作区，或检查产物目录及其上级目录的 ACL。
- 返回信息提到审批被拒（approval / denied by host / user）：设 `nativeRenderApproval: 'allow'`，或在交互 profile 中运行并完成审批。
- 渲染失败时 `ppt_image` 会把上述修复提示追加到每个 attempt 的 `message` 里；没有 PowerPoint 时按回退顺序尝试 LibreOffice（需同时具备 `soffice` 与 `pdftoppm`）。

### 对照：安装前自检

**Windows（PowerShell）**

```powershell
node -v
dsh --version

# Chromium 系浏览器：任一存在即可
Test-Path "$env:ProgramFiles\Google\Chrome\Application\chrome.exe"
Test-Path "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe"
Test-Path "$env:LOCALAPPDATA\Microsoft\Edge\Application\msedge.exe"

# 回渲后端：PowerShell 加 PowerPoint，或 LibreOffice 加 Poppler
Get-Command powershell.exe
Test-Path "$env:ProgramFiles\Microsoft Office\root\Office16\POWERPNT.EXE"
Get-Command soffice.exe, pdftoppm.exe -ErrorAction SilentlyContinue

# Python 分析依赖
python -c "import matplotlib, PIL, cv2; print('python deps ok')"

# sharp（在插件被安装到的 profile 目录里执行）
node --input-type=module -e "import('sharp').then(() => console.log('sharp ok')).catch(() => { console.error('sharp missing'); process.exit(1) })"
```

**macOS**

```bash
node -v
dsh --version

# 浏览器：任一存在即可
ls -d "/Applications/Google Chrome.app" /Applications/Chromium.app 2>/dev/null

# 回渲后端：Keynote / PowerPoint，或 LibreOffice 加 Poppler
ls -d /Applications/Keynote.app "/Applications/Microsoft PowerPoint.app" 2>/dev/null
which osascript screencapture pdftoppm soffice

# Python 分析依赖
python3 -c "import matplotlib, PIL, cv2; print('python deps ok')"

# sharp
node --input-type=module -e "import('sharp').then(() => console.log('sharp ok')).catch(() => { console.error('sharp missing'); process.exit(1) })"
```

**Linux**

```bash
node -v
dsh --version

# 浏览器：任一存在即可
which google-chrome google-chrome-stable chromium chromium-browser

# 回渲后端：soffice 与 pdftoppm 必须同时存在
which soffice libreoffice pdftoppm

# Python 分析依赖
python3 -c "import matplotlib, PIL, cv2; print('python deps ok')"

# sharp
node --input-type=module -e "import('sharp').then(() => console.log('sharp ok')).catch(() => { console.error('sharp missing'); process.exit(1) })"
```

以上全绿后，PPT 模式的运行诊断（`platform`、`tools`、`browser`、`python`、`fonts`、`renderer`、`attachments`、`vision_model` 共八项）应当全部为 `ready`，其中 `vision_model` 还要求当前模型声明接受图片输入；任何一项 `failed` 都会在开工前被指出来。

## 内置主题库

插件内置 13 套设计主题。主题不是套壳模板，而是**一份可校验的设计配方**：配色、四个字体角色及其排印规则、逐页版式倾向、节奏限制、签名手法、禁用习惯，以及这套主题允许的装饰与渐变。它给 Art Direction 一个经过验证的起点，而不是替 AI 做设计——`concept`、`audience_effect`、每页的 `job` 与 `takeaway` 仍然由当前 Agent 按实际内容写。

| 主题 id | 名称 | 适用场景 | 底色（主 / 反色） | 强调色 | 渐变（仅海报页） |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `carbon-blueprint` | 碳素蓝图 | 技术方案、架构评审、RFC 评审 | `#FFFFFF` / `#08131F` | `#0B57D0` | — |
| `slate-review` | 板岩复盘 | 季度复盘、经营分析、OKR 回顾 | `#F7F8FA` / `#0D1524` | `#8A5A17` | — |
| `midnight-raise` | 午夜融资 | 融资路演、战略汇报、董事会 | `#07111F` / `#F6F8FC` | `#7FB0FF` | Moonlit Asteroid |
| `paper-ink` | 纸墨 | 学术报告、白皮书、深度长文 | `#FAF7F0` / `#14110F` | `#A3164B` | Warm Paper |
| `editorial-serif` | 学刊 | 学术答辩、研究报告、政策解读 | `#F7F2EC` / `#191310` | `#8A3B12` | — |
| `telemetry-teal` | 遥测青 | 运维复盘、数据看板汇报、性能评审 | `#F7FAFA` / `#04191B` | `#0B6B66` | Deep Sea Space |
| `graphite-minimal` | 石墨极简 | 产品规格、内部对齐、工程文档 | `#FAFAF9` / `#1C1B1A` | `#A83A10` | — |
| `indigo-launch` | 靛蓝发布 | 产品发布、新版本宣讲、大会 Keynote | `#171334` / `#F3F1FF` | `#B6C2FF` | Indigo Bliss |
| `amber-academy` | 琥珀课堂 | 培训、工作坊、新人上手 | `#FDF9EE` / `#221505` | `#9C5209` | Sun on the Horizon |
| `crimson-brief` | 绯红简报 | 营销提案、立项申请、一页纸决策 | `#FFFDFC` / `#35060F` | `#B3163F` | Crimson Dusk |
| `fluent-azure` | 流蓝企业 | 企业汇报、客户方案、招标应答 | `#FFFFFF` / `#04223A` | `#0F6CBD` | Royal Azure |
| `moss-annual` | 苔绿年报 | 年度报告、ESG 披露、长期规划 | `#F7F9F1` / `#14200F` | `#3F6B2E` | Sage Wash |
| `techwear-signal` | 机能信号 | 潮流新品发布、品牌视觉提案、活动主视觉 | `#F2F0E8` / `#0A0A0A` | `#111111` | — |

其中 `techwear-signal`（机能信号）是唯一按**三层叠印**组织的主题：L1 底层为纸白/墨黑底上的 1px 网格、定位十字与页边刻度；L2 中层为信号黄 `#F5D400` 直角块面与黄黑双色调/高对比黑白照片，边缘压半调网点或棋盘格条带；L3 前层为裁切出页的超大标题、240px 索引数字、12-16px 坐标微标签、箭头与条码。它明确避开瑞士国际主义式的冷静留白，所有层次都靠平涂与叠压完成。它的可用 `motifs` 是 `halftone-dots`、`square-grid`、`barcode` 与 `checkerboard`。

配色不是拍脑袋定的：每套主题的色值都取自公开设计系统与公开色板（IBM Carbon、Tailwind、Radix、Microsoft Fluent 2、Color Hunt、uiGradients），并在代码里以 `palette_source` 记录了出处；渐变沿用 uiGradients 的灵感，但会按主题重新调色，重调过的会在 `note` 里注明来源并改名（如 Indigo Bliss、Crimson Dusk）。每套主题还带一个**反色强调色**——因为同一个强调色不可能同时在一个浅底和一个深底上都达到 4.5:1，这是颜色本身的物理限制，所以主题成对给出，逐页方案会指明该页用哪一个。

`ppt_themes` 返回的配方不再只有色号，还包含：

- `type_treatment`：标题/标签/正文的字距、标签大小写、数字是否等宽、正文每行字数——排印层级的可执行规则
- `signature`：这套主题的签名手法（例如「徽章式 240px 年份水印」「一条 2px 阈值线」），整套 deck 只重复这一件事
- `poster_moves`：封面/章节/引用/结束页的 3 条大胆排印方案（超大字、竖排单字、同词幽灵重影、字压色块、巨型数字、错位缩进），逐页方案会指定该页用哪一条，相邻海报页不重复
- `decoration` / `avoid`：允许的装饰动作与会破坏主题的坏习惯，两者都写成可执行的 CSS 语言
- `image_treatment`：摄影、截图与生成式素材的处理方式（双色调、裁切比例、叠加浓度），避免素材把版式带跑
- `gradients`：每套主题 0–2 条线性渐变，带角度、色标、所属色组、页数上限与纯色降级说明；只有封面、章节页、引用页与结束页可以用，每套 deck 最多 2 页
- `motifs`：这套主题可用的生成式装饰纹样（2–3 个 id + 放置建议）；再加 `motif_id` 调用会返回该纹样的自包含 SVG（base / inverse 两版）

页面底色写在 `.ppt-slide` 元素上，纯色与主题渐变都会导出为 **PPTX 原生幻灯片底色**（不是截图层）；因此 HTML 预览、PowerPoint 里看到的底一致，渐变也仍然是可编辑的矢量填充。

### 怎么用

```text
ppt_themes()                                              # 列出全部主题与场景标签
ppt_themes(scene="融资路演")                                # 按场景筛选
ppt_themes(theme_id="carbon-blueprint")                    # 读取完整配方
ppt_themes(theme_id="carbon-blueprint", page_types=[...])   # 取逐页视觉方案
ppt_themes(theme_id="carbon-blueprint", motif_id="square-grid")  # 生成纹样 SVG
ppt_outline(..., theme_id="carbon-blueprint", art_direction={...})
```

带 `theme_id` 的调用只返回该主题的完整配方（`theme`，以及可选的 `pages` / `motif`），不再附带全量 `themes` 目录；只有不传 `theme_id` 时才返回主题目录。`motif_id` 与 `page_types` 不能同时传。

### 生成式装饰纹样

装饰不再只有圆、线和长方形。`ppt_themes(theme_id, motif_id=...)` 按主题配色生成 17 类自包含 SVG，返回 `svg_base`（浅色组）与 `svg_inverse`（反色组）：

同心圆 / concentric circles · 半调波点 / halftone dots · HUD 线条 / HUD lines · 刻度圆 / tick circle · 条形码 / barcode · 波浪纹理 / wave texture · 重复线条 / repeating lines · 点阵 / dot matrix · 多边形网格 / polygon mesh · 等高线 / contour lines · 常见图形 / common shapes · 嵌套多边形 / nested polygons · 经纬球 / wireframe globe · 方形网格 / square grid · 射线 / radial rays · 棋盘格 / checkerboard · 警示条纹 / hazard stripe

生成原理与参考纹样工具一致：**确定性几何 + 主题调色板 + 可缩放 SVG**，不是随机贴图。每个纹样只使用 `circle / line / rect / path / polygon`，不含 filter、mask、pattern、foreignObject、script 或外链，因此能通过 HTML 白名单、进入 PPTX 时仍是矢量图形。每页最多一个纹样，放在角落、边缘或背景层，不压正文；一套 deck 2–3 页即可。

新增的两个纹样：`checkerboard`（棋盘格，640×360，40px 格距，每 29 个填充格有一个确定性的强调格）与 `hazard-stripe`（警示条纹，640×360，45° 斜线、56px 间距，每 5 条有 1 条强调色条纹），都只由 `rect` / `line` 构成，可安全进入 PPTX。

`ppt_outline` 带上 `theme_id` 后会做一致性校验，任何偏离都以告警列出，而不是静默通过：

- `THEME_PALETTE_DRIFT`：出现了主题未定义的颜色
- `THEME_ACCENT_REPLACED`：换掉了主题强调色
- `THEME_TYPOGRAPHY_REPLACED`：换掉了主题字体角色
- `THEME_ACCENT_DRIFT` / `THEME_FONT_DRIFT`：某页 `style.accent` 或 `style.font` 不在主题内
- `THEME_PLAN_MISSING`：选了主题却没给 `art_direction`，主题无从生效

### 配色来源与品牌色

13 套主题覆盖常见商务与创意场景；要走客户品牌规范时，用 `browser_visit` 读取公开的品牌规范页取色，再按同一套纪律自建主题：正文与强调色对每一层底色都要 ≥4.5:1，深色页准备一个独立的反色强调色。`ppt_themes` 的返回值里带着这套规则，可以直接照着做。

### 设计约束（主题配方遵守，HTML 也必须遵守）

- 画布 1280×720，页边距水平 72px / 垂直 64px，内容区 1136×592，12 栏、列间距 24px，圆角只用 4 / 8 / 12px
- 字号层级：封面主标题 72px、页标题 44px、小节标题 32px、导语 26px、正文 24px、辅助 16px、指标数字 88px、代码 17px
- 排印：标题按 `type_treatment.display_tracking` 收紧字距，标签全大写并拉开到 `label_tracking`，正文受 `measure` 约束；同一页最多两种字族
- 海报页：封面、章节、引用、结束页必须执行 `ppt_themes` 返回的 `poster_move`，一套 deck 至少两种不同 move；正文页保持安静，不要把每页都做成「标题+方块」
- 装饰是封闭集合：1px / 2px 边框、圆角、色阶差、opacity、z-index、字号对比、栅格对齐、纯色或主题返回的 `linear-gradient` 背景
- 渐变是稀缺资源：只允许用 `ppt_themes` 为当前页返回的那一条，只出现在封面/章节/引用/结束页，每套 deck 最多 2 页，并且必须同时写与首个色标一致的 `background-color` 降级
- 页面底色写在 `.ppt-slide` 上，纯色与原生线性渐变都会进入 PPTX；不要用铺满整页的 `shape` 伪装底色
- 规则线（1px / 2px）与任何文字基线至少留 24px，永远不要穿过标题或副标题
- 文字旋转只允许纯 `rotate`（±8°、原点居中、不能缩放/斜切/平移），只用在短标签或单词上，整套 deck ≤ 2 处；它会以原生旋转进入 PPTX，预览与产物一致
- 允许 0.06–0.18 的低透明度中英文叠字作为背景层（真实文本、z-index 低于标题、每页最多一组），PPTX 中保留为可编辑文字
- 生成式纹样每页最多一个，放在角落/边缘/背景层，不压正文；用 `ppt_themes(theme_id, motif_id=...)` 返回的 SVG，不要手写复杂 SVG，一套 deck 2–3 页即可
- 投影（`box-shadow`）、`filter`、`clip-path`、`content` 一律禁止——立体感靠边框与色阶，这样 HTML 预览与 PPTX 产物才不会出现保真断层
- Refactoring UI 法则（机器可检部分）：一页最多 3 种文字色，层级用字重与颜色建立、不靠加装饰；一页最多 6 种字号、2 种字族（这两项为插件约定）；≤26px 的文字字重不低于 400
- 彩色底上不用灰字，也不用「白色 + 降透明度」凑弱化：按底色色相重新挑一个颜色，对比度至少 4.5:1（大字 3:1）；近白的纸色/近黑的墨色不算「彩色底」
- 正文每行 45–75 个拉丁字符（约 20–35 个中文字符），机器告警线放宽到 90 / 50 字符；多行正文行高 ≥1.3×；组与组之间的间距必须大于组内间距；全大写标签（≤20px）字距 ≥0.02em
- 以上 9 条规则由 `html_create` 对逐页回渲结果实算，违规以 `RUI_*` 出现在 `design_findings` / `warnings` 里，`strict_design` 下直接校验失败；另有 3 条人工判断项进 `visual-review.json` 的审稿清单。阈值与判定边界见 [设计法则层](docs/design-rules.md)

### Art Direction 的 HTML 契约（data-art-*）

`html_create` 会按 `design-plan.json` 校验每一页的 Art Direction 标记，缺失或写错会直接校验失败：

- **页面级属性**：`.ppt-slide` 上的 `data-art-composition`、`data-art-density`、`data-art-background` 必须与计划页一致。
- **视觉锚点**：计划有锚点时，`data-art-role="visual-anchor"` 必须恰好 1 个；计划 `kind: none` 时不能有。锚点必须是**文本叶**，面积按元素盒（`getBoundingClientRect`）计算，用元素盒满足计划的 `min_area_ratio`，不足时给出 `ART_VISUAL_ANCHOR_TOO_SMALL` 告警。
- **框**：`data-art-role="frame"` 的数量须符合 `frame_policy`（`none` 0 个、`single` 至多 1 个、`grouped` 至少 2 个；`grouped` 不足时给 `ART_GROUPED_FRAMES_NOT_REALIZED` 告警）。
- **`data-art-on` 是显式底色声明，不是开关**：写在文本叶上，取值为 `#RRGGBB` / `#RGB`，或同页某个 `data-ppt-id`（借用该元素祖先链上的实色底）。
- **对比度 / 灰字检测的“底”**：文字叶下方实际绘制在它下面的实色兄弟层或背景层会被识别为底色（按 z-index 与 DOM 顺序取最上层，嵌套包裹层里的填充也算；背景图渐变与 `opacity < 0.2` 的幽灵装饰不参与）；`data-art-on` 可显式覆盖。
- **版式重复检测**：相邻页 4×4 占用剪影（`ART_SILHOUETTE_REPEATED`）会排除 `opacity < 0.2` 的幽灵层、`data-art-role="frame"` 的框，以及覆盖 ≥90% 页面的背景图 / 满版 `svg` 纹样，避免页面装饰被误判为版式重复。

## 放映动效与字体

### 文字动画

`ppt_create` 接受可选的 `effects` 参数，为每一页声明放映效果。转场与入场动画都在 pptxgenjs 写出包之后、原子提交之前注入，只改写 `ppt/slides/slideN.xml`，其余部件逐字节保持原样；某一页没有声明动效就完全不动。

```jsonc
{
  "page": 1,
  "transition": { "type": "fade", "speed": "slow" },
  "animations": [
    { "target": "title-1", "effect": "fly-in", "direction": "up", "duration_ms": 600 },
    { "target": "body-1", "effect": "fade", "by_paragraph": true, "start": "after-previous" }
  ]
}
```

- `target` 是 IR 里的元素 id，也就是 PPTX 中该形状的名字。
- 入场效果共 29 种：`appear`、`flash-once`、`fade`、`dissolve`、`wedge`、`wipe`、`blinds`、`checkerboard`、`random-bars`、`box`、`circle`、`diamond`、`plus`、`split`、`strips`、`wheel`、`zoom`、`fly-in`、`crawl`、`peek`、`stretch`、`swivel`、`spiral`、`bounce`、`credits`、`float-in`、`grow-turn`、`rise-up`、`unfold`。
- 其中 `zoom`、`fly-in`、`crawl`、`peek`、`stretch`、`swivel`、`spiral`、`bounce`、`credits`、`float-in`、`grow-turn`、`rise-up`、`unfold` 属于**位移与缩放类**效果，文字会真正移动，而不只是显隐切换。
- `direction` 仅对渲染方向的效果有效：`wipe`、`fly-in`、`crawl`、`peek`、`blinds`、`checkerboard`、`random-bars`、`box`、`circle`、`diamond`、`plus`、`stretch`、`swivel`。
- `start` 取 `on-click`（默认）、`with-previous` 或 `after-previous`；一页的第一个动画总是开启一个点击步。
- 每页最多 24 条动画，同一元素在同一构建单位下只能出现一次；`by_paragraph` 会让它按段落逐条播放。

内部实现不靠规范散文，而以 PowerPoint 实际写出的时间线为准：`presetID` 的编号空间按 `presetClass` 划分，`presetSubtype` 是方向位掩码（`1`=上、`2`=右、`4`=下、`8`=左、`16`=入场、`32`=出场），真正决定渲染的是 `p:animEffect` 的 filter 与 `p:anim` 的初末值。

### 字体：自由选择与安装

`ppt_fonts` 有两个取样范围：

- `scope=registry`（默认）：插件内置的推荐字体表，并按角色给出确定性推荐。
- `scope=installed`：**本机实际安装的全部字体面**，每一项都带 PANOSE、pitch/family 字节、charset、字重、字形数、拉丁与中日韩覆盖（CJK 覆盖按 U+3400–U+9FFF 统计），以及字体自身的嵌入许可位（`fs_type` / `embeddable`）。单次默认最多返回 200 个字体面，可用 `limit` 调到 2000，被截断时返回 `warnings`。

`ppt_outline` 的 `title_font` / `body_font` 因此不再受内置表限制：**任何本机已安装的字体家族都可以直接指定**（支持族名、PostScript 名与字重/样式后缀；只有当请求的家族不在内置表里时，插件才会扫描系统字体目录并读取字体文件，因此常见路径没有额外开销）。`html_create` 也接受注册表内或本机已安装的字体族；如果 HTML 声明的主字体在本机未安装，会抛 `PPT_DEPENDENCY_MISSING`。

把磁盘上的字体文件装进当前用户字体目录，之后就能在稿件里直接引用：

```jsonc
{ "scope": "installed", "install_path": "assets/fonts/BrandSans.ttf", "dry_run": true }
```

- 安装是**用户级**的，不需要管理员权限：Windows 写入 `%LOCALAPPDATA%\Microsoft\Windows\Fonts` 并登记 `HKCU` 下的字体项，macOS 写入 `~/Library/Fonts`，Linux 写入 `~/.local/share/fonts` 并尽力刷新 `fc-cache`。
- 先跑 `dry_run: true`，只会计算目标路径与家族名，不落盘、不写注册表。
- 返回值带 `uninstall_hint`，便于手工卸载。

`ppt_fonts` 默认只读查询；只有传入 `install_path` 且未设 `dry_run: true` 时才会写盘（Windows 还会写 `HKCU` 注册表）。`install_path` 接受工作区相对路径，或位于工作区内的绝对路径（工作区外的路径会被拒绝）的 `.ttf` / `.otf` / `.ttc`，结果在 `installed_font` 字段里返回。

关于把字体**嵌进 PPTX 文件本身**：PowerPoint 的原生嵌入部件（`ppt/fonts/*.fntdata`）是 EOT 容器，内部为 MicroType Express 压缩的 TrueType 数据，本插件不生成该格式。需要跨机器保真时，请用 `ppt_fonts` 把字体装到目标机器，或随产物分发字体文件后在目标机器安装。

## SVG 车道：矢量稿直接变原生形状

两种设计源共用可编辑 PPTX 写入器与 OOXML 校验：HTML 用于常规汇报和定制版式，SVG 用于自由路径、形状内渐变、虚线和箭头。

`deck.svg` 的最小形态：

```xml
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">
  <defs>
    <linearGradient id="hero" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="#0B1B33"/><stop offset="1" stop-color="#1E4B8F"/>
    </linearGradient>
  </defs>
  <g data-page="1" data-background="#081120">
    <rect x="72" y="64" width="520" height="300" rx="12" fill="url(#hero)"/>
    <path d="M 760 420 L 900 480 L 1040 420" fill="none" stroke="#FFFFFF" stroke-width="4" data-tail="triangle"/>
    <text x="72" y="470" font-family="Liter" font-size="44" font-weight="700" fill="#FFFFFF">矢量标题</text>
  </g>
</svg>
```

页数必须与 `outline.json` 一致；不支持的图元（`filter`/`mask`/`clipPath`/`pattern`/`use`/`marker`）会带页号与元素 id 报错，而不是静默丢层。完整契约、映射表、诊断码与已知边界见 **[SVG 车道](docs/svg-lane.md)**，调查笔记见 **[ppt-master 实现调查](docs/ppt-master-notes.md)**。

## 改稿：原地编辑元素，或只改当页

"把第 3 页的转化率改成 42%" 过去意味着重跑整份：`ppt_outline` 全覆盖 + `ppt_create` 重排全部页面，连你昨晚在 PowerPoint 里手工挪过的那页一起覆盖。

`ppt_update` 现在有两种更新方式。**文字、颜色、位置/尺寸的微调优先用 `element_edits` 原地编辑**；只有结构改版（增删元素、重排版式、改页数）才走整页重排。

### 方式一：`element_edits` 原地编辑现有 PPTX 元素（推荐做微调）

```jsonc
ppt_update({
  pptx_path: "ppt-output/<topic>/deck.pptx",
  element_edits: [
    { page: 3, id: "kpi-value", text: "42%" },
    { page: 3, id: "headline", replace: { find: "转化率", with: "成交率", all: false } },
    { page: 3, id: "panel-1", fill: "#0A0A0A", text_color: "#F2F0E8" },
    { page: 3, id: "headline", x: 80, y: 64, w: 900, h: 120 }
  ]
})
```

- 每条 edit 用 `page`（1-based）与 `id`（PPTX 形状名，也就是 IR 元素 id / `data-ppt-id`）定位；可同时给多个字段。**只匹配 `p:spTree` 的直接子级顶层 `<p:sp>` 形状**：`p:grpSp` 组内子形状不支持（其坐标属于组的 `chOff` / `chExt`，不是 1280×720 画布），按组内子形状名定位会报 `PPT_UPDATE_ELEMENT_NOT_FOUND`。
- `text` 替换整段文字（保留首个段落 / 首个 run 的格式，`\n` 分段）；`replace` 做字面替换 `{find, with, all?}`（可跨 run 匹配，`all` 默认 false 只换第一处；替换文本继承匹配起点所在 run 的格式）；`fill` 设 `#RRGGBB`，或用字符串 `"none"` 去掉填充（工具 schema 只接受这两种字符串，不能传 `null`）；`text_color` 重设文本体里所有 run 与段末 run 属性的颜色；`x` / `y` / `w` / `h` 按 1280×720 画布像素换算（1px = 9525 EMU）。
- **不重建参考稿**：直接改现有包，只有 XML 真正变化的幻灯片会被重写，其余页、母版、主题、媒体与你在 PowerPoint 里的手改逐字节保留。
- 与 `pages`、`html_path`、`svg_path`、`effects` 互斥；`outline_path` 可省略（省略时若 PPTX 同目录有 `outline.json` 会自动读取并校验页码，没有也继续）。
- 返回 `mode: "element-edit"`、`updated_pages`、`unchanged_pages`、`edits_applied`、`warnings`；`deck-patch.json` 记录 `source: "element-edit"`、`changes: [{page, id, fields}]` 与告警。`report.json` 会重算结构层；`visual-review.json` **不会被重置**（只刷新 `visual-review.template.json`），改动后仍需重新回渲审稿。
- 找不到指定顶层形状（含只存在于组内的子形状名）抛 `PPT_UPDATE_ELEMENT_NOT_FOUND`；元素没有文本体、`replace` 没找到文本、没有可着色的 run 等会记入 `warnings` 而不是失败；无实际改动时包字节不变（`edits_applied: 0`）。

### 方式二：`pages` + 修订后的设计源（结构改版）

```
同步 outline.json 和原设计稿第 3 页 → 验证设计稿 → ppt_update(pages=[3], html_path=...) 或传 svg_path
```

`ppt_update` 用**同一个确定性写入器**按改后的内容重排这几页，只把这些页的 OOXML 拼回现有文件：

| 拼回的部件 | 处理 |
| :--- | :--- |
| `ppt/slides/slideN.xml` | 用新页面替换 |
| `ppt/slides/_rels/slideN.xml.rels` | 跟着替换，图片引用重指向 |
| `ppt/notesSlides/notesSlideN.xml` | 跟着替换（备注与页面同源） |
| `ppt/notesSlides/_rels/notesSlideN.xml.rels` | 跟着替换，备注页的媒体引用同样重指向 |
| `ppt/media/*` | 新图按内容哈希去重后加入；不再被任何页引用的旧图剪掉 |
| 其它所有部件 | **字节不变**，包括未改页、母版、主题、你在 PowerPoint 里的手改 |

结果里直接给出 `mode`（`patch` / `full`）、`updated_pages`、`unchanged_pages`、媒体增删，并写 `deck-patch.json`（逐页改前/改后 SHA-256）——"只改了第 3 页"是可以被核对的，不是口头承诺。整页替换会重写该页，**可能丢失该页在 PowerPoint 里的手改**；只改文字 / 颜色 / 位置时优先用 `element_edits`。

三条边界：

1. **页数不能就地增减**：outline 页数与稿件不一致时整份重建，结果标 `mode=full` 并在 `warnings` 里说明（插入/删除页属于重排，不是改稿）。
2. **修订沿用原设计源**：HTML 修改后重新调用 `html_create` 更新预览；SVG 修改后传入 `svg_path`。仅保留旧大纲的历史稿需先补做设计源。
3. 修订后 `report.json` 重算结构层并绑定新稿；需要重新回渲和审稿，旧报告或旧预览不能给新稿定稿（改稿只刷新 `visual-review.template.json`，不会清掉你已写的 `visual-review.json`）。

如果按页拼出的包没有通过结构校验，`ppt_update` 会拒绝这次 patch 并退回整份重建（`mode=full`），在 `warnings` 里写明原因——调用方仍会拿到一份有效 PPTX，而不是硬失败。

## 视觉审稿文件：从模板起步

`ppt_create`、`ppt_image(refresh_quality=true)` 与 `ppt_update` 都会在工件目录写出或刷新 `visual-review.template.json`（`status: "not_performed"`，带 checklist、空的 `reviewed_assets` 与 `findings`）。把它复制为 `visual-review.json` 后填写：

| 字段 | 要求 |
| :--- | :--- |
| `version` | 固定 `1` |
| `status` | `passed` / `failed` / `not_available`（`not_performed` 表示尚未完成，finalize 会拒绝并在错误里列出合法枚举） |
| `checklist` | 字符串数组，每条 1–500 字符，最多 120 条（基础检查 + 设计探针 + 逐页 Art Direction 项） |
| `reviewed_assets` | 工作区相对路径数组，最多 200 条，路径必须真实存在；`passed` 时必须非空并覆盖 `report.json` 的 `artifacts.contact_sheets` 与 `artifacts.high_risk_previews` 全部路径 |
| `findings` | `{page?, severity: "warning" \| "error", message}` 数组，最多 500 条；`passed` 时不能含 `error` |
| `completed_at` | 可选，带时区的 ISO 时间 |

`status: "passed"` 的额外条件：`report.json` 的 `render_status === "passed"`（当前稿有可用回渲）、`reviewed_assets` 非空且覆盖 `artifacts.contact_sheets` 与 `artifacts.high_risk_previews` 全部路径、`findings` 不含 `error`。

`ppt_create(finalize_visual_review=true)` 校验失败时，错误信息会重述完整 schema 与 `status` 枚举，方便直接照改；它只校验审稿并重算四层，不重建 PPTX，因此与非空 `effects` 互斥。HTML 车道的 `ppt_create` 与 `ppt_image(refresh_quality=true)` 会写出起步的 `visual-review.json`（`status` 为 `not_performed` / `not_available`）；重置前若已有 `visual-review.json` 且不是模板占位（`status: "not_performed"` 且 `reviewed_assets` / `findings` 为空），会先归档为 `visual-review.previous.json`。SVG 车道出稿与 `ppt_update` 的结构层检查只刷新模板和 `report.json`，不写也不重置你已写的 `visual-review.json`。

## Office 文档车道：和 PPT 一起交付附件

一场汇报很少只有一份 PPTX：通常还要一份讲稿（.docx）、一张口径对照表（.xlsx），或者需要先读懂客户给的旧 PPTX。这些能力由 **`dsh-office-tools`** 提供，本插件不重复实现，而是把它们纳入 PPT 模式的**允许面**——宿主挂了那个 bundle，PPT 模式里就同时出现 7 项文档工具：

| 工具 | 作用 |
| :--- | :--- |
| `word_create` / `word_read` / `word_update` | 写、读、追加 Word：讲稿、评审意见、逐页备注的正式稿 |
| `excel_create` / `excel_read` / `excel_update` | 写、读、改 Excel：数据表、口径对照、预算与清单 |
| `ppt_read` | 读已有 PPTX 的段落、表格、备注、图片说明与逐元素英寸几何，返回文字线框；**只读、不渲染** |

**为什么是「继承」而不是「内置」**：DSH 的工具注册表一个作用域一张表，**同层**重复注册同名工具会直接失败（`tool "ppt_create" is already registered in this scope`），而**作用域注册会遮蔽全局同名工具**。所以组合方式是：

- `dsh-office-tools` 照旧由 profile 全局挂载，标准模式仍有完整的 8 项 Office 工具；
- PPT 模式的预设**不**挂第二份 office 工具，只把它们列进允许面（`PPT_OFFICE_TOOL_NAMES` / `PPT_MODE_TOOL_NAMES`）；
- `ppt_create` 在 PPT 模式里被本插件的出稿管线遮蔽——**出稿仍然只有一条路径**，不会出现两套 PPTX 生成器打架；office 的写入器只在其它预设里可用。

合并前这两半为什么没接上，取决于**组合顺序**（预设是在其行注册时就即时挂载的，而 deny 列表是那一刻全局视图的快照）：

| office bundle 的位置 | 现象 |
| :--- | :--- |
| 在本插件之后（本机 desktop profile 就是这样，`dsh-office-tools` 排在 bundles 末尾） | 工具一直可见可调，但审计把它们记成「外来工具」：每次 `tools/change` 一条警告，`tools` 启动诊断判 `failed` |
| 在本插件之前 | 进了 deny 列表被剪掉；deny 是按名字生效的，之后再注册同名工具也一直被拒 |

两种现象在把车道纳入允许面之后都消失了。

启用方式：把 `dsh-office-tools` 挂进 profile 的 `dsh.profile.bundles`（如 `github:kw78/dsh-office-tools`）即可。**它自带的 `enablePptTools` 必须保持 `true`**：`ppt_read` 与 `ppt_create` 是同一个注册函数里的两项，关掉它虽然能避开与 `ppt_create` 的争名，但会连 `ppt_read` 一起消失，车道变成 `partial (6/7)`。dsh-office-tools 自己的 README 建议「与专门的 PPT 插件共存时设成 false」，那是对没有作用域遮蔽的旧版 DSH 的说法，在本插件 + DSH 0.4 下不需要。

缺席时（例如 headless 只挂 dsh-ppt）没有文档车道，启动诊断写 `office document lane not mounted (no dsh-office-tools in this composition)`，状态仍是 ready；只挂了一半时写 `partial (n/7; missing …)`，`tools` 诊断降为 `degraded` 并在日志里点名缺失项。

两条要知道的边界：

1. 车道成员是**按名字**认的（注册表不暴露工具归属）。这七个名字从此不再可能出现在「外来工具」告警里，别的插件注册同名工具也会被当成车道；上游改名或改语义时车道会静默变 partial，只能靠上面的 `degraded` 和日志发现。profile 里 `dsh-office-tools` **没有 pin 到具体 commit**，升级上游属于这一栏的风险。
2. `ppt_read` 返回的是**文字与几何**，不是渲染证据——视觉判断仍以 `ppt_image` 生成的 PNG 为准；`ppt_read` 也永远不能改文件。

---

## 使用场景

| 场景分类 | 提示词示例 |
| :--- | :--- |
| 📊 **业务复盘 / 述职报告** | *"制作一份 6 页的 Q3 电商运营复盘 PPT，重点突出 GMV 增长、转化漏斗分析及下季度策略"* |
| 💼 **商业计划 / 方案提案** | *"为客户撰写一份关于企业私有化 AI 知识库的解决方案 PPT，8 页，商务科技风"* |
| 📢 **产品发布 / 功能推介** | *"围绕新上线的移动端应用设计一份产品发布宣讲 PPT，突出核心卖点与用户体验升级"* |
| 🎓 **培训分享 / 团队规范** | *"制作一份 5 页的敏捷开发入门与团队协作规范分享 PPT，风格轻松明快、条理清晰"* |

## 产物说明

每次任务完成后，系统会在 `ppt-output/` 目录下生成独立的项目文件夹：

- 📄 **`deck.pptx`**：最终生成的原生 PPT 文件，直接双击用 PowerPoint / Keynote / WPS 打开即可放映或自由编辑。
- 🧾 **`outline.json` / `design-plan.json` / `deck.html`（或 `deck.svg`）**：内容计划、Art Direction 与可回改的设计源。
- 📊 **`report.json`**：机器质量报告（结构、回渲、自动视觉、模型审稿四层）；**`visual-review.template.json`** 是审稿起步模板，**`visual-review.json`** 是填好的审稿结论（被 HTML 车道重置前的上一份非模板审稿归档为 **`visual-review.previous.json`**）；**`deck-patch.json`** 记录改稿模式、页码与改动明细。
- 🖼️ **`preview/`**：各页面的高清截图预览，方便在手机、群聊或文档中快速预览与确认效果。
- 📁 **`assets/`**：PPT 中使用的图片素材与高清图表文件，并附带合规版权来源清单。

## 多 Agent 协作流程

一份 PPT 也可以由多个 agent 分工完成：一个搜图、一个找材料、一个出框架（大纲 + Art Direction）、主 agent 整合并交付。插件只提供固定的 23 项核心工具（宿主挂载 `dsh-office-tools` 时再加 7 项 Office 文档工具）与一套强校验的工件契约，分工由会话层编排。PPT 模式的工具面是锁定的：继承自宿主但不在允许面内的工具会被 deny，后续由其他插件挂载的外来工具也会在审计时被动态 deny 并记录告警（`run_code` 是宿主 PTC 传输，不在审计范围内）；Office 文档车道是唯一的可选允许面。

- 🔍 **搜图 agent**：只往候选池写图片候选，不碰工件目录。搜索与落盘是两件事，冻结素材是主 agent 的活。
- 📚 **材料 agent**：只写带来源的研究笔记与结构化数据点。
- 🧭 **框架 agent**：只产出大纲与 Art Direction 载荷，不生成任何成品文件。
- 🎯 **主 agent**：统一管理大纲、素材和设计稿，完成出稿与成品审稿；其他角色可以并行整理资料和素材。

角色输入输出、写入边界（谁写 `outline.json`、谁写 `deck.html`、谁只产出候选清单）、依赖顺序与失败降级路径（含「图源不可用 → 退回零外链纯矢量设计」的真实案例）见 **[多 Agent 协作流程](docs/agent-workflow.md)**。

## 常见问题

<details>
<summary><b>Q: 生成的 PPT 在我的 Office / WPS 里打开会排版错乱吗？</b></summary>
插件只使用当前机器已安装的字体（注册表推荐 + 本机字体清单），并在 `ppt_outline` / `html_create` 阶段按本机实际安装情况做确定性替换与校验；但它**不会把字体嵌入 PPTX**。换一台没有这些字体的机器打开时，PowerPoint / Keynote / WPS 会用本机字体替代，版式可能变化。需要跨机器保真时，请用 `ppt_fonts(install_path=...)` 在目标机器安装字体，或随产物分发字体文件后安装。
</details>

<details>
<summary><b>Q: 可以把生成的 PPT 导出为 PDF 或直接全屏演示吗？</b></summary>
当然可以！生成的 <code>.pptx</code> 为标准演示文稿格式，支持在 PowerPoint、Keynote 或 WPS 中直接进入演讲者模式放映，或一键导出为 PDF / 演讲备注。
</details>

<details>
<summary><b>Q: 如果对生成的部分页面不满意，该如何调整？</b></summary>
有两种便捷方式：
1. **直接对话修改**：在会话中告诉 AI 调整意见（如“把第 3 页的标题改成……”或“第 3 页换成柱状图对比”）；只改文字、颜色、位置/尺寸时插件会用 `ppt_update(element_edits=[...])` 原地编辑并保留其它页与手改，结构改版才整页重排；
2. **本地自由编辑**：直接打开 <code>deck.pptx</code>，像普通 PPT 一样随意修改文字、替换图片或移动排版位置。
</details>

## 参考项目与致谢

本插件不是从零手搓：下表只列**真正进入产物**的第三方项目与被直接沿用的公开资料（在 `src/` 里可逐一核对），没列出的就是没用。

### 运行时依赖（确实在被 import）

| 项目 | 版本 | 在本插件里的作用 |
| --- | --- | --- |
| [PptxGenJS](https://github.com/gitbrent/PptxGenJS) | `4.0.1` | 生成原生可编辑 PPTX 的主引擎（文字 / 形状 / 图表 / 表格）；入场动画与转场在它写出包之后按 XML 级注入 |
| [fflate](https://github.com/101arrowz/fflate) | `0.8.3` | PPTX 包（zip）的解包与重写、deflate 压缩 |
| [fontkit](https://github.com/foliojs/fontkit) | `2.0.4` | 本机字体枚举、PANOSE / 字距族 / 嵌入许可解析 |
| [happy-dom](https://github.com/capricorn86/happy-dom) | `20.0.11` | HTML 幻灯片校验用的 DOM 实现；按需 `import()`，不让宿主启动变重 |
| [playwright-core](https://github.com/microsoft/playwright) | `1.62.1` | 只读研究页的浏览 / 点击 / 滚动与截图 |
| [sharp](https://github.com/lovell/sharp) | `^0.35.3`（必需 peer，复用 DSH 宿主单例） | 图像处理与规格化 |
| [zod](https://github.com/colinhacks/zod) / [schemastery](https://github.com/shigma/schemastery) | `4.4.3` / `3.18.0` | 工件契约与插件配置的 schema 校验 |

> 第三方依赖各自保留原始许可（PptxGenJS / fflate / fontkit / happy-dom / zod 为 MIT，playwright 与 sharp 为 Apache-2.0）；本仓库不复制、不分发它们的源码，只以依赖形式引用。

### 外部程序（非代码依赖，按平台回退）

| 来源 | 作用 |
| --- | --- |
| Microsoft PowerPoint / Apple Keynote | 高保真回渲与逐页视觉审稿的主后端 |
| LibreOffice（Windows / Linux 回退时另需 Poppler `pdftoppm`） | 跨平台回渲兜底 |
| Python 3（本机解释器，受 DSH sandbox 与超时约束） | 数据图表与图像分析 |
| Openverse、Wikimedia Commons | `image_search` 的免版权配图主源与兜底源 |

### 被直接沿用的公开设计资料

| 来源 | 用途 |
| --- | --- |
| IBM Carbon、Tailwind CSS、Radix Colors、Microsoft Fluent 2 的公开色板；Color Hunt 与 uiGradients 的公开配色/渐变 | 13 套内置主题的取色、渐变与排印依据 |
| WCAG 2.1 AA（≥4.5:1） | 每层底色 × 正文 / 强调色对比度的实算校验标准 |

### 宿主 SDK

`@deepseek-ai/*`（`cordis`、`dsh-agent-preset-registry`、`dsh-agent-preset`、`dsh-sandbox`、`dsh-subprocess`、`dsh-tools`、`dsh-tool-registry-native` 等）是 DeepSeek Harness 的宿主契约，以 `peerDependencies` 声明（DSH 包 `^0.4.0-alpha.1`，`@deepseek-ai/cordis` 为 `^4.2.2-alpha.3`），不随本插件分发；兼容性由 `engines.dsh`（`^0.4.0-alpha.1`）判定。

## 开发与测试

```bash
pnpm install
pnpm run typecheck        # tsc --noEmit
pnpm run test:unit        # 默认 pnpm test 同此：只跑 tests/unit 与 tests/contract
pnpm run test:integration # 真实子进程 / 浏览器 / OOXML / 渲染器集成测试（依赖本机环境）
pnpm run build            # 生成 lib/（lib/ 随仓库提交，供 git 直装免构建）
pnpm run test:e2e         # 针对已构建 lib/ 的冒烟测试，并用真实 DSH launcher 验证 bundle 组合（需先 build）
pnpm run test:all         # 全部测试（unit + contract + integration + e2e）
pnpm run pack:check       # npm pack --dry-run，确认 README 引用的 docs/ 与 assets/ 都进包
```

CI（`.github/workflows/ci.yml`）按顺序执行 typecheck → `test:unit` → build → 检查 `lib/` 与全新构建一致 → `test:e2e` → `pack:check`；如果改了 `src/` 请一并 `pnpm run build` 并提交 `lib/`，否则 CI 的 `git status --porcelain -- lib` 检查会失败。

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。

本项目源自 [yejiming/dsh-ppt](https://github.com/yejiming/dsh-ppt)：原始著作权归原作者所有，本项目自 0.4.0 起以独立项目发布，修改同样以 MIT 发布。内置主题的色值取自 IBM Carbon / Tailwind CSS / Radix Colors / Microsoft Fluent 2 的公开色板；第三方运行时依赖各自保留原始许可（见[参考项目与致谢](#参考项目与致谢)）。
