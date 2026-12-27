# DSH PPT · Turn Ideas into Editable Presentations

[中文](README.md) | **English**

<p align="center">
  <img src="assets/banner.jpeg" alt="DSH PPT Banner" width="100%">
</p>

<p align="center">
  <img src="https://img.shields.io/github/stars/mifeixiong/dsh-ppt?style=flat-square" alt="Stars">
  &nbsp;
  <img src="https://img.shields.io/badge/license-MIT-blue?style=flat-square" alt="License">
</p>
<p align="center">
  <strong>An AI Presentation Assistant for Professionals Powered by DeepSeek Harness</strong><br>
  <em>One-prompt generation · Native editable PPTX · Smart layout & palette · Free commercial images · Auto data charts · AI visual quality review</em>
</p>

<p align="center">

[Highlights](#highlights) · [Quick Start](#quick-start) · [Dependencies and requirements](#dependencies-and-requirements) · [Built-in theme library](#built-in-theme-library) · [Motion and fonts](#motion-and-fonts) · [Use Cases](#use-cases) · [Output Files](#output-files) · [Multi-Agent Workflow](#multi-agent-workflow) · [FAQ](#faq) · [Reference projects](#reference-projects-and-credits) · [License](#license)

</p>

## About this project

> **DSH PPT is an independent open-source project maintained at [mifeixiong/dsh-ppt](https://github.com/mifeixiong/dsh-ppt).**
>
> The project originated from [yejiming/dsh-ppt](https://github.com/yejiming/dsh-ppt) (MIT); the original copyright remains with its author. Starting with 0.4.0 it ships as its own repository with its own package name and plugin id — it is no longer part of the original repository's fork network, and it neither syncs with nor sends pull requests to that repository.
>
> Package name `@mifeixiong/dsh-ppt`, plugin id `io.github.mifeixiong.dsh-ppt`: `repository` / `homepage` / `bugs` / `dsh.install` in `package.json`, `id` / `source.repository` in `dsh-plugin.json`, and the header in `src/index.ts` / the built `lib/index.mjs` all point at this project. It is not published to npm yet; install it from GitHub.

## Highlights

Tired of spending hours searching for templates, aligning text boxes, and tweaking layouts? Most AI PPT tools either output flattened, uneditable image slides or rigid, generic templates.

**DSH PPT brings presentation making back to what matters — your content:**

- **Full authoring workflow by default**: plan with `ppt_outline`, validate the slide design with `html_create`, export editable PowerPoint with `ppt_create`, and review the rendered deck. Use an authored SVG for freeform vector artwork.
- ✏️ **Revise one page — or edit one element in place**: `ppt_update(element_edits=[...])` edits text, colour, fill and position/size of existing PPTX elements directly (no reference deck is rebuilt; only the slides whose XML actually changed are rewritten, and your hand edits plus untouched pages keep their exact bytes; `mode=element-edit`). For structural changes, `ppt_update(pages=[...])` re-lays out only the pages you edited and splices their OOXML into the existing deck. `deck-patch.json` records the evidence; a page-count change falls back to a full rebuild (`mode=full`).
- 🧩 **SVG lane: vector art becomes native shapes**: hand `ppt_create` a constrained SVG (`<path>`, `<polygon>`, `<rect rx>`, gradients, dashes, arrowheads, text, images) and every leaf is translated into DrawingML — freeforms become `custGeom`, gradients become in-shape `gradFill`, arrowheads become `headEnd`/`tailEnd`, and text is placed from its authored baseline using real font metrics. No browser, no rasterising, and the result stays editable in PowerPoint. Format, contract and limits: [docs/svg-lane.md](docs/svg-lane.md) (Chinese).
- 📝 **Truly Native & Editable**: Generates standard `.pptx` files rather than whole-page images. Texts, shapes, and charts can be freely edited and adjusted in Microsoft PowerPoint, Apple Keynote, or WPS.
- 🎨 **Professional Aesthetics & Layouts**: No more cookie-cutter templates. AI intelligently tailors color schemes, typography hierarchies, and page compositions for a polished business look.
- 🎭 **13 Built-in Themes**: Each theme is a verified design recipe — colours drawn from IBM Carbon, Tailwind, Radix and Microsoft Fluent 2, gradients adapted from curated Color Hunt and uiGradients palettes, font roles drawn from the plugin's approved registry with the final fonts resolved or deterministically substituted by `ppt_outline` against what is installed on this machine, plus motion rhythm, type treatment, signature device, anti-patterns and per-page layout notes. A library of 17 generative SVG motifs (concentric circles, halftone, HUD, tick circle, barcode, waves, dot matrix, polygon mesh, contours, wireframe globe, rays, checkerboard, hazard stripe and more) renders in the theme palette on demand. Techwear Signal (`techwear-signal`) is the industrial three-layer overprint: paper-white grid and registration crosses at L1, signal-yellow slabs with duotone photos and halftone or checkerboard bands at L2, cropped mega titles and coordinate micro-labels at L3. Pick one with `ppt_themes`; every palette and gradient is checked against WCAG AA (≥4.5:1) by machine, and the page ground (including native gradients) survives into the PPTX.
- 📈 **Smart Charts & Curated Visuals**: Automatically searches for royalty-free commercial images and plots high-resolution data charts using Python, replacing walls of text with engaging visuals.
- 👁️ **AI Closed-Loop Visual Review**: The AI renders and visually inspects the generated PPT, proactively detecting and fixing text overflows, overlapping elements, or layout flaws. `ppt_create` / `ppt_image(refresh_quality=true)` / `ppt_update` write or refresh the starter `visual-review.template.json`; `ppt_create(overwrite=true)` builds the new deck in temporary files first and validates it, rolling back the existing PPTX, `report.json`, `visual-review.json`, previews / contact sheets / high-risk previews, and template when the rebuild fails, and cleaning up backups only on success. Before the HTML lane resets an authored review it archives it as `visual-review.previous.json`.
- ⚖️ **Refactoring UI Law Engine**: nine machine-checkable rules drawn from *Refactoring UI*'s hierarchy, colour and typography laws and calibrated for slides (seven map straight to book rules; the type-size and font-family ceilings are plugin conventions) — three text colours, no grey on a coloured field, 4.5:1 / 3:1 contrast, measure, line-height, weight floor, size and family ceilings, and all-caps tracking, measured on every re-rendered page. `html_create` returns `RUI_*` diagnostics in `design_findings` / `warnings` and writes them to `design-validation.json`; three judgement items stay with the AI visual review. Rules, thresholds and review probes: [design-rules.md](docs/design-rules.md) (the document is in Chinese).
- ✨ **Slide Motion**: Per-page entrance animation for text and shapes — 29 effects covering fades, fly-ins, zooms, spins, and wipes, with per-paragraph builds, click-step sequencing, and slide transitions.
- 🔤 **Any Installed Font**: The built-in font table is no longer the limit. The plugin enumerates every font on the machine (with PANOSE, pitch/family byte, charset, and embedding permission) and can install a font file into the current user's font directory in one step.
- 🔒 **Local Safety & Privacy**: Generation and rendering run securely in local sandboxes, keeping clear records of asset licensing and sources for confident business use.

## Quick Start

### 1. Prerequisites

- **DeepSeek Harness 0.4.0-alpha.1 or newer within 0.4.x** (this plugin declares `engines.dsh` as `^0.4.0-alpha.1`. DSH evaluates it with `semver.satisfies(runtimeVersion, range, { includePrerelease: true })`: every 0.4.x version from `0.4.0-alpha.1` up to, but not including, `0.5.0-0` satisfies it — including 0.4.x alpha/beta/rc prereleases and stable releases. `0.5.0` and later prereleases such as `0.5.0-alpha.1`, versions below `0.4.0-alpha.1`, and 0.2/0.3 do not. A mismatched runtime refuses to load the plugin unless the profile grants an exact-version exemption with `dsh plugin allow-version` — an exemption means accepting the risk of crashes or data loss)
- Any of the following office software installed locally (for high-fidelity rendering and visual review):
  - **macOS**: Keynote or Microsoft PowerPoint
  - **Windows**: Microsoft PowerPoint
  - **Cross-platform / Linux**: LibreOffice

### 2. Installation

This project is not published to npm yet; install it straight from the GitHub repository (`dsh plugin add` accepts `github:` specs):

```bash
# Install via DSH plugin manager (works for the web and headless profiles)
dsh plugin --profile web add github:mifeixiong/dsh-ppt
dsh plugin --profile headless add github:mifeixiong/dsh-ppt

# Pin a commit when the install must be reproducible (the profiles on this machine do exactly that)
dsh plugin --profile web add github:mifeixiong/dsh-ppt#<commit-sha>
```

### 3. Start Creating

#### Option 1: Web Interface (Recommended)
Launch the Web console, create a new session, choose **"PPT Mode"**, and describe your requirements to the AI just like speaking with a designer:
```bash
dsh --profile web
```

#### Option 2: Headless Command Line
Generate a full deck directly with a single command:
```bash
dsh --profile headless "Create a 6-page AI project quarterly review and roadmap deck for management"
```

#### Headless behaviour

`dsh --profile headless "..."` keeps DSH's stock headless runner: stdin tasks, `--json`, `--session-id`, `--permission-mode` / `--approval-policy`, `--add-dir`, output, and exit codes all belong to it; this plugin no longer replaces or takes over any of them. A headless session is not composed through the preset registry (DSH 0.4's stock runner creates its Agent without an agent preset and refuses to adopt a Session that records one); headless-only host-plane rows in `cordis.patch.yml` supply the same tool surface — persona, `ask_user_question`, the `ppt-tools` row, and the `tool-todo` / `tool-web` config. The `@mifeixiong/dsh-ppt/headless` bridge listens on `agent/created` (skipping subagents): it mounts `ppt-tools` in each top-level Agent's scope, then verifies the visible surface (`PPT_MODE_TOOL_NAMES` plus the host PTC transport `run_code`; `web_search` is treated as route-gated and may be absent). A mismatch raises `PPT_CAPABILITY_UNAVAILABLE`, which the stock runner reports through its failure path and exits with code 1. The Session records no `agent-preset/selected`, so `--session-id` can resume a headless-created Session. Web keeps its own preset registry and `standard` default, with the PPT preset selectable as usual. Headless exposes the 23 core tools and no Office document lane.

For `ppt_image` to launch native Keynote / PowerPoint rendering in headless or CI, set `nativeRenderApproval: allow` in the profile's `ppt` row config (the default `ask` requests host approval on every call and is denied where no interactive approval is available; see [Windows headless PowerPoint render troubleshooting](#windows-headless-powerpoint-render-troubleshooting)).

#### Generation path: design, export, review
- **Default (HTML):** use `ppt_outline`, author the slides, run `html_create`, and export with `ppt_create(html_path, ...)`. For long decks, pass a `draft_path` to validate an HTML draft written in the artifact directory.
- **Vector design (SVG):** author a constrained SVG and pass `svg_path` instead. The outline alone is not a design source.
- **Review:** inspect the rendered PowerPoint and its contact sheets before delivery. Use `ppt_image(refresh_quality=true)` when the conversion report has no final renders, author `visual-review.json` from `visual-review.template.json` (`status` is `passed` / `failed` / `not_available`; `findings` look like `{"page":1,"severity":"error","message":"..."}`; `reviewed_assets` covers every contact sheet and high-risk preview), and finalize. `passed` additionally requires `report.json`'s `render_status === "passed"`, a non-empty `reviewed_assets` list covering every contact sheet and high-risk preview, and no `error` findings. Report the actual verification status if rendering is unavailable.
- **Safe overwrite:** `ppt_create` defaults to `overwrite: false` and refuses to replace an existing PPTX (`PPT_OUTPUT_EXISTS`); with `overwrite: true` the new deck, report, and review are built in temporary files and validated against whichever quality layers are available on this machine (the structural layer must pass; render / automatic visual may be `not_available`, which is not a guarantee of visual quality). On success the PPTX, `report.json`, and (HTML lane) `visual-review.json` plus an archived `visual-review.previous.json` commit as one transaction; on failure they roll back in reverse order and the previous `preview/pptx`, contact sheets, high-risk previews, and `visual-review.template.json` are restored. Backups are cleaned up only after a successful commit. Before resetting `visual-review.json`, the HTML lane archives an existing non-template review as `visual-review.previous.json` (template placeholders are not archived); the SVG lane never writes or resets `visual-review.json`.

## Dependencies and requirements

The plugin runs inside the DSH host process. Generation, re-rendering, and quality review all happen in the local working directory; only image search and `browser_visit` ever leave the machine. Everything below describes what the source actually does — none of it is a recommendation.

### Required

| Item | Requirement | Notes |
| :--- | :--- | :--- |
| DeepSeek Harness | `0.4.0-alpha.1` (0.4.x) | Compatibility is decided by `engines.dsh: ^0.4.0-alpha.1`, which DSH evaluates with `semver.satisfies(runtimeVersion, range, { includePrerelease: true })`: it covers every 0.4.x from `0.4.0-alpha.1` up to, but not including, `0.5.0-0` (including 0.4.x alpha/beta/rc prereleases and stable releases) and excludes `0.5.0` and later prereleases or older versions. When `engines.dsh` is present DSH uses it alone and ignores peer ranges; a mismatch refuses to load the plugin (an exact-version exemption can be granted with `dsh plugin allow-version`), so neither PPT mode nor its 23 core tools get mounted. The plugin also declares 20 `@deepseek-ai/*` peer dependencies (19 DSH packages at `^0.4.0-alpha.1` plus `@deepseek-ai/cordis` at `^4.2.2-alpha.3`) and the required peer `sharp ^0.35.3` |
| Node.js | `^24.22.3` or `>= 26.13.1` | Required by the DSH 0.4 host and declared in `engines.node` in `package.json` |
| Operating system | Windows / macOS / Linux | `os` in `package.json` lists only `win32`, `darwin`, and `linux`. Any other platform fails at load time with `PPT_PLATFORM_UNSUPPORTED` |
| Chromium-based browser | Chrome, Chromium, or Edge installed locally | Used for HTML validation rendering, `browser_visit`, and HTML preview screenshots. `playwright install` is not needed: the plugin probes for a local executable and then launches it explicitly via `chromium.launch({ executablePath })` |
| `sharp` | Required (`peerDependencies`, see below) | Image metadata validation, re-render normalisation, and contact-sheet compositing |

Runtime npm dependencies:

| Dependency | Loaded as | Used for |
| :--- | :--- | :--- |
| `pptxgenjs` | Static import | Writing the validated page structure into a native PPTX |
| `fflate` | Static import | Reading and writing the ZIP container of PPTX/OOXML, including XML rewrites for transitions and text animation |
| `fontkit` | Static import | Parsing font files, testing glyph coverage, producing font subsets |
| `zod` | Static import | Validating the outline, the Art Direction payload, and quality-review payloads |
| `schemastery` | Static import | Declaring the plugin's Config schema |
| `playwright-core` | Static import | Driving the local Chromium-based browser |
| `happy-dom` | Dynamic `import()` | Loaded on demand only while `html_create` validates HTML, so it stays out of host startup |

Every dependency except `happy-dom` is imported statically at module top level. That makes them **load-time hard dependencies**: if any one is missing, the whole plugin fails to load rather than degrading a single tool.

`sharp` is a **required peer dependency**: `package.json` declares it under `peerDependencies` (`^0.35.3`), not under `dependencies`, and carries no `optional` flag — the native copy comes from the DSH host, and the plugin reuses that host singleton. `src/image-search.ts`, `src/python.ts`, `src/ppt-image.ts`, and `src/quality.ts` each do a top-level static `import sharp from 'sharp'` with no try/catch, so a missing `sharp` fails the whole plugin to load; package managers also report the missing peer at install time.

### Optional (capability add-ons)

**A PPT renderer.** Without one you still get a PPTX, but you lose every per-page re-render and all visual quality evidence; `ppt_image` reports `not_available`. Candidates and fallback order are in the next section.

**A Python analysis runtime.** Only the `python` tool needs it, for data charts and image processing. The executable defaults to `python` on Windows and `python3` on macOS and Linux, and can be overridden with the `pythonExecutable` option. `matplotlib`, `Pillow`, and `opencv-python` must already be installed: the first execution for a given executable and workspace runs an `import matplotlib, PIL, cv2` pre-flight (a success is cached, a failure is not, so the next call retries) and fails with `PYTHON_DEPENDENCY_MISSING` otherwise. The environment is pinned to `MPLBACKEND=Agg`, so nothing opens a window.

### Plugin configuration (Config)

The Config of the `@mifeixiong/dsh-ppt` host row (`src/index.ts`):

| Option | Default | Meaning |
| :--- | :--- | :--- |
| `presetId` | `ppt` | Preset id the headless bridge verifies |
| `pythonExecutable` | `python` on Windows / `python3` elsewhere | Interpreter used by the `python` tool |
| `browserExecutable` | empty (auto-detect) | Chromium-based browser executable |
| `fontDirs` | `[]` | Extra font directories appended to the system directories |
| `outputRoot` | `ppt-output` | Artifact output root |
| `nativeRenderApproval` | `ask` | Whether `ppt_image` asks the host before launching a native app (Keynote / PowerPoint): `ask` (default, per-call approval) or `allow` (grant directly; suited to headless / CI) |

To allow native rendering in headless / CI, add config to the `ppt` row in the profile's `cordis.patch.yml`:

```yaml
- id: ppt
  config:
    nativeRenderApproval: allow
```

### External programs and fallback order

| Program | Used for | Windows | macOS | Linux | Behaviour when missing |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Chrome / Chromium / Edge | HTML validation rendering, `browser_visit`, HTML preview screenshots | `Google\Chrome\Application\chrome.exe`, `Chromium\Application\chrome.exe`, and `Microsoft\Edge\Application\msedge.exe` under `%ProgramFiles%`, `%ProgramFiles(x86)%`, and `%LOCALAPPDATA%` | `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome`, `/Applications/Chromium.app/Contents/MacOS/Chromium`, `~/Applications/Google Chrome.app/...` | `/usr/bin/google-chrome`, `/usr/bin/google-chrome-stable`, `/usr/bin/chromium`, `/usr/bin/chromium-browser`, `/snap/bin/chromium` | Throws `BROWSER_NOT_READY`; the `browser` diagnostic reports `failed` |
| PowerShell | Driving PowerPoint COM to re-render on Windows | `powershell.exe`, `powershell`, `pwsh.exe`, `pwsh` | — | — | The Windows `powerpoint` backend is unavailable and LibreOffice takes over |
| Microsoft PowerPoint (desktop) | Re-rendering a PPTX to per-page PNGs | Launched through COM; probing does **not** require the `POWERPNT.EXE` path to exist | Launched through AppleScript, with output captured by `screencapture` | — | That backend is unavailable |
| Keynote | The preferred macOS re-render: exports each page as PNG | — | `/Applications/Keynote.app`, `~/Applications/Keynote.app` | — | macOS falls back to LibreOffice |
| `osascript` | Driving Keynote or PowerPoint on macOS | — | `/usr/bin/osascript` | — | Both the macOS `keynote` and `powerpoint` backends are unavailable |
| `screencapture` | macOS PowerPoint fallback: screenshots the slideshow window | — | `/usr/sbin/screencapture` | — | The macOS `powerpoint` backend is unavailable |
| LibreOffice (`soffice`) | First step of the cross-platform re-render: PPTX to PDF | `soffice.exe`, `soffice`, and `LibreOffice\program\soffice.exe` under `%ProgramFiles%`, `%ProgramFiles(x86)%`, and `%LOCALAPPDATA%` | `soffice`, `/Applications/LibreOffice.app/Contents/MacOS/soffice` | `soffice`, `libreoffice`, `/usr/bin/soffice`, `/usr/bin/libreoffice` | The LibreOffice backend is unavailable |
| Poppler (`pdftoppm`) | Second step of the re-render: PDF to PNG | `pdftoppm.exe`, `pdftoppm` | `pdftoppm` | `pdftoppm` | **The whole LibreOffice backend is unavailable**: `soffice` and `pdftoppm` must both be present |
| Python | Data charts and image processing | `python` | `python3` | `python3` | the `python` tool throws `PYTHON_DEPENDENCY_MISSING` |

Browser probing order: the `browserExecutable` option → the browser path `playwright-core` records → the system candidates listed above.

Re-render order with `backend=auto`:

- **macOS**: `keynote` → `libreoffice` → `powerpoint` (screen-capture fallback, which also warns that animations and multi-display setups can affect the captured frame)
- **Windows**: `powerpoint` (PowerPoint COM, driven by PowerShell) → `libreoffice`
- **Linux**: `libreoffice` only

When no candidate is available the plugin does **not** throw: `ppt_image` returns `not_available`, the quality report sets `render_status: not_available` and appends a `RENDERER_NOT_AVAILABLE` warning, and the automatic visual layer becomes `not_available` too. In other words, a deck is still produced without a renderer — just with no per-page rendering evidence.

The `ppt_image` `backend` enum is trimmed to the current platform (Linux, for example, only offers `libreoffice` / `auto`). The plugin asks the user for approval through `tools/pre-execute` only when the call would actually launch a native application (Keynote or PowerPoint, and only when that application exists on this machine); LibreOffice renders headless inside the sandbox and triggers no such approval. Setting `nativeRenderApproval: allow` skips that approval (for headless / CI; see [Plugin configuration](#plugin-configuration-config)).

### Network and privacy

There are exactly two outbound paths:

| Operation | Target | Credentials | Behaviour on failure |
| :--- | :--- | :--- | :--- |
| `image_search` | `api.openverse.org/v1/images/` first, then `commons.wikimedia.org/w/api.php` when results are short | None; no API key | Does not throw: it returns whatever it found along with warnings such as `degraded:unavailable`, plus three fallback routes (`read_image` to reuse a frozen asset, `browser_visit` to capture from a public page, or an injected custom provider). `IMAGE_SEARCH_FAILED` is thrown only when `strictOnUnavailable` is explicitly enabled |
| `browser_visit` | Any public http(s) page the model names | None | Throws `BROWSER_URL_BLOCKED` (URL judged unreachable) or `BROWSER_NOT_READY` (no usable browser) |

Request limits for `image_search`: a 15-second timeout, `redirect: 'error'` (redirects are never followed), a 2 MiB per-response cap, and a 10-minute per-query result cache. Degraded results are not cached, so the next call genuinely retries the providers.

`browser_visit` and the candidate image URLs of `image_search` share one SSRF guard: only `http` and `https` are allowed; URLs carrying a username or password are rejected; only ports 80 and 443 are allowed; `localhost`, `*.localhost`, `*.local`, and `*.internal` are rejected; and every resolved address is checked, so loopback, private ranges, link-local ranges (including the cloud metadata address), CGNAT, multicast, and reserved space are all refused (IPv4 and IPv6, including IPv4-mapped/compatible, NAT64, and 6to4 embedded forms). Every request inside a browser context passes through the same interception route and is aborted on a hit; WebSocket connections (`ws://` / `wss://`) are blocked and closed as well.

Nothing on the HTML side links out: `html_create` rejects non-local resource references and any CSS containing remote, data, or file resources, and `dsh-tool-web` has `fetch` disabled in PPT mode so the tool only searches.

Every other capability — PPTX generation, font parsing and subsetting, re-rendering, automatic quality review, contact-sheet compositing — completes inside the local working directory.

### Platform matrix

| Capability | Windows | macOS | Linux | Behaviour when unmet |
| :--- | :--- | :--- | :--- | :--- |
| HTML rendering and browser access | Any of Chrome / Chromium / Edge | Same | Same | Throws `BROWSER_NOT_READY` |
| PPTX re-render (`auto`) | PowerPoint COM → LibreOffice | Keynote → LibreOffice → PowerPoint screen capture | LibreOffice only | Does not throw; `render_status=not_available` plus `RENDERER_NOT_AVAILABLE` |
| LibreOffice backend prerequisites | `soffice` and `pdftoppm` both present | Same | Same | That backend is unavailable, which on Linux means re-rendering is gone entirely |
| Python charts and image processing | `python` plus matplotlib / Pillow / opencv-python | `python3` plus the same | `python3` plus the same | Throws `PYTHON_DEPENDENCY_MISSING` |
| System font directories | `%SystemRoot%\Fonts`, `%LOCALAPPDATA%\Microsoft\Windows\Fonts` | `/System/Library/Fonts`, `/System/Library/Fonts/Supplemental`, `/System/Library/AssetsV2/com_apple_MobileAsset_Font7`, `...Font8`, `/Library/Fonts`, `~/Library/Fonts` | `/usr/share/fonts`, `/usr/local/share/fonts`, `~/.local/share/fonts`, `~/.fonts` | The `fontDirs` option **appends** to this list; declaring an uninstalled approved primary font in the HTML throws `PPT_DEPENDENCY_MISSING` |
| Font installation (custom fonts) | Copied into `%LOCALAPPDATA%\Microsoft\Windows\Fonts`, then registered under HKCU with `reg.exe` | Copied into `~/Library/Fonts` | Copied into `~/.local/share/fonts`, then a best-effort `fc-cache -f` | Affects only the availability of custom fonts, never deck generation; on Windows a missing `reg.exe` fails that step |

### Performance and resource limits

- **Font discovery cache**: `discoverRegisteredFonts` caches results by a signature of font-directory mtimes (up to 8 entries); adding or removing a font changes the signature and rescans, so repeated `ppt_outline` calls stop reopening every font file.
- **SVG shape rewriting**: each slide builds one `<p:sp>` name index and splices replacements from the end backwards, instead of rescanning the whole page per shape; the output is byte-identical to replacing shapes one at a time.
- **PPTX quality analysis**: the structural, image, and CJK checks in `report.json` share one ZIP decompression; extraction is capped at 64 MiB per entry and 256 MiB total (exceeding throws `PPT_RESOURCE_LIMIT`); per-page image analysis is limited to 4 concurrent workers.
- **Python pre-flight**: a successful check is cached per executable + workspace; failures are not cached.

### Windows headless PowerPoint render troubleshooting

- `ppt_image` asks for approval through `tools/pre-execute` only when the call would actually launch a native application (Keynote / PowerPoint, and only when that application exists on this machine); headless / CI has no interactive approval, so first set `nativeRenderApproval: allow` in the profile's `ppt` row config (see [Plugin configuration](#plugin-configuration-config)).
- When the message mentions `windows-acl-run`, `grantWrite`, `Win32` 5 (`Win32 5`), or access denied / EACCES / EPERM, the sandbox ACL denied the write grant: rerun with `--permission-mode danger-full-access`, use a writable workspace, or inspect the ACL of the artifact directory and its ancestors.
- When the message mentions a refused approval (approval / denied by host / user): set `nativeRenderApproval: 'allow'` or run an interactive profile and complete the approval.
- `ppt_image` appends these remediation hints to each failed attempt's `message`; without PowerPoint the fallback order tries LibreOffice (which needs both `soffice` and `pdftoppm`).

### Pre-flight checks

**Windows (PowerShell)**

```powershell
node -v
dsh --version

# Chromium-based browser: any one of these is enough
Test-Path "$env:ProgramFiles\Google\Chrome\Application\chrome.exe"
Test-Path "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe"
Test-Path "$env:LOCALAPPDATA\Microsoft\Edge\Application\msedge.exe"

# Re-render backends: PowerShell plus PowerPoint, or LibreOffice plus Poppler
Get-Command powershell.exe
Test-Path "$env:ProgramFiles\Microsoft Office\root\Office16\POWERPNT.EXE"
Get-Command soffice.exe, pdftoppm.exe -ErrorAction SilentlyContinue

# Python analysis dependencies
python -c "import matplotlib, PIL, cv2; print('python deps ok')"

# sharp (run this from the profile directory the plugin is installed into)
node --input-type=module -e "import('sharp').then(() => console.log('sharp ok')).catch(() => { console.error('sharp missing'); process.exit(1) })"
```

**macOS**

```bash
node -v
dsh --version

# Browser: any one of these is enough
ls -d "/Applications/Google Chrome.app" /Applications/Chromium.app 2>/dev/null

# Re-render backends: Keynote / PowerPoint, or LibreOffice plus Poppler
ls -d /Applications/Keynote.app "/Applications/Microsoft PowerPoint.app" 2>/dev/null
which osascript screencapture pdftoppm soffice

# Python analysis dependencies
python3 -c "import matplotlib, PIL, cv2; print('python deps ok')"

# sharp
node --input-type=module -e "import('sharp').then(() => console.log('sharp ok')).catch(() => { console.error('sharp missing'); process.exit(1) })"
```

**Linux**

```bash
node -v
dsh --version

# Browser: any one of these is enough
which google-chrome google-chrome-stable chromium chromium-browser

# Re-render backend: soffice and pdftoppm must both be present
which soffice libreoffice pdftoppm

# Python analysis dependencies
python3 -c "import matplotlib, PIL, cv2; print('python deps ok')"

# sharp
node --input-type=module -e "import('sharp').then(() => console.log('sharp ok')).catch(() => { console.error('sharp missing'); process.exit(1) })"
```

Once all of that is green, the PPT runtime diagnostics (`platform`, `tools`, `browser`, `python`, `fonts`, `renderer`, `attachments`, and `vision_model`) should all read `ready` — `vision_model` additionally requires the active model to declare image input. Anything that comes back `failed` is surfaced before work starts.

## Built-in theme library

The plugin ships 13 design themes. A theme is not a shell template — it is a **verifiable design recipe**: colours, four type roles and how they are set, a per-page layout bias, rhythm limits, a signature device, anti-patterns, and the ornament and gradient vocabulary the theme permits. It gives the Art Direction pass a vetted starting point rather than doing the design for the model: `concept`, `audience_effect` and every page `job` and `takeaway` still come from the actual content.

| Theme id | Name | Scenes | Base / inverted ground | Accent | Gradient (poster pages) |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `carbon-blueprint` | Carbon blueprint | technical proposals, architecture review, RFC | `#FFFFFF` / `#08131F` | `#0B57D0` | — |
| `slate-review` | Slate review | quarterly review, business analysis, OKR | `#F7F8FA` / `#0D1524` | `#8A5A17` | — |
| `midnight-raise` | Midnight raise | fundraising, strategy, board | `#07111F` / `#F6F8FC` | `#7FB0FF` | Moonlit Asteroid |
| `paper-ink` | Paper and ink | academic report, whitepaper, long-form | `#FAF7F0` / `#14110F` | `#A3164B` | Warm Paper |
| `editorial-serif` | Scholarly editorial | defence, research report, policy | `#F7F2EC` / `#191310` | `#8A3B12` | — |
| `telemetry-teal` | Telemetry teal | ops review, dashboards, performance | `#F7FAFA` / `#04191B` | `#0B6B66` | Deep Sea Space |
| `graphite-minimal` | Graphite minimal | specs, internal alignment, engineering docs | `#FAFAF9` / `#1C1B1A` | `#A83A10` | — |
| `indigo-launch` | Indigo launch | product launch, release keynote | `#171334` / `#F3F1FF` | `#B6C2FF` | Indigo Bliss |
| `amber-academy` | Amber academy | training, workshop, onboarding | `#FDF9EE` / `#221505` | `#9C5209` | Sun on the Horizon |
| `crimson-brief` | Crimson brief | marketing proposal, one-pager decision | `#FFFDFC` / `#35060F` | `#B3163F` | Crimson Dusk |
| `fluent-azure` | Fluent azure | enterprise report, client proposal, tender | `#FFFFFF` / `#04223A` | `#0F6CBD` | Royal Azure |
| `moss-annual` | Moss annual | annual report, ESG disclosure, long-horizon plan | `#F7F9F1` / `#14200F` | `#3F6B2E` | Sage Wash |
| `techwear-signal` | Techwear signal | streetwear launch, brand visual proposal, event key visual | `#F2F0E8` / `#0A0A0A` | `#111111` | — |

`techwear-signal` (Techwear Signal) is the one theme organised as a **three-layer overprint**: L1 is a paper-white or ink-black field with a 1px grid, registration crosses and edge ticks; L2 is signal-yellow `#F5D400` square slabs plus yellow-black duotone or hard-contrast black-and-white photos, edged with halftone dot fields or checkerboard bands; L3 is cropped mega titles, 240px index numerals, 12-16px coordinate micro-labels, arrows and barcode strips. It deliberately rejects Swiss-style calm whitespace: every layer is flat colour stacked on flat colour. Its permitted `motifs` are `halftone-dots`, `square-grid`, `barcode`, and `checkerboard`.

Colours are not improvised: every palette traces to a published design system or public palette source (IBM Carbon, Tailwind, Radix, Microsoft Fluent 2, Color Hunt, uiGradients) and the code records that origin in `palette_source`. Gradients start from uiGradients ideas but are re-toned to the theme; a re-toned gradient is renamed (Indigo Bliss, Crimson Dusk, Royal Azure, Sage Wash) and its `note` names the source. Each theme also carries an **inverted accent**, because one accent cannot clear 4.5:1 on both a light and a dark ground — that is a property of colour, not a preference — so the per-page plan says which one that page uses.

`ppt_themes` returns more than hex values:

- `type_treatment` — tracking for display/label/body, label case, figure style and body measure, so the type hierarchy is executable
- `signature` — the one device this theme repeats across the deck (a 240px year watermark, a 2px threshold rule)
- `poster_moves` — three bold display-type moves for cover, section, quote and ending pages (oversized type, vertical single-character column, ghost duplicate, type over a tonal block, giant numeral, hanging indent); the per-page plan names the one that page uses and adjacent posters never repeat
- `decoration` / `avoid` — permitted moves and the habits that would break the theme, both written as CSS-level instructions
- `image_treatment` — how photography, screenshots and generated assets are cropped, toned and scrimmed so assets cannot derail the layout
- `gradients` — zero to two linear gradients per theme, with angle, stops, tonal group, page cap and solid fallback; only cover, section, quote and ending pages may use one, at most two pages per deck
- `motifs` — two or three generative decoration patterns this theme permits, with placement advice; add `motif_id` to get the rendered self-contained SVG for the base and inverse tonal groups

The page ground lives on the `.ppt-slide` element; solid colours and theme gradients are exported as a **native PPTX slide background** (not a raster layer), so the HTML preview and PowerPoint agree and the gradient stays an editable vector fill.

### Usage

```text
ppt_themes()                                              # list every theme with scene tags
ppt_themes(scene="fundraising")                           # filter by scene
ppt_themes(theme_id="carbon-blueprint")                   # read the full recipe
ppt_themes(theme_id="carbon-blueprint", page_types=[...])  # per-page visual plan
ppt_themes(theme_id="carbon-blueprint", motif_id="square-grid")  # render a motif SVG
ppt_outline(..., theme_id="carbon-blueprint", art_direction={...})
```

A call with `theme_id` returns only that theme's full recipe (`theme`, plus optional `pages` / `motif`) and no longer carries the full `themes` catalogue; only a call without `theme_id` lists the catalogue. `motif_id` and `page_types` cannot be combined.

### Generative decoration motifs

Decoration is no longer limited to circles, lines and rectangles. `ppt_themes(theme_id, motif_id=...)` renders 17 self-contained SVG families in the theme palette and returns `svg_base` (light group) and `svg_inverse` (inverted group):

concentric circles · halftone dots · HUD lines · tick circle · barcode · wave texture · repeating lines · dot matrix · polygon mesh · contour lines · common shapes · nested polygons · wireframe globe · square grid · radial rays · checkerboard · hazard stripe

The generation principle matches the reference pattern tools: **deterministic geometry + the theme palette + scalable SVG**, not random bitmaps. Each motif uses only `circle / line / rect / path / polygon` — no filter, mask, pattern, foreignObject, script or external reference — so it passes the HTML whitelist and stays vector inside the PPTX. One motif per page at most, in a corner, edge or background layer, never behind body copy; two or three pages per deck is enough.

The two new motifs: `checkerboard` (640×360, a 40px checker grid with one deterministic accent cell every 29 filled squares) and `hazard-stripe` (640×360, 45° diagonal stripes on a 56px pitch with one accent stripe in every five); both use only `rect` / `line` primitives and enter the PPTX as vectors.

Passing `theme_id` to `ppt_outline` checks conformance and reports every drift instead of passing silently: `THEME_PALETTE_DRIFT`, `THEME_ACCENT_REPLACED`, `THEME_TYPOGRAPHY_REPLACED`, `THEME_ACCENT_DRIFT`, `THEME_FONT_DRIFT`, and `THEME_PLAN_MISSING` when a theme was named but no `art_direction` was supplied.

### Palette sources and brand colours

To follow a client brand instead, read its public style guide with `browser_visit`, then build the plan on those values under the same discipline: body text and accent at 4.5:1 or better against every ground, and a separate accent for the inverted group. `ppt_themes` returns those rules with every response.

### Design constraints

- Canvas 1280×720, margins 72px horizontal / 64px vertical, content area 1136×592, 12 columns with 24px gutters, radii limited to 4 / 8 / 12px
- Type scale: cover title 72px, page title 44px, section title 32px, lead 26px, body 24px, caption 16px, metric 88px, code 17px
- Typography: tighten display tracking per `type_treatment.display_tracking`, set labels in the declared case at `label_tracking`, keep body copy inside `measure`, and never use more than two families on one page
- Poster pages: cover, section, quote and ending must execute the `poster_move` that `ppt_themes` returns for that page; a deck uses at least two different moves, and body pages stay quiet instead of repeating a title-plus-box block
- Ornament is a closed set: 1px and 2px borders, radii, tonal steps, opacity, z-index, type contrast, grid alignment, and solid or theme-provided `linear-gradient` backgrounds
- Gradients are scarce: use only the one `ppt_themes` returns for that page, only on cover, section, quote or ending pages, at most two pages per deck, and always with a solid `background-color` fallback equal to the first stop
- The page ground lives on `.ppt-slide`; solid colours and native linear gradients both enter the PPTX. Never fake a ground with a full-bleed `shape`
- Rules (1px / 2px) keep 24px clear of any text baseline and never run through a title or subtitle
- Text rotation is limited to a pure `rotate` (±8°, centered origin, no scale/skew/translate), used only on short labels or single words, at most twice per deck; it enters the PPTX as a native shape rotation, so preview and deck agree
- Low-opacity ghost text (0.06–0.18) is allowed as a background layer — real editable text, z-index below the headline, at most one bilingual ghost pair per page
- One generative motif per page at most, in a corner/edge/background layer, never behind body copy; use the SVG returned by `ppt_themes(theme_id, motif_id=...)` instead of hand-writing complex SVG, and keep it to two or three pages per deck
- `box-shadow`, `filter`, `clip-path` and `content` are rejected outright, so depth comes from borders and tonal steps and the HTML preview cannot diverge from the PPTX
- Refactoring UI laws (the machine-checkable half): at most three text colours per page, hierarchy built with weight and colour rather than added decoration; at most six type sizes and two font families per page (both plugin conventions); UI text at 26px or below never lighter than weight 400
- Never set grey text on a coloured field, and never approximate it with white at reduced opacity: pick a colour at the field hue that still clears 4.5:1 (3:1 for large text); near-white paper and near-black ink are not "coloured fields"
- Body copy keeps 45–75 Latin characters (about 20–35 CJK characters) per line, with the machine alert widened to 90 / 50 characters; line-height of at least 1.3× on multi-line body copy; group spacing must exceed the space inside a group; all-caps labels at 20px or below carry at least 0.02em letter-spacing
- `html_create` measures all nine laws on the re-rendered pages and reports violations as `RUI_*` in `design_findings` / `warnings`; `strict_design` turns them into a validation failure; three judgement items go into the `visual-review.json` checklist. Thresholds and boundaries: [design-rules.md](docs/design-rules.md) (the document is in Chinese)

### Art Direction HTML contract (`data-art-*`)

`html_create` validates each page's Art Direction markers against `design-plan.json`; missing or wrong markers fail validation:

- **Page-level attributes**: `data-art-composition`, `data-art-density`, and `data-art-background` on `.ppt-slide` must match the planned page.
- **Visual anchor**: when the plan declares an anchor, exactly one `data-art-role="visual-anchor"` is required; when the plan's `kind` is `none`, none is allowed. The anchor must be a **text leaf**, and its area is measured from the element box (`getBoundingClientRect`) — size the element box to meet the plan's `min_area_ratio`; falling short reports `ART_VISUAL_ANCHOR_TOO_SMALL`.
- **Frames**: the number of `data-art-role="frame"` elements must respect `frame_policy` (`none` 0, `single` at most 1, `grouped` at least 2; a `grouped` page with fewer warns `ART_GROUPED_FRAMES_NOT_REALIZED`).
- **`data-art-on` is an explicit background declaration, not an on/off switch**: placed on a text leaf, its value is a `#RRGGBB` / `#RGB` colour or a same-page `data-ppt-id` (borrowing the solid background along that element's ancestor chain).
- **The contrast / grey-on-colour “field”**: solid sibling layers or background layers actually painted below the text leaf count as its field (topmost by z-index and DOM order; fills inside nested wrappers count too; gradient background images and ghost decorations with `opacity < 0.2` are skipped). `data-art-on` overrides the search explicitly.
- **Layout-repeat detection**: the 4×4 occupancy silhouette (`ART_SILHOUETTE_REPEATED`) excludes ghost layers with `opacity < 0.2`, `data-art-role="frame"` frames, and background images / full-page `svg` motifs covering ≥90% of the slide, so page furniture does not read as a repeated layout.

## Motion and fonts

### Slide motion

`ppt_create` takes an optional `effects` argument that declares, per page, what plays. Transitions and entrance animations are injected after pptxgenjs has written the package but before the atomic commit, and only `ppt/slides/slideN.xml` is rewritten — every other part stays byte-identical. A page that declares nothing is left completely untouched.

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

- `target` is an element id from the deck IR, which is also the shape name in the PPTX.
- There are 29 entrance effects: `appear`, `flash-once`, `fade`, `dissolve`, `wedge`, `wipe`, `blinds`, `checkerboard`, `random-bars`, `box`, `circle`, `diamond`, `plus`, `split`, `strips`, `wheel`, `zoom`, `fly-in`, `crawl`, `peek`, `stretch`, `swivel`, `spiral`, `bounce`, `credits`, `float-in`, `grow-turn`, `rise-up`, `unfold`.
- `zoom`, `fly-in`, `crawl`, `peek`, `stretch`, `swivel`, `spiral`, `bounce`, `credits`, `float-in`, `grow-turn`, `rise-up`, and `unfold` are **motion effects**: the text genuinely travels or scales rather than merely appearing.
- `direction` applies only to effects that render one: `wipe`, `fly-in`, `crawl`, `peek`, `blinds`, `checkerboard`, `random-bars`, `box`, `circle`, `diamond`, `plus`, `stretch`, `swivel`.
- `start` is `on-click` (the default), `with-previous`, or `after-previous`. The first animation of a page always opens a click step.
- A page carries at most 24 animations, one per element and build unit; `by_paragraph` makes an effect play paragraph by paragraph.

The generator follows the timelines PowerPoint actually writes rather than the prose of the specification: the `presetID` numbering space is partitioned by `presetClass`, `presetSubtype` is a direction bitmask (`1` top, `2` right, `4` bottom, `8` left, `16` in, `32` out), and what really drives rendering is the `p:animEffect` filter plus the from/to values of `p:anim`.

### Fonts: choose freely, install quickly

`ppt_fonts` has two scopes:

- `scope=registry` (the default): the plugin's curated table of recommended families with deterministic per-role recommendations.
- `scope=installed`: **every font face installed on this machine**, each with its PANOSE, pitch/family byte, charset, weight, glyph count, Latin and CJK coverage (CJK coverage is counted over U+3400–U+9FFF), and the font's own embedding permission bits (`fs_type` / `embeddable`). A single call returns at most 200 faces by default; raise `limit` to 2000, and a truncated list comes back with `warnings`.

`ppt_outline`'s `title_font` / `body_font` are consequently no longer restricted to the built-in table: **any family installed on this machine can be named directly** (by family name, PostScript name, or weight/style suffix; the plugin scans the system font directories and reads the font files only when a requested family is missing from the table, so the common path costs nothing extra). `html_create` likewise accepts families from the registry or installed on this machine; if the primary font declared by the HTML is not installed, it throws `PPT_DEPENDENCY_MISSING`.

To install a font file sitting on disk into the current user's font directory, so the deck can then reference it:

```jsonc
{ "scope": "installed", "install_path": "assets/fonts/BrandSans.ttf", "dry_run": true }
```

- Installation is **per-user** and never needs administrator rights: Windows writes to `%LOCALAPPDATA%\Microsoft\Windows\Fonts` and registers the face under `HKCU`; macOS writes to `~/Library/Fonts`; Linux writes to `~/.local/share/fonts` and refreshes `fc-cache` on a best-effort basis.
- Run with `dry_run: true` first to see the target path and family name without writing anything.
- The result carries an `uninstall_hint` for manual removal.

`ppt_fonts` is read-only by default; it writes only when `install_path` is supplied without `dry_run: true` (on Windows it also writes the `HKCU` registry). `install_path` accepts a workspace-relative path, or an absolute path that resolves inside the workspace (paths outside the workspace are rejected), to a `.ttf` / `.otf` / `.ttc` file; the result is returned in the `installed_font` field.

On embedding a font **inside the PPTX file itself**: PowerPoint's native font part (`ppt/fonts/*.fntdata`) is an EOT container holding MicroType Express compressed TrueType data, and this plugin does not generate that format. When fidelity has to survive a machine change, install the font on the target machine with `ppt_fonts`, or ship the font file alongside the artifact and install it there.

## Revising a deck: edit elements in place, or patch only the page

"Change the conversion rate on page 3 to 42%" used to mean re-running everything: a full `ppt_outline` rewrite plus a `ppt_create` relayout of every page — overwriting the page you nudged by hand in PowerPoint last night.

`ppt_update` now offers two update modes. **Prefer `element_edits` for text, colour and position/size tweaks**; use whole-page replacement only for structural changes (adding or removing elements, re-laying out a page, changing the page count).

### Mode 1: `element_edits` edits existing PPTX elements in place (recommended for tweaks)

```jsonc
ppt_update({
  pptx_path: "ppt-output/<topic>/deck.pptx",
  element_edits: [
    { page: 3, id: "kpi-value", text: "42%" },
    { page: 3, id: "headline", replace: { find: "conversion rate", with: "close rate", all: false } },
    { page: 3, id: "panel-1", fill: "#0A0A0A", text_color: "#F2F0E8" },
    { page: 3, id: "headline", x: 80, y: 64, w: 900, h: 120 }
  ]
})
```

- Each edit targets a shape by `page` (1-based) and `id` (the PPTX shape name, which is the IR element id / `data-ppt-id`); several fields may be combined in one edit. **Only top-level `<p:sp>` shapes that are direct children of `p:spTree` are matched**: shapes nested inside `p:grpSp` are not supported (their coordinates live in the group's `chOff` / `chExt` space, not the 1280×720 canvas), and targeting a group-child name throws `PPT_UPDATE_ELEMENT_NOT_FOUND`.
- `text` replaces the whole text (keeping the first paragraph's and first run's formatting; `\n` splits paragraphs); `replace` does a literal `{find, with, all?}` replacement (matched across run boundaries; `all` defaults to false and replaces only the first occurrence; replacement text inherits the formatting of the run where the match starts); `fill` sets `#RRGGBB` or removes the fill with the string `"none"` (the tool schema accepts only these two strings, not `null`); `text_color` recolours every run and paragraph-end run property in the text body; `x` / `y` / `w` / `h` are pixels on the 1280×720 canvas (1px = 9525 EMU).
- **No reference deck is rebuilt**: the existing package is edited directly, only slides whose XML actually changed are re-encoded, and every other page, master, theme, media part and hand edit in PowerPoint keeps its exact bytes.
- Mutually exclusive with `pages`, `html_path`, `svg_path`, and `effects`; `outline_path` is optional (when omitted, `outline.json` beside the PPTX is read for page validation if present, and the edit still proceeds when it is not).
- Returns `mode: "element-edit"`, `updated_pages`, `unchanged_pages`, `edits_applied`, `warnings`; `deck-patch.json` records `source: "element-edit"`, `changes: [{page, id, fields}]`, and warnings. `report.json` is recomputed structurally; `visual-review.json` is **not reset** (only `visual-review.template.json` is refreshed), so re-render and re-review after the edit.
- A missing top-level shape (including a name that only exists inside a group) throws `PPT_UPDATE_ELEMENT_NOT_FOUND`; an element with no text body, a `replace` that finds nothing, or no runs to colour are recorded in `warnings` instead of failing; when nothing actually changes the package bytes stay identical (`edits_applied: 0`).

### Mode 2: `pages` plus the revised design source (structural changes)

```
update outline and page 3 in the design source -> validate -> ppt_update(pages=[3], html_path=...) or pass svg_path
```

`ppt_update` re-lays out exactly those pages with the **same deterministic writer** and splices their OOXML back into the existing file:

| Part | Treatment |
| :--- | :--- |
| `ppt/slides/slideN.xml` | replaced with the new page |
| `ppt/slides/_rels/slideN.xml.rels` | replaced, image references re-pointed |
| `ppt/notesSlides/notesSlideN.xml` | replaced (notes travel with their page) |
| `ppt/notesSlides/_rels/notesSlideN.xml.rels` | replaced, media references in the notes page re-pointed too |
| `ppt/media/*` | new images admitted by content hash; images nothing references any more are pruned |
| every other part | **byte-identical** — untouched pages, master, themes, and your own PowerPoint edits |

The result reports `mode` (`patch` / `full`), `updated_pages`, `unchanged_pages` and the media deltas, and writes `deck-patch.json` with each patched page's before/after SHA-256. "Only page 3 changed" is checkable, not a promise. Whole-page replacement rewrites that page and **may lose hand edits made on it in PowerPoint**; prefer `element_edits` for text, colour and position changes.

Three boundaries:

1. **Page counts cannot change in place.** When the outline and the deck disagree, the whole deck is rebuilt, `mode=full` says so, and `warnings` explains it (inserting or deleting a page is a reflow, not a revision).
2. **Use the original design source.** Revalidate revised HTML with `html_create`, or pass the revised `svg_path`. Legacy outline-only decks need a design source before updating.
3. After a revision `report.json` describes the revised package structure. Render and review it again before finalizing; old evidence does not verify changed bytes (a revision refreshes `visual-review.template.json` only and never clears an authored `visual-review.json`).

If the spliced package fails structural validation, `ppt_update` refuses that patch and falls back to a full rebuild (`mode=full`), explaining why in `warnings` — the caller still receives a valid PPTX instead of a hard failure.

## The visual review file: start from the template

`ppt_create`, `ppt_image(refresh_quality=true)`, and `ppt_update` write or refresh `visual-review.template.json` in the artifact directory (`status: "not_performed"`, with the checklist and empty `reviewed_assets` / `findings`). Copy it to `visual-review.json` and fill it in:

| Field | Requirement |
| :--- | :--- |
| `version` | Literal `1` |
| `status` | `passed` / `failed` / `not_available` (`not_performed` means unfinished; finalize rejects it and lists the allowed enum) |
| `checklist` | String array, 1–500 characters per entry, at most 120 entries (base checks + design probes + per-page Art Direction items) |
| `reviewed_assets` | Workspace-relative path array, at most 200 entries, every path must exist; `passed` requires it to be non-empty and to cover every path in `report.json`'s `artifacts.contact_sheets` and `artifacts.high_risk_previews` |
| `findings` | `{page?, severity: "warning" \| "error", message}` array, at most 500 entries; `passed` cannot contain an `error` |
| `completed_at` | Optional ISO datetime with offset |

Additional requirements for `status: "passed"`: `report.json`'s `render_status === "passed"` (the current deck has a usable render), a non-empty `reviewed_assets` list covering every path in `artifacts.contact_sheets` and `artifacts.high_risk_previews`, and no `error` findings.

When `ppt_create(finalize_visual_review=true)` fails validation, the error repeats the full schema and `status` enum so the file can be fixed directly; it only validates the review and recomputes the four layers without rebuilding the PPTX, so it is mutually exclusive with a non-empty `effects` array. The HTML lane's `ppt_create` and `ppt_image(refresh_quality=true)` write a starter `visual-review.json` (`status` is `not_performed` / `not_available`); before resetting, an existing `visual-review.json` that is not a template placeholder (`status: "not_performed"` with empty `reviewed_assets` / `findings`) is archived as `visual-review.previous.json`. The SVG lane and `ppt_update`'s structural pass only refresh the template and `report.json`, never writing or resetting an authored `visual-review.json`.

## Office document lane: ship the attachments with the deck

A deck rarely travels alone: it comes with a script (.docx), a figures table (.xlsx), or the client's older deck that has to be read first. Those capabilities belong to **`dsh-office-tools`**; this plugin does not reimplement them, it adds them to the PPT mode **allowed surface**. When the host mounts that bundle, a PPT-mode session also sees seven document tools:

| Tool | Purpose |
| :--- | :--- |
| `word_create` / `word_read` / `word_update` | Write, read and append Word files: speaker notes, review comments, a written report |
| `excel_create` / `excel_read` / `excel_update` | Write, read and update Excel workbooks: data tables, figure reconciliation, budgets |
| `ppt_read` | Read an existing PPTX — paragraphs, tables, notes, image alt text, per-element inch geometry, plus a text wireframe. Read-only, never renders |

Why the lane is *inherited* rather than bundled: the DSH tool registry keeps one table per scope and refuses a second registration of the same name **inside one layer** (`tool "ppt_create" is already registered in this scope`), while a scoped registration shadows a global one. So:

- `dsh-office-tools` stays mounted globally by the profile, and the standard preset keeps all eight office tools;
- the PPT preset does **not** mount a second copy; it lists those names in its allowed surface (`PPT_OFFICE_TOOL_NAMES` / `PPT_MODE_TOOL_NAMES`);
- `ppt_create` is shadowed inside PPT mode by this plugin's production pipeline, so there is still exactly one deck producer there; the office writer remains available in every other preset.

Why the two halves were not joined before this change depended on **composition order** — a preset is mounted eagerly when its row registers, and the deny list is a snapshot of the global view at that moment:

| Where the office bundle sits | Symptom before the merge |
| :--- | :--- |
| after this plugin (what the shipped desktop profile does: `dsh-office-tools` is last in `bundles`) | the tools were visible all along, but the audit filed them as *foreign*: a warning on every `tools/change`, and the `tools` startup diagnostic said `failed` |
| before this plugin | they entered the deny list and were pruned; deny is a name predicate, so registering the name again later stays denied too |

Both symptoms are gone once the lane is part of the allowed surface.

Enable it by adding `dsh-office-tools` to the profile's `dsh.profile.bundles` (for example `github:kw78/dsh-office-tools`). Its own **`enablePptTools` must stay `true`**: `ppt_read` and `ppt_create` come from one registration call, so turning it off removes `ppt_read` as well and the lane becomes `partial (6/7)`. The office plugin's README suggests setting it to `false` to coexist with a dedicated presentation plugin — that advice predates scoped shadowing and is unnecessary with this plugin on DSH 0.4.

Without it (headless mounts dsh-ppt only) there is no document lane: startup diagnostics read `office document lane not mounted (no dsh-office-tools in this composition)` and stay `ready`. A half-mounted lane reads `partial (n/7; missing …)`, turns the `tools` check into `degraded`, and names the missing tools in the log.

Two boundaries worth knowing:

1. Lane membership is recognised **by name** (the registry exposes no tool ownership). Those seven names can no longer raise the "foreign tool" warning, and another plugin registering one of them would be counted as the lane; an upstream rename silently degrades the lane to `partial`, visible only through that `degraded` check and the log. The profile also installs `dsh-office-tools` **without a pinned commit**, which is where that risk comes from.
2. `ppt_read` returns text and geometry, not render evidence — visual judgement still comes from `ppt_image` PNGs, and `ppt_read` never writes.

---

## Use Cases

| Category | Example Prompt |
| :--- | :--- |
| 📊 **Business Review / Debrief** | *"Create a 6-page Q3 e-commerce review deck highlighting GMV growth, funnel conversion, and next quarter strategy."* |
| 💼 **Pitch Deck / Proposal** | *"Draft an 8-page enterprise private AI knowledge base proposal deck with a sleek business-tech aesthetic."* |
| 📢 **Product Launch** | *"Design a product launch deck for a new mobile app, emphasizing key selling points and UX highlights."* |
| 🎓 **Training / Team Guidelines** | *"Create a 5-page agile development & team collaboration handbook deck with a clean, lively style."* |

## Output Files

Each completed task creates a standalone folder inside `ppt-output/`:

- 📄 **`deck.pptx`**: The final native PPT file. Double-click to open in PowerPoint, Keynote, or WPS for presentation or direct editing.
- 🧾 **`outline.json` / `design-plan.json` / `deck.html` (or `deck.svg`)**: the content plan, the Art Direction, and the editable design source.
- 📊 **`report.json`**: the machine quality report (structural, render, automatic visual, and model visual layers); **`visual-review.template.json`** is the starter review template, **`visual-review.json`** is the completed review (the last authored non-template review replaced by the HTML lane is archived as **`visual-review.previous.json`**), and **`deck-patch.json`** records the revision mode, pages, and edit details.
- 🖼️ **`preview/`**: High-resolution image previews of each slide, convenient for quick mobile browsing and sharing.
- 📁 **`assets/`**：Image assets and charts used in the deck, complete with attribution and license tracking.

## Multi-Agent Workflow

A deck can also be produced by several agents working in parallel: one scouting images, one gathering source material, one authoring the frame (outline + Art Direction), and a lead agent that integrates, verifies, and delivers the PPTX. The plugin supplies a fixed 23-tool core (plus the 7-tool Office document lane when the host mounts `dsh-office-tools`) and a strictly validated artifact contract; the split itself is arranged at the session layer. The PPT-mode tool surface is locked down: inherited tools outside the allowed surface are denied, and foreign tools mounted later by other plugins are dynamically denied during the audit with a warning (`run_code` is the host's PTC transport and is outside that audit); the Office document lane is the only optional allowed surface.

- 🔍 **Image scout**: writes image candidates into a candidate pool only, never into the artifact directory. Searching and freezing are separate steps — freezing belongs to the lead agent.
- 📚 **Research agent**: writes sourced notes and structured data points only.
- 🧭 **Frame agent**: produces the outline payload and Art Direction only; it creates no deliverable files.
- 🎯 **Lead agent**: owns the outline, design source, conversion, and final rendered-slide review.

Roles, inputs and outputs, write boundaries (who writes `outline.json`, who writes `deck.html`, who only produces a candidate list), dependency order, and failure fallbacks — including the real case of "image sources unavailable → fall back to a zero-external-link vector design" — are documented in **[Multi-Agent Workflow](docs/agent-workflow.md)** (the document is written in Chinese).

## FAQ

<details>
<summary><b>Q: Will the generated PPT have missing fonts or broken layouts in Office / WPS?</b></summary>
The plugin only uses fonts installed on the current machine (registry recommendations plus the installed inventory) and performs deterministic substitution and validation in `ppt_outline` / `html_create` against what is actually installed — but it **does not embed fonts in the PPTX**. Opening the deck on a machine without those fonts makes PowerPoint / Keynote / WPS substitute their own, so the layout may shift. For cross-machine fidelity, install the font on the target machine with `ppt_fonts(install_path=...)`, or ship the font file alongside the deck and install it there.
</details>

<details>
<summary><b>Q: Can I export the slides to PDF or present directly?</b></summary>
Yes! The output is a standard <code>.pptx</code> file. You can enter presenter mode in PowerPoint, Keynote, or WPS, or export directly to PDF or speaker notes.
</details>

<details>
<summary><b>Q: How can I adjust slides if I want changes?</b></summary>
You have two flexible options:
1. **Chat with AI**: Ask the AI directly in the conversation (e.g., "Change the slide 3 headline to ..." or "Change slide 3 to a bar chart comparison"); for text, colour, and position/size tweaks the plugin edits in place with `ppt_update(element_edits=[...])`, preserving other pages and hand edits, while structural changes re-lay out whole pages;
2. **Edit Locally**: Open <code>deck.pptx</code> directly and modify text, swap images, or tweak layouts like any standard slide deck.
</details>

## Reference projects and credits

This plugin is not built from scratch. The table below lists only the third-party projects and public design references that **actually made it into the product** (each one is verifiable in `src/`); anything not listed is not used.

### Runtime dependencies (really imported)

| Project | Version | Role in this plugin |
| --- | --- | --- |
| [PptxGenJS](https://github.com/gitbrent/PptxGenJS) | `4.0.1` | Main engine for native, editable PPTX output (text / shapes / charts / tables); entrance animations and transitions are injected at XML level after it writes the package |
| [fflate](https://github.com/101arrowz/fflate) | `0.8.3` | Unpacking and rewriting the PPTX (zip) package, deflate compression |
| [fontkit](https://github.com/foliojs/fontkit) | `2.0.4` | Enumerating installed fonts, PANOSE / spacing class / embedding-permission parsing |
| [happy-dom](https://github.com/capricorn86/happy-dom) | `20.0.11` | DOM used to validate HTML slides; imported on demand so host startup stays light |
| [playwright-core](https://github.com/microsoft/playwright) | `1.62.1` | Read-only research pages: visit / click / scroll and screenshot |
| [sharp](https://github.com/lovell/sharp) | `^0.35.3` (required peer, uses the DSH host singleton) | Image processing and normalisation |
| [zod](https://github.com/colinhacks/zod) / [schemastery](https://github.com/shigma/schemastery) | `4.4.3` / `3.18.0` | Schema validation for artifact contracts and plugin config |

> Each dependency keeps its own licence (PptxGenJS / fflate / fontkit / happy-dom / zod are MIT; playwright and sharp are Apache-2.0). This repository does not copy or redistribute their source; it only depends on them.

### External programs (not code dependencies; platform fallbacks)

| Source | Role |
| --- | --- |
| Microsoft PowerPoint / Apple Keynote | Primary backend for high-fidelity re-render and per-slide visual review |
| LibreOffice (plus Poppler `pdftoppm` on the Windows / Linux fallback path) | Cross-platform render fallback |
| Python 3 (local interpreter, bounded by the DSH sandbox and timeouts) | Data charts and image analysis |
| Openverse, Wikimedia Commons | Primary and fallback sources for royalty-free images in `image_search` |

### Public design references used directly

| Source | Use |
| --- | --- |
| Public palettes of IBM Carbon, Tailwind CSS, Radix Colors and Microsoft Fluent 2; Color Hunt and uiGradients for colours and gradients | Colour, gradient and typography sources for the 13 built-in themes |
| WCAG 2.1 AA (≥4.5:1) | The measured contrast rule applied to every background × body / accent colour pair |

### Host SDK

The `@deepseek-ai/*` packages (`cordis`, `dsh-agent-preset-registry`, `dsh-agent-preset`, `dsh-sandbox`, `dsh-subprocess`, `dsh-tools`, `dsh-tool-registry-native`, …) are the DeepSeek Harness host contract. They are declared as `peerDependencies` (DSH packages at `^0.4.0-alpha.1`, `@deepseek-ai/cordis` at `^4.2.2-alpha.3`) and are not shipped with this plugin; compatibility is decided by `engines.dsh` (`^0.4.0-alpha.1`).

## Development and testing

```bash
pnpm install
pnpm run typecheck        # tsc --noEmit
pnpm run test:unit        # the default pnpm test does the same: tests/unit and tests/contract only
pnpm run test:integration # real subprocesses, browsers, OOXML and renderers (depends on the local machine)
pnpm run build            # produces lib/ (committed so git installs need no build step)
pnpm run test:e2e         # smoke tests against the built lib/ plus a real DSH launcher bundle composition (build first)
pnpm run test:all         # every suite (unit + contract + integration + e2e)
pnpm run pack:check       # npm pack --dry-run; confirms the docs/ and assets/ linked from the READMEs ship
```

CI (`.github/workflows/ci.yml`) runs typecheck → `test:unit` → build → checks that `lib/` matches a fresh build → `test:e2e` → `pack:check`. If you change `src/`, run `pnpm run build` and commit `lib/` as well, or the `git status --porcelain -- lib` check fails.

## License

This project is licensed under the [MIT License](LICENSE).

DSH PPT originated from [yejiming/dsh-ppt](https://github.com/yejiming/dsh-ppt): the original copyright stays with its author, and this project's changes since 0.4.0 are released under MIT as well. Built-in theme colours are drawn from the public palettes of IBM Carbon, Tailwind CSS, Radix Colors and Microsoft Fluent 2; third-party runtime dependencies keep their own licences (see [Reference projects and credits](#reference-projects-and-credits)).
