---
name: ppt-maker
version: 1.0.0
description: >-
  PPT制作与原生动效 PPTX 专家（全方向访谈 + PPT-Ready 纯净 HTML 原型调试 + Python 原生 ECMA-376 OpenXML 1:1 复刻引擎）。
  当用户要求制作 PPT、美化或重做演示文稿、将演讲稿/文档/HTML/大纲转为带有原生动画与页面切换的可编辑 .pptx，
  或希望先通过纯净 HTML 快速打磨动效再 1:1 复刻为高粒度逐条点击聚焦的 .pptx 时触发使用。
  Use this skill whenever the user asks to create, redesign, animate, or convert outlines/scripts/HTML into editable native animated PowerPoint (.pptx) decks.
---

# PPT制作专家 (`ppt-maker`)

> **路径约定**：本技能根目录记为 **`<SKILL_DIR>`**（即当前 `SKILL.md` 文件所在的目录）。所有脚本、参考手册与示范样例均以 `<SKILL_DIR>` 相对路径定位（严禁写死任何特定用户的绝对路径）。
> **首次使用 / 跨设备运行前**：若未确认环境依赖，请先执行一次：
> ```bash
> python "<SKILL_DIR>/scripts/setup_env.py"
> ```
> 看到输出 `SETUP_OK: ALL CHECKS PASSED` 即表明本机已具备与源环境 100% 一致的完整能力（依赖检查/安装、Playwright 浏览器检测、主题提取与 HTML→Spec→PPTX 端到端闭环）。

将任意演讲稿、大纲、论文、HTML 讲解稿或素材，制作成**全元素可编辑、零文字墙、按高粒度逐条点击聚焦呈现**的原生动效 `.pptx` 演示文稿（`16:9` 宽屏，`960×540pt` / `12192000×6858000` EMU），默认采用 **「全面全方向访谈 → PPT-Ready 纯净 HTML 预览调试 → 用户确认 → 零猜坐标 1:1 复刻 `.pptx` → 自动验收与双文件交付」** 工作流。

---

## 一、核心铁律（必须严格遵守）

1. **⛔ 门禁 1 — 全面全方向访谈与分镜确认**：
   - 在写任何 HTML 或 `.pptx` 代码前，**必须**按 [interview_checklist.md](./references/interview_checklist.md) 覆盖全部 6 个维度向用户提问并输出逐页分镜与点击剧本（Storyboard），等待用户确认后方可编码（仅当用户明确说“直接出片 / 不用问我”时可跳过）。
2. **⛔ 门禁 2 — PPT-Ready 纯净 HTML 预览、调试与用户明确确认**：
   - 默认先生成严格遵守 [html_prototype_contract.md](./references/html_prototype_contract.md) 的极简纯净单文件 HTML（固定 `1920×1080`、无调试栏/无步骤角标、仅键盘 `←/→/空格/F` 步进、1:1 原生动效白名单、禁用毛玻璃/WebGL/CSS 3D 透视）。
   - 每次生成或局部修改 HTML 后运行零 Token 契约校验 `extract_html_spec.py --validate`。
   - **在用户明确回复“满意 / 确认转 PPT”之前，严禁跳步生成 `.pptx`**（仅当用户明确说“跳过 HTML 直接出 PPTX”或任务极度紧急时例外）。
   - **省 Token 纪律**：HTML 调试轮次只跑零 Token 契约校验，交由用户在浏览器亲自按方向键体验并反馈，避免在未定稿前反复启动桌面软件导出多页大截图。
3. **⛔ 门禁 3 — 零猜坐标提取 Spec → 原生 OpenXML 1:1 复刻 → 自动验收与双文件交付**：
   - 严禁靠肉眼猜坐标或用裸 `python-pptx` 输出静态页面；**必须**先运行 `extract_html_spec.py --validate --out deck_spec.json`，再调用 [ooxml_anim.py](./scripts/ooxml_anim.py) 与 [ppt_components.py](./scripts/ppt_components.py) 生成 100% 匹配 HTML 视觉与点击动效的原生 `.pptx`。
   - **禁止**用整页光栅截图冒充 PPT。
   - 交付前必须通过 `verify_pptx.py` 验收，并将 `<作品名>.html` 保留在 `<作品名>.pptx` 同目录。
4. **拒绝静态文字墙**：永远不把整页内容一次性甩给观众。保持 `>= 40%` 留白，HTML 字号 `>= 24px`（正文 `>= 28px`），PPTX 正文 `>= 14pt`、辅助标注 `>= 12pt`（脚本强制拦截违规）。
5. **默认“高粒度逐条点击”聚焦节奏**：除同一最小视觉单元的伴随元素（如容器与紧邻图标、路径与沿线运动光点）外，**每个独立要点、卡片、数字、推导步骤、图表图层都应设为独立 `clickEffect`**（单页可至 6–8 步）。多阶段原位演进采用 `replace-stage` / `SlideTimeline.replace_stage()` 实现“前项淡出 + 后项浮入”。
6. **不预设写死色板**：严禁擅自套用固定默认颜色。开工前必须先由用户指定风格方向，或运行 [extract_theme.py](./scripts/extract_theme.py) 从用户提供的参考图 / `.pptx` / `.html` 自动提取 `ThemeTokens`。
7. **备注栏克制原则**：除非用户在需求中主动要求写入演讲稿/备注，否则**不要自动向备注栏填充讲稿**。

---

## 二、标准 7 步工作流

### 第 1 步：接收需求、检查环境与提取参考风格
- 若用户在当前环境首次使用本技能，先运行 `python "<SKILL_DIR>/scripts/setup_env.py"` 确认依赖、无头浏览器与端到端自检全部通过。
- 若用户提供了参考图片、`.pptx` 模板或 `.html` 示例，运行主题提取脚本获取 `ThemeTokens` JSON：
  ```bash
  python "<SKILL_DIR>/scripts/extract_theme.py" "<参考文件路径>" --out theme.json
  ```
- 若用户未提供参考文件且未说明风格，准备 2–3 套贴合主题的配色/排版方向备选。

### 第 2 步：执行【门禁 1】全面全方向访谈与分镜确认
- 严格遵循 [interview_checklist.md](./references/interview_checklist.md)，向用户一次清晰确认 6 个维度：
  1. 主题、受众、场合、篇幅与素材源；
  2. 视觉风格与参考色板（含字体与调性）；
  3. 动效节奏与聚焦粒度（默认高粒度逐条点击 6–8 步/页）；
  4. 图表、示意图与视觉插画策略；
  5. 逐页分镜与点击动画剧本（Storyboard：`[Click 1] -> [Click 2] -> ...`）；
  6. 流程与紧急度（常规先 HTML 后复刻 + 全量验收 / 紧急跳过 HTML + 秒级 OpenXML 质检）及是否写入讲稿备注（默认不写）。
- 等待用户确认或微调后进入第 3 步。

### 第 3 步：执行【门禁 2】构建并调试 PPT-Ready 纯净 HTML 原型
- 严格遵循 [html_prototype_contract.md](./references/html_prototype_contract.md) 与 [design_and_layout_rules.md](./references/design_and_layout_rules.md) 编写单文件 `<作品名>.html`（与后续 `.pptx` 同目录）：
  - 极简纯净播放界面（无调试工具条、无角标，键盘 `←/→/空格/F` 步进）；
  - 只用 1:1 原生动效白名单：`fade-in` / `fade-out` / `float-in` / `fly-in` / `wipe-in` / `scale-in` / `scale-pulse` / `rotate-by` / `color-shift` / `packet-travel` / `replace-stage`；
  - 严禁使用 `backdrop-filter`、`filter: blur()`、`<canvas>`、WebGL 或 CSS 3D 透视变换。
- 每次产出或局部修改 HTML 后，运行 **0-Token 契约校验**：
  ```bash
  python "<SKILL_DIR>/scripts/extract_html_spec.py" "<作品名>.html" --validate
  ```
- 将 `<作品名>.html` 交给用户在浏览器按方向键体验并反馈；按反馈局部修改 HTML，**直至用户明确确认满意后再进入第 4 步**。

### 第 4 步：提取精确布局与动效 Spec + 分层素材准备
- 运行零 Token 坐标/样式/SVG 路径抽取脚本（自动把 `1920×1080px` 精确换算为 `13.333"×7.5"` 英寸与 `pt`）：
  ```bash
  python "<SKILL_DIR>/scripts/extract_html_spec.py" "<作品名>.html" --validate --out deck_spec.json
  ```
- 分层素材策略：
  - **结构/流程图**：用 [ppt_components.py](./scripts/ppt_components.py) 绘制原生可编辑矢量卡片、连线（`add_route_polyline`）与光点路径动画（`packet_travel`）。
  - **定量科研/数据图表**：用 Python `matplotlib` 固定同一坐标系分层导出多张 `300 DPI` 透明背景 PNG，同位叠放后绑定逐层 `clickEffect`。
  - **主视觉/概念插画**：优先复用 HTML 已定稿的图片素材；若需新增插画且环境支持生图能力，按当前 `ThemeTokens` 生成风格一致配图。

### 第 5 步：执行【门禁 3】1:1 原生动效 `.pptx` 复刻
- 参阅 [animation_cookbook.md](./references/animation_cookbook.md)，在构建脚本中把 `<SKILL_DIR>/scripts` 加入 `sys.path`，导入 [ooxml_anim.py](./scripts/ooxml_anim.py) 与 [ppt_components.py](./scripts/ppt_components.py)。
- 严格依据 `deck_spec.json` 中的英寸坐标、字号、色值、SVG 采样折线点与 `data-step` 动效序列编写 `build_deck.py`，一次性生成 `<作品名>.pptx`。
- 如需参考复杂多阶段动画（旋转表盘、跨页数据流、原位多层替换）的完整代码范式，可查阅 [reference_build_llm.py](./examples/reference_build_llm.py) 与成品示例 [LLM原理版_动效复刻.pptx](./examples/LLM原理版_动效复刻.pptx)。

### 第 6 步：按紧迫度执行自动验收闭环
- **快速验收（紧急任务）**：
  ```bash
  python "<SKILL_DIR>/scripts/verify_pptx.py" "<作品名>.pptx"
  ```
- **全量跨平台验收（非紧急默认，仅在最终 `.pptx` 跑 1 次）**：
  ```bash
  python "<SKILL_DIR>/scripts/verify_pptx.py" "<作品名>.pptx" --render auto --export-dir "<临时PNG目录>"
  ```
  - Windows 安装了 Microsoft PowerPoint 时自动调用 [verify_com.ps1](./scripts/verify_com.ps1) 执行实机放映点击步进并导出 `1920×1080` PNG；
  - Linux / macOS 安装了 LibreOffice 时自动调用 `soffice` 导出 PDF/PNG；
  - 若均未安装桌面端软件，自动降级为完整的 OpenXML 结构/字号/防重叠/状态机校验并给出提示。
- 确认输出 `VERDICT: PASS`（零 XML 错误、零悬空 `spid`、零 `<12pt` 字体、零同点击态重叠、点击数与 HTML `max_step` 一致）；若有导出 PNG，逐页视觉审查确认无截断、无遮挡、对比度良好后再交付。

### 第 7 步：双文件交付
- **同目录保留双版本**：保留纯净版 `<作品名>.html` 在 `<作品名>.pptx` 同目录，方便跨设备免装 Office 直接网页放映；清理临时 `deck_spec.json` 与临时导图目录。
- 向用户给出 `<作品名>.pptx` 与 `<作品名>.html` 路径、逐页点击步数摘要与验收结果，并友好提醒：包含同位多阶段替换（`replace_stage`）的页面在编辑视图中图层会叠放，按 `F5` 进入幻灯片放映模式即可看到与 HTML 完全一致的逐步聚焦动效。
