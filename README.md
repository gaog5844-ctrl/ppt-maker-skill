# ppt-maker — 原生动效 PPT 制作 Agent Skill

> **拒绝满屏静态文字墙！**  
> 一套跨平台、零付费 API、100% 开源可复刻的 AI Agent 技能包：**全面全方向访谈 → PPT-Ready 纯净 HTML 原型调试 → 用户确认 → 零猜坐标 1:1 原生 ECMA-376 OpenXML `.pptx` 复刻**。

---

## 一、核心能力与流程

```mermaid
flowchart LR
    A["1. 全面访谈 (6维度 + 分镜)"] --> B["2. PPT-Ready 纯净 HTML 原型"]
    B --> C["3. 浏览器调试 ←/→ & 用户确认"]
    C --> D["4. extract_html_spec 零猜坐标提取"]
    D --> E["5. 1:1 原生 OpenXML .pptx 复刻"]
    E --> F["6. 自动验收 + 双文件同目录交付"]
```

- **高粒度逐条点击聚焦**：每个独立要点、卡片、数字、推导步、图表图层默认独立触发 `clickEffect`（单页可至 6–8 步），配合 `replace-stage` 原位退出+浮入接力，彻底告别满屏堆字。
- **零猜坐标 1:1 复刻**：HTML 原型严格遵守 `1920×1080px` ↔ `13.333"×7.5"` 契约，禁用毛玻璃/WebGL/3D 透视；通过 `extract_html_spec.py` 自动提取精确英寸坐标、色值、字号、SVG 曲线采样点与动效清单，复刻成全元素可编辑的原生 `.pptx`。
- **不预设固定色板**：支持通过 `extract_theme.py` 自动从参考图 / 参考 `.pptx` / 参考 `.html` 提取 `ThemeTokens`，或由用户按主题点选配色。
- **跨平台自动适配**：自动检测 Windows PowerPoint COM / LibreOffice / 纯 OpenXML 校验后端，内置 PyPI 清华镜像回退与 Chromium 自动探测。

---

## 二、一句话部署（给豆包工作版 / WorkBuddy / Claude Code / Antigravity）

直接复制下面整句话发给你的 AI Agent：

> 请帮我完整部署这个开源 PPT 制作 Skill：仓库地址是 `https://github.com/gaog5844-ctrl/ppt-maker-skill`（Release ZIP：`https://github.com/gaog5844-ctrl/ppt-maker-skill/releases/latest/download/ppt-maker.zip`）。请先阅读仓库里的 `INSTALL_FOR_AI.md`，把**整个仓库（含 `SKILL.md`、`scripts/`、`references/`、`examples/`、`requirements.txt`）**完整克隆或解压到你支持的技能目录（如 `~/.workbuddy/skills/ppt-maker`、`~/.agents/skills/ppt-maker`、`~/.claude/skills/ppt-maker` 或 `~/.gemini/config/skills/ppt-maker`，严禁只复制单个 `SKILL.md`），然后运行 `python "<SKILL_DIR>/scripts/setup_env.py"` 完成依赖检查与端到端自检，直到看到 `SETUP_OK: ALL CHECKS PASSED` 再告诉我部署完成。

---

## 三、免终端 GUI 手动导入（适用于受限桌面客户端）

1. 直接下载 Release 压缩包：[ppt-maker.zip](https://github.com/gaog5844-ctrl/ppt-maker-skill/releases/latest/download/ppt-maker.zip)（根目录直接包含 `SKILL.md`，无需二次解压重打包）。
2. 在 **豆包工作版**（「插件·技能·伙伴 → 技能 → 添加/上传技能」）或 **WorkBuddy**（「专家·技能·连接器 → 添加/上传技能」）中直接上传 `ppt-maker.zip`。
3. 首次触发时让 AI Agent 运行一次 `python "<SKILL_DIR>/scripts/setup_env.py"` 完成依赖与浏览器自检。

---

## 四、目录结构

```text
ppt-maker-skill/
├── SKILL.md                           # 通用多 Agent 核心指令（3 道硬门禁 + 7 步 SOP）
├── INSTALL_FOR_AI.md                  # 面向 AI Agent 的自动部署与自检手册
├── README.md                          # 使用说明与一句话部署提示词
├── requirements.txt                   # Python 依赖声明
├── LICENSE                            # MIT License
├── scripts/
│   ├── setup_env.py                   # 一键环境检测、依赖安装（含清华源回退）与端到端自检
│   ├── ooxml_anim.py                  # 原生 ECMA-376 <p:transition> / <p:timing> 动画引擎
│   ├── ppt_components.py              # ThemeTokens 参数化 DrawingML 组件库
│   ├── extract_theme.py               # 参考 .pptx / .html / 图片配色字体提取器
│   ├── extract_html_spec.py           # PPT-Ready HTML 契约校验 & 精确坐标/动效 JSON 提取器
│   ├── verify_pptx.py                 # 跨平台 OpenXML / PowerPoint COM / LibreOffice 验收器
│   └── verify_com.ps1                 # Windows PowerPoint 16.0 COM 放映步进与 PNG 导出脚本
├── references/
│   ├── interview_checklist.md         # 6 维度全面开工访谈与分镜确认清单
│   ├── html_prototype_contract.md     # 1920x1080 纯净 HTML 播放器骨架与 1:1 动效契约
│   ├── animation_cookbook.md          # 高粒度点击、同位替换、曲线光点、旋转表盘配方
│   └── design_and_layout_rules.md     # 安全网格、>=14pt/12pt 字号底线与留白规范
└── examples/
    ├── LLM原理版_动效复刻.pptx         # 10 页 / 34 步原生点击聚焦金标准示范成品
    └── reference_build_llm.py         # 复杂多阶段原生动效构建代码参考
```

---

## 五、开源协议

[MIT License](./LICENSE)
