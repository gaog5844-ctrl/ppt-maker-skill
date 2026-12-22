# AI Agent 自动部署说明书 (`INSTALL_FOR_AI.md`)

> 本文件专为接收用户“一句话部署”指令的 AI Agent（**豆包工作版、WorkBuddy、Claude Code、Cursor、Antigravity** 等）编写。请严格按以下 4 步执行，**不得跳过任何一步，不得只下载单个 `SKILL.md` 文件**。

---

## Step 1：获取完整技能包（严禁只下载 `SKILL.md`）

仓库地址：`https://github.com/gaog5844-ctrl/ppt-maker-skill`  
Release ZIP 直链：`https://github.com/gaog5844-ctrl/ppt-maker-skill/releases/latest/download/ppt-maker.zip`

根据当前宿主环境选择对应目标技能目录（记为 `<SKILL_DIR>`）：
- **WorkBuddy**：`~/.workbuddy/skills/ppt-maker`（Windows: `%USERPROFILE%\.workbuddy\skills\ppt-maker`）
- **通用 Agent / 豆包工作版**：`~/.agents/skills/ppt-maker`（或宿主客户端指定的本地 skills 目录）
- **Claude Code**：`~/.claude/skills/ppt-maker`
- **Antigravity**：`~/.gemini/config/skills/ppt-maker`

优先用 Git 完整克隆整个仓库（确保 `SKILL.md` 位于 `<SKILL_DIR>/SKILL.md`）：
```bash
git clone --depth 1 https://github.com/gaog5844-ctrl/ppt-maker-skill.git "<SKILL_DIR>"
```
若无 `git` 命令，请下载并解压 Release ZIP（该 ZIP 根目录直接包含 `SKILL.md`、`scripts/`、`references/`、`examples/`，无多余外层文件夹）：
- macOS / Linux：
  ```bash
  mkdir -p "<SKILL_DIR>" && curl -L https://github.com/gaog5844-ctrl/ppt-maker-skill/releases/latest/download/ppt-maker.zip -o /tmp/ppt-maker.zip && unzip -o /tmp/ppt-maker.zip -d "<SKILL_DIR>"
  ```
- Windows PowerShell：
  ```powershell
  New-Item -ItemType Directory -Force -Path "<SKILL_DIR>" | Out-Null
  Invoke-WebRequest -Uri "https://github.com/gaog5844-ctrl/ppt-maker-skill/releases/latest/download/ppt-maker.zip" -OutFile "$env:TEMP\ppt-maker.zip"
  Expand-Archive -Path "$env:TEMP\ppt-maker.zip" -DestinationPath "<SKILL_DIR>" -Force
  ```

---

## Step 2：确认目录完整度

检查 `<SKILL_DIR>` 下必须同时存在：
- `SKILL.md`
- `requirements.txt`
- `scripts/`（含 `setup_env.py`, `ooxml_anim.py`, `ppt_components.py`, `extract_theme.py`, `extract_html_spec.py`, `verify_pptx.py`, `verify_com.ps1`）
- `references/`（含 `interview_checklist.md`, `html_prototype_contract.md`, `animation_cookbook.md`, `design_and_layout_rules.md`）
- `examples/`（含 `LLM原理版_动效复刻.pptx`, `reference_build_llm.py`）

---

## Step 3：运行一键部署与端到端自检脚本

```bash
python "<SKILL_DIR>/scripts/setup_env.py"
```
*(若为 Windows 且希望同时验证本机 PowerPoint COM，可加上 `--with-com` 参数。)*

该脚本会自动完成：
1. 15 个必需文件完整性校验；
2. 安装缺失的 Python 依赖（`python-pptx`, `lxml`, `Pillow`, `playwright`, `matplotlib`，默认源失败时自动切换清华镜像）；
3. 探测系统 Chrome/Edge，若均无则自动安装 Playwright Chromium；
4. 探测桌面渲染后端（Windows PowerPoint COM / LibreOffice / OpenXML）；
5. 执行完整端到端自检：`extract_theme.py` → `verify_pptx.py` 验证示范 `.pptx` → 临时生成 2 页 PPT-Ready HTML → `extract_html_spec.py --validate --out` → 用 `ooxml_anim.py` + `ppt_components.py` 复刻 `.pptx` → `verify_pptx.py` 校验通过。

**只有当命令退出码为 `0` 且输出末尾包含 `SETUP_OK: ALL CHECKS PASSED` 时，才算部署成功！**

---

## Step 4：向用户汇报部署结果

向用户简洁汇报：
1. `<SKILL_DIR>` 实际安装路径（以及是否已注册到宿主技能列表）；
2. 已核验的文件数（`15/15`）、检测到的无头浏览器与幻灯片渲染后端；
3. `SETUP_OK: ALL CHECKS PASSED` 自检结果；
4. 提醒用户后续直接说“帮我做一个 PPT / 把这篇演讲稿做成动效 PPT”即可自动触发完整流程（全面访谈 → PPT-Ready HTML 预览调试 → 用户确认 → 1:1 原生 `.pptx` 复刻）。
