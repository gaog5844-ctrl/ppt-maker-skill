# PPT-Ready 纯净 HTML 原型契约 (`html_prototype_contract.md`)

> 目的：**先在浏览器里快速探索创意、打磨排版与高粒度点击动效节奏，确认 100% 满意后再 1:1 无损复刻为原生 `.pptx`**。
> 只要 HTML 原型严格遵守本契约，运行 `scripts/extract_html_spec.py` 即可零 Token 校验并导出精确英寸坐标与动效清单，复刻 `.pptx` 时**零猜坐标、零视觉落差、零二次返工**。

---

## 1. 画布与单位 1:1 换算规则

- **舞台尺寸**：每一页 `<section class="slide">` 固定为 **`1920px × 1080px`**，外层通过 `transform: scale(min(100vw / 1920, 100vh / 1080))` 居中自适应铺满浏览器视口。
- **纯净播放界面**：**严禁添加底部调试工具栏、步骤序号角标或浮动 HUD**，保持纯画面展示；仅响应键盘快捷键：
  - `ArrowRight` / `Space` / `ArrowDown` / 左键点击：推进一步（若当前页步数已满则翻下一页）
  - `ArrowLeft` / `ArrowUp`：回退一步（若在当前页第 0 步则返回上一页终态）
  - `Home` / `End`：跳至首页 / 尾页
  - `F`：切换浏览器全屏
- **精确换算公式（`1920×1080 px` ↔ `13.333" × 7.5"` / `960×540 pt`）**：
  - 坐标与尺寸：`inches = px / 144.0`（例如 `94px ≈ 0.653"`, `1920px = 13.3333"`, `1080px = 7.5"`）
  - 字号：`pt = px * 0.5`
    - 脚注 / 页码硬底线：**`>= 24px`**（对应 `>= 12pt`，`extract_html_spec.py --validate` 会拦截 `< 24px`）
    - 正文 / 卡片内容：**`>= 28px`**（对应 `>= 14pt`）
    - 内页主标题：`56px – 68px`（`28 – 34pt`）
    - 封面大标题：`80px – 96px`（`40 – 48pt`）
  - 字体族：`"Segoe UI", "Microsoft YaHei", sans-serif`；代码/数字/页码：`"Consolas", monospace`。

---

## 2. 1:1 原生动效 `data-*` 属性契约表

所有页面和动效元素必须声明以下标准属性，与 `scripts/ooxml_anim.py` 一一对应：

### 2.1 页面级属性（`<section class="slide">`）
| 属性 | 必填 | 示例值 | 对应 PowerPoint `<p:transition>` |
|---|:---:|---|---|
| `data-slide` | 是 | `"1"`, `"2"` | 幻灯片序号 |
| `data-transition` | 是 | `"fade"`, `"push(l)"`, `"push(r)"`, `"wipe(r)"`, `"cover(l)"`, `"split"`, `"zoom"` | `tl.finalize(slide, transition_tag=..., transition_attrs=...)` |
| `data-max-step` | 是 | `"6"` | 当前页总点击次数（`1..N`） |

### 2.2 元素级属性（与 `ooxml_anim.py` 1:1 映射）
| `data-anim` 值 | 对应 `SlideTimeline` 方法 | 配合属性 |
|---|---|---|
| `fade-in` | `tl.fade_in(spid, dur_ms, delay_ms)` | `data-step="N"`, 可选 `data-dur`, `data-delay` |
| `fade-out` | `tl.fade_out(spid, dur_ms, delay_ms)` | `data-exit-step="M"`（初始可见元素纯退场时不写 `data-step`） |
| `float-in` | `tl.float_in(spid, dur_ms, delay_ms)` | `data-step="N"`（默认轻微上浮淡入） |
| `fly-in` | `tl.fly_in(spid, direction, dur_ms, delay_ms)` | `data-step="N"`, `data-dir="bottom\|top\|left\|right"` |
| `wipe-in` | `tl.wipe_in(spid, direction, dur_ms, delay_ms)` | `data-step="N"`, `data-dir="right\|left\|up\|down"` |
| `scale-in` | `tl.scale_in(spid, dur_ms=...)` | `data-step="N"` |
| `scale-pulse` | `tl.scale_pulse(spid, dur_ms=...)` | `data-step="N"`（不隐藏初始形状，仅在点击时脉冲强调） |
| `rotate-by` | `tl.rotate_by(spid, deg_delta, dur_ms)` | `data-step="N"`, `data-rotate-deg="95"` 或 `data-rotate-steps="2:45,4:65"` |
| `color-shift` | `tl.color_change(spid, hex_rgb, dur_ms)` | `data-step="N"`, `data-color-to="#E8EEFB"` |
| `packet-travel` | `tl.packet_travel(spid, path_str, pts_types, dur_ms)` | `data-step="N"`, `data-path-ref="#route-1"`（关联同页 `<svg><path id="route-1">`） |
| `replace-stage` | `tl.replace_stage(old_spid, new_spid)` | 旧元素设 `data-exit-step="N"`，同位新元素设 `data-step="N"` + `data-anim="fade-in\|float-in\|scale-in"` |

- **语义辅助属性**：
  - `data-role="card | pill | text | bar-track | bar-fill | dial | needle | dot | image | route"`（帮助 `extract_html_spec.py` 保留组件角色）
  - `data-decor="true"`（标记刻意跨出画布边缘的装饰圆弧等，避免越界检查误报）

---

## 3. 禁用 CSS / DOM 黑名单（零 PPTX 复刻落差防线）

为保证 HTML 呈现效果能够 **100% 在原生 PowerPoint 中复刻**，严禁在 HTML 原型中使用以下前端黑魔法：
1. **禁止毛玻璃与实时模糊**：`backdrop-filter`、`-webkit-backdrop-filter`、`filter: blur(...)`（请改用纯半透明填充 `rgba(...)` 对应 `set_shape_fill_alpha`）。
2. **禁止 Canvas / WebGL 粒子**：`<canvas>`、`webgl`（请改用原生矢量卡片 + SVG 路径 + `packet-travel` 光点）。
3. **禁止 CSS 3D 透视变换**：`perspective`、`rotateX(...)`、`rotateY(...)`、`translateZ(...)`（仅允许 2D `rotate(...)` 与缩放平移）。
4. **禁止复杂多边形 `clip-path` 动画或 `mix-blend-mode`**。
5. **禁止过小字号**：任何可见文字不得小于 **`24px`**（`12pt`）。

---

## 4. 极简纯净 HTML 播放器骨架（开箱即用）

每次创建 HTML 原型时，直接使用以下纯净零工具栏骨架（只需填充 `ThemeTokens` CSS 变量和 `<section class="slide">` 内容）：

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Deck Title</title>
<style>
  :root {
    --bg: #FFFFFF;
    --surface: #F6F7F9;
    --ink: #0F172A;
    --muted: #64748B;
    --divider: #D6DCE5;
    --accent: #2563EB;
    --accent-pale: #E0EBFF;
    --accent2: #EA580C;
    --accent2-pale: #FDECE3;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body {
    width: 100%; height: 100%; overflow: hidden;
    background: #111317;
    display: flex; align-items: center; justify-content: center;
    font-family: "Segoe UI", "Microsoft YaHei", sans-serif;
    user-select: none;
  }
  #stage-viewport {
    width: 1920px; height: 1080px;
    position: relative; overflow: hidden;
    transform-origin: center center;
    background: var(--bg);
  }
  .slide {
    position: absolute; inset: 0;
    width: 1920px; height: 1080px;
    background: var(--bg); color: var(--ink);
    opacity: 0; pointer-events: none;
    transition: opacity 0.35s ease, transform 0.35s ease;
  }
  .slide.active { opacity: 1; pointer-events: auto; z-index: 2; }
  .slide[data-transition="push(l)"] { transform: translateX(60px); }
  .slide.active[data-transition="push(l)"] { transform: translateX(0); }

  /* 1:1 PPT-Ready Animation Primitives */
  [data-step]:not([data-anim="scale-pulse"]):not([data-anim="rotate-by"]):not([data-anim="color-shift"]) {
    opacity: 0;
    transition: opacity 0.4s ease, transform 0.45s cubic-bezier(0.22, 1, 0.36, 1), clip-path 0.45s ease;
  }
  [data-anim="float-in"] { transform: translateY(42px); }
  [data-anim="fly-in"][data-dir="bottom"] { transform: translateY(65px); }
  [data-anim="fly-in"][data-dir="top"] { transform: translateY(-65px); }
  [data-anim="fly-in"][data-dir="left"] { transform: translateX(-65px); }
  [data-anim="fly-in"][data-dir="right"] { transform: translateX(65px); }
  [data-anim="scale-in"] { transform: scale(0.68); }
  [data-anim="wipe-in"][data-dir="right"], [data-anim="wipe-in"]:not([data-dir]) {
    clip-path: inset(0 100% 0 0);
  }
  [data-anim="wipe-in"][data-dir="down"] { clip-path: inset(0 0 100% 0); }

  .is-shown {
    opacity: 1 !important;
    transform: translate(0, 0) scale(1) !important;
    clip-path: inset(0 0 0 0) !important;
  }
  .is-exited {
    opacity: 0 !important;
    pointer-events: none !important;
    transition: opacity 0.25s ease !important;
  }
  .is-pulsed { animation: pptPulse 0.48s ease; }
  @keyframes pptPulse { 0%, 100% { transform: scale(1); } 50% { transform: scale(1.05); } }
</style>
</head>
<body>
<div id="stage-viewport">
  <!-- Slides go here -->
</div>
<script>
(() => {
  const vp = document.getElementById("stage-viewport");
  const slides = Array.from(document.querySelectorAll(".slide"));
  let curSlide = 0, curStep = 0;

  function fit() {
    if (document.body.dataset.extracting === "1") { vp.style.transform = "none"; return; }
    const s = Math.min(window.innerWidth / 1920, window.innerHeight / 1080);
    vp.style.transform = `scale(${s})`;
  }
  window.addEventListener("resize", fit);

  function maxStepOf(idx) {
    const sl = slides[idx];
    if (!sl) return 0;
    const explicit = parseInt(sl.dataset.maxStep || "0", 10);
    let m = Number.isNaN(explicit) ? 0 : explicit;
    sl.querySelectorAll("[data-step],[data-exit-step]").forEach(el => {
      m = Math.max(m, parseInt(el.dataset.step || "0", 10) || 0, parseInt(el.dataset.exitStep || "0", 10) || 0);
    });
    return m;
  }

  function applyState() {
    slides.forEach((sl, idx) => {
      sl.classList.toggle("active", idx === curSlide);
      if (idx !== curSlide) return;
      sl.querySelectorAll("[data-step],[data-exit-step],[data-rotate-steps]").forEach(el => {
        const anim = el.dataset.anim || "fade-in";
        const enterAt = parseInt(el.dataset.step || "0", 10) || 0;
        const exitAt = parseInt(el.dataset.exitStep || "0", 10) || 0;
        const isEmph = ["scale-pulse", "rotate-by", "color-shift"].includes(anim);

        if (!isEmph && enterAt > 0) el.classList.toggle("is-shown", curStep >= enterAt);
        if (exitAt > 0) el.classList.toggle("is-exited", curStep >= exitAt);
        if (anim === "scale-pulse") el.classList.toggle("is-pulsed", curStep === enterAt && enterAt > 0);
        if (anim === "color-shift" && el.dataset.colorTo) {
          if (!el.dataset.origBg) el.dataset.origBg = el.style.backgroundColor || "";
          el.style.backgroundColor = (curStep >= enterAt && enterAt > 0) ? el.dataset.colorTo : el.dataset.origBg;
        }
        if (anim === "rotate-by") {
          const base = parseFloat(el.dataset.initDeg || "0") || 0;
          let deg = base;
          if (el.dataset.rotateSteps) {
            el.dataset.rotateSteps.split(",").forEach(pair => {
              const [st, d] = pair.split(":").map(Number);
              if (curStep >= st) deg += d;
            });
          } else if (enterAt > 0 && curStep >= enterAt) {
            deg += parseFloat(el.dataset.rotateDeg || "0") || 0;
          }
          el.style.transform = `rotate(${deg}deg)`;
        }
      });
    });
  }

  function next() {
    if (curStep < maxStepOf(curSlide)) { curStep++; applyState(); }
    else if (curSlide < slides.length - 1) { curSlide++; curStep = 0; applyState(); }
  }
  function prev() {
    if (curStep > 0) { curStep--; applyState(); }
    else if (curSlide > 0) { curSlide--; curStep = maxStepOf(curSlide); applyState(); }
  }

  document.addEventListener("keydown", e => {
    if (["ArrowRight", "Space", " ", "ArrowDown", "PageDown"].includes(e.key) || e.code === "Space") { e.preventDefault(); next(); }
    else if (["ArrowLeft", "ArrowUp", "PageUp"].includes(e.key)) { e.preventDefault(); prev(); }
    else if (e.key === "Home") { curSlide = 0; curStep = 0; applyState(); }
    else if (e.key === "End") { curSlide = slides.length - 1; curStep = maxStepOf(curSlide); applyState(); }
    else if (e.key.toLowerCase() === "f") {
      if (!document.fullscreenElement) document.documentElement.requestFullscreen?.();
      else document.exitFullscreen?.();
    }
  });
  vp.addEventListener("click", next);

  window.__PPT_READY__ = {
    goTo(slideIdx, step) { curSlide = slideIdx; curStep = step; applyState(); },
    slideCount() { return slides.length; },
    maxStep(idx) { return maxStepOf(idx); }
  };

  fit();
  applyState();
})();
</script>
</body>
</html>
```

---

## 5. 省 Token 调试规程

1. **HTML 初稿与改稿阶段**：
   - 生成或用 `edit_file` 局部修改 `<name>.html` 后，仅运行 **0-Token 契约校验**：
     ```powershell
     python "<SKILL_DIR>/scripts/extract_html_spec.py" "<name>.html" --validate
     ```
   - 严禁在 HTML 调试期间启动 PowerPoint COM 或反复截取多页大图送入多模态读图——请直接交由用户在浏览器按 `←/→` 实时试播并集中反馈修改意见。
2. **用户确认定稿后（一步精准转 `.pptx`）**：
   - 运行 `extract_html_spec.py "<name>.html" --validate --out deck_spec.json` 导出精确英寸坐标、颜色、字号、SVG 路径采样点与点击动效清单。
   - 严格按 `deck_spec.json` 编写 `build_deck.py` 调用 `ooxml_anim.py` + `ppt_components.py` 一次性生成 `<name>.pptx`，并把 `<name>.html` 原样保留在 `<name>.pptx` 同目录。
