# 原生 OpenXML 动效编排手册 (Animation Cookbook)

> 所有示例基于 `scripts/ooxml_anim.py` 与 `scripts/ppt_components.py`，生成**纯原生 ECMA-376 `<p:transition>` 与 `<p:timing>`**，不依赖外挂视频或 VBA，在 Microsoft PowerPoint / WPS 中打开即播、全元素可编辑。
>
> 若采用默认「先 PPT-Ready HTML 原型调试 → 再 1:1 复刻 `.pptx`」流程，请同步对照 [html_prototype_contract.md](./html_prototype_contract.md) 中的 `data-anim` 属性与下方 `SlideTimeline` 方法的精确映射表。

---

## 1. 高粒度逐条点击节奏（单页 6–8 步，随演讲逐句推进）

```python
from ooxml_anim import SlideTimeline, Wave
from ppt_components import ThemeTokens, add_card, add_pill, apply_slide_chrome, new_presentation_16x9

prs = new_presentation_16x9()
slide = prs.slides.add_slide(prs.slide_layouts[6])
apply_slide_chrome(slide, theme, "02 / 08", "01 / CORE ARCHITECTURE")

# 先放静态骨架：标题与导语在进页时直接可见，不参与 bldLst
tl = SlideTimeline()

# 6 个独立卡片/要点：每个都作为单独 1 次点击进入
for i, (title, body) in enumerate(items):
    card = add_card(slide, theme, left=0.65 + (i % 3) * 4.08, top=1.95 + (i // 3) * 2.35, width=3.85, height=2.10, title=title, body=body)
    tl.add_step(tl.float_in(card.shape_id, dur_ms=420))

tl.finalize(slide, transition_tag="push", spd="med", transition_attrs={"dir": "l"})
```

- **规则**：同属一个逻辑最小单元的组合（例如一个卡片和它内部的标题文本框，或一条连线和沿着它跑的光点）放在同一次 `add_step(...)` 中同步显现；**不同观点、不同卡片、不同数据行、不同公式推导步骤必须拆开为独立点击**。

---

## 2. 同位多阶段替换 (`replace_stage`) —— 编辑视图叠层，放映视图丝滑接力

适用于“状态 A → 状态 B → 状态 C”的原位演进（如调参前后对比、分步公式化简、数字跃迁 `1 → 10,000 → 1B+`）：

```python
stage1 = add_pill(slide, theme, 5.2, 3.0, 2.8, 0.8, "Step 1: 随机初始化", tone="surface")
stage2 = add_pill(slide, theme, 5.2, 3.0, 2.8, 0.8, "Step 2: 梯度更新", tone="accent_pale", border_tone="accent")
stage3 = add_pill(slide, theme, 5.2, 3.0, 2.8, 0.8, "Step 3: 收敛输出", tone="accent2_pale", border_tone="accent2")

# stage1 初始可见（不注册 entr）；点击 1 时 stage1 淡出、stage2 浮入；点击 2 时 stage2 淡出、stage3 浮入
tl.add_step(tl.replace_stage(stage1.shape_id, stage2.shape_id, enter_mode="float_in"))
tl.add_step(tl.replace_stage(stage2.shape_id, stage3.shape_id, enter_mode="scale_in"))
```

- **重要特性**：`SlideTimeline` 会自动把纯退出对象（如 `stage1`）排除在 `<p:bldLst>` 之外，保证它**进场即显示**，不会在开场白时消失。

---

## 3. 曲线数据流 + `<p:animMotion>` 移动光点

```python
from ppt_components import add_packet_dot, add_route_polyline, points_to_motion_path, sample_cubic

pts = sample_cubic((3.8, 3.6), (4.6, 3.6), (4.7, 2.8), (5.5, 2.8), steps=14)
line_shp = add_route_polyline(slide, pts, color=theme.rgb("accent"), width_pt=2.0, arrow_end=True)
dot_shp = add_packet_dot(slide, pts[0][0], pts[0][1], color=theme.rgb("accent"), diam_in=0.12)
path_str, pts_types = points_to_motion_path(pts)

# 点击先擦除画线，紧接着光点沿完全同款采样路径飞向终点并淡出
tl.add_click([
    Wave(items=[tl.wipe_in(line_shp.shape_id, direction="right", dur_ms=350)]),
    Wave(delay_ms=150, items=tl.packet_travel(dot_shp.shape_id, path_str, pts_types, dur_ms=650)),
])
```

---

## 4. 旋转仪表指针 (`add_dial_knob` + `rotate_by`)

```python
from ppt_components import add_dial_knob

ring, needle, hub = add_dial_knob(slide, theme, cx=2.4, cy=3.2, diam=0.72, ring_tone="accent", needle_tone="ink", initial_deg=-60.0)
# 点击时指针相对当前角度顺时针偏转 +95°（支持多次点击连续累进旋转）
tl.add_step(tl.rotate_by(needle.shape_id, deg_delta=95.0, dur_ms=700))
```

- **底层原理**：`apply_needle_gradient()` 将 `<a:gradFill>` 插入 `<a:ln>` 之前，令矩形下半段全透明配重、上半段实色，从而保证图形几何中心与表盘圆心重合，绕中心旋转零漂移。

---

## 5. 进度条 / 柱状图向右生长 (`add_progress_row` + `wipe_in`)

```python
from ppt_components import add_progress_row

lbl, track, fill, pct = add_progress_row(slide, theme, 7.2, 2.6, 1.3, 3.2, 0.45, "准确率", 84.0, "84%", bar_tone="accent", highlight=True)
tl.add_step(
    tl.fade_in(lbl.shape_id, 250),
    tl.fade_in(track.shape_id, 250),
    tl.wipe_in(fill.shape_id, direction="right", dur_ms=480, delay_ms=120),
    tl.fade_in(pct.shape_id, 250, delay_ms=260),
)
```

---

## 6. 必须遵守的 PowerPoint OOXML 底层避坑清单

1. **`CT_Slide` 子节点顺序严格固定**：`p:cSld -> p:clrMapOvr -> p:transition -> p:timing -> p:extLst`（`SlideTimeline.finalize()` 已内置处理）。
2. **必须用小写 `calcmode="lin"`**：与 PowerPoint 16.0 实机解析及既有 E2E 校验完全兼容。
3. **`<p:animClr>` 内部必须写 DrawingML `<a:srgbClr val="RRGGBB"/>`**，不能用 PresentationML 命名空间。
4. **`afterEffect` 延时链必须拆成兄弟 `<p:par>`**：`Wave(delay_ms=..., items=[...])` 会自动把每波包装成独立 `<p:par>`，防止 PowerPoint 忽略同一容器内的复合延时。
5. **方向性转场参数**：使用 `tl.finalize(slide, transition_tag="push", spd="med", transition_attrs={"dir": "l"})` 或 `"fade"`。
