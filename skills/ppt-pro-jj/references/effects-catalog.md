# `效果x` 动画调试与结构化可复用模块库

本手册用于 `ppt-pro-jj` 的 **Mode C（单效果调试、确认入库与跨任务复用）**。

> **数据与代码分离原则**：本文件只存人类可读的操作协议与 Schema 说明；**真实的动效台账数据统一存放在 `<vault_dir>\effects.json`**（由 `config.json` 的 `effects_index` 指定，默认随 `<vault_dir>\效果x.pptx` 一起持久化），并通过 `scripts/effects_registry.py` 读写。这样无论插件升级、重装、只读目录挂载还是跨宿主复用，已积累的动效库永不丢失。

---

## 1. 操作协议

### 1.1 调试阶段（用户指令：`效果x：具体步骤...`）
1. 用户给出效果编号 `x`、具体分步操作说明以及图片/图文素材。
2. **严格按用户步骤实现动画与版式**（优先使用原生 PowerPoint 切换、平滑切换 Morph 与 `<p:timing>` 精确时间轴，确保打开即播、流畅无卡顿）。
3. **严禁直接写入 `<vault_dir>`（或用户本地目标目录）**：
   - 将调试版生成到当前会话 Artifact 目录（如 `effect_x_preview.pptx`）。
   - 用 `./scripts/render.py` 导出全部关键页保比例高清 PNG（针对 Morph/动画切换加注起始帧/结束帧说明），向用户呈现视觉效果。
   - **必附动画参数与放映提醒**：由于静态 PNG 无法体现动态路径与时间轴，必须简明列出每个对象对应的 Morph 命名、切换时长、延迟与触发器参数，并提醒用户在本地 PowerPoint 放映验收。
4. **循环修改**：根据用户反馈持续修改并在会话目录重新渲染呈现；每轮结束都向用户确认“是否满意并可存”。

### 1.2 确认入库（用户明确回复：`可存`）
1. 仅在用户明确说出 **`可存`** 后执行正式保存：
   - 默认将最终定稿复制保存为 **`<vault_dir>\效果x.pptx`**（若用户指定了其他保存目录则优先使用用户指定路径；目录不存在时确认创建；覆盖同名文件前向用户说明）。
2. **同步写入结构化台账 `<vault_dir>\effects.json`**（永不直接修改插件目录内文档）：
   - 将提炼好的可复用配方写成临时 JSON 并调用脚本入库（同 `id` 覆盖前须确认，新 `id` 按序追加）：
     ```powershell
     python "<skill_dir>\scripts\effects_registry.py" upsert --record "<scratch_dir>\effect_x.json"
     ```
   - 在最终回复中向用户确认已保存的 `.pptx` 路径及已登记的效果 `id` / `aliases`。

### 1.3 跨会话调用（用户指令：`使用效果x`）
1. 用户给出 `使用效果x`（或对应别名）并附带新的图片或文字素材时，**直接查询 `<vault_dir>\effects.json`**：
   ```powershell
   python "<skill_dir>\scripts\effects_registry.py" get "<效果x或别名>"
   ```
   （列出全部已入库效果：`python "<skill_dir>\scripts\effects_registry.py" list`）
2. 将新素材套入配方规定的图层结构、坐标比例、Morph 命名（`!!`）与 `<p:timing>` 参数中。
3. 仍然先在会话目录生成 PPTX、通过 `validate.py` 校验并用 `render.py` 渲染预览呈现给用户验收（未经确认同样不覆盖 `<vault_dir>` 或目标目录）。

---

## 2. `<vault_dir>\effects.json` 结构化 Schema

`effects.json` 根结构为 `{ "version": 1, "effects": [ ... ] }`，每条效果记录采用强结构化字段，保证条目增多后仍可稳定精确检索：

```json
{
  "id": "effect-1",
  "name": "开场平滑缩放聚焦",
  "aliases": ["效果1", "缩放开场", "hero-zoom"],
  "created_at": "2026-12-14",
  "template_path": "<vault_dir>\\效果1.pptx",
  "required_assets": {
    "images": 1,
    "titles": 1,
    "body_items": 3,
    "notes": "1 张横版主视觉图 + 1 句主标题 + 3 条短文案"
  },
  "compatible_modes": ["Mode A", "Mode B", "Mode C"],
  "canvas": {
    "aspect_ratio": "16:9",
    "slides": 2,
    "layer_order": ["bg_image", "feather_mask", "!!hero", "title_box"]
  },
  "recipe": {
    "transition": "morph",
    "duration_ms": 900,
    "morph_names": ["!!hero", "!!title"],
    "timing_notes": "Slide 1 -> Slide 2 使用 Morph 900ms；标题在切换后 withPrevious 延迟 200ms 淡入"
  },
  "verification_points": [
    "Slide 1 预埋元素完全位于画布外（无边缘穿帮）",
    "本地 PowerPoint 放映确认 !!hero 平滑缩放无闪烁"
  ]
}
```
