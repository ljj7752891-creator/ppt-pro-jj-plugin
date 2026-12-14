---
name: ppt-pro-jj
description: >-
  End-to-end PPT creation, OOXML/Morph-preserving template adaptation, safe PowerPoint rendering QA, and reusable custom animation module director.
  Use whenever the user wants to: (1) create a presentation from scratch through the 5-stage persuasion & style-lock workflow (clarify topic/audience/setting, reverse-engineer outcome-first skeleton and copy, preview 3 style sample images, lock unified style keywords, render & visually QA final PPTX), (2) adapt an existing .pptx template read-only via self-contained OOXML scripts while preserving artwork, charts audit, and Morph transitions, or (3) debug, save ("可存" to <vault_dir>\效果x.pptx or user-specified path), catalog in <vault_dir>\effects.json, and reuse custom PPT animation effects ("效果x" / "使用效果x").
---

# PPT Pro JJ 1.2 (`ppt-pro-jj`)

Orchestrate high-craft presentations with disciplined persuasion logic, strict visual unity, safe native PowerPoint rendering QA, and strict save gating.

> 本文件与 `references/` 中出现的 `<vault_dir>` 一律读取插件根目录（本 `SKILL.md` 上溯三级）下 `config.json` 的 `vault_dir` 字段，并对 `%VAR%`/`$VAR`/`~` 做跨平台展开；未自定义时 Windows 默认 `%USERPROFILE%\Documents\PPT`，macOS / Linux 默认 `~/Documents/PPT`（用户自定义路径优先于系统默认）。动效台账 `<effects_index>` 读取 `config.json` 的 `effects_index`（默认 `<vault_dir>/effects.json`），与插件源码解耦。
> 若 `config.json` 启用 `asset_search.enabled = true`（默认 `false` 保持与 1.2 原行为完全一致），或用户显式要求联网搜图/生图配额耗尽时，可按 [asset-search.md](./references/asset-search.md) 调用独立素材模块；Stage 5 另提供只读风险扫描脚本 `scripts/visual_qa_check.py`（仅输出风险告警与人工验收提示，严禁自动改动字号、颜色、字体、位置、间距、布局或主题）。

## Pre-Flight: 首次运行依赖预检（下载前必须先告知用户）

在任何新环境或新会话**首次调用本插件脚本前**，先运行纯标准库零依赖预检脚本（按目标模式传 `a` / `b` / `c` 或 `all`）：
```bash
python "<skill_dir>/scripts/check_deps.py" --mode all
```
- **返回 `ok: true`（exit 0）**：环境已就绪，直接进入对应模式。
- **返回 `needs_user_consent_to_install: true`（exit 2）**：**严禁静默下载！** 必须先向用户清楚告知：
  1. 缺失的 Python 依赖包及其用途（直接取自输出中的 `missing_required`）；
  2. 将要执行的确切安装命令（`install_command_display`）；
  3. 征得用户明确同意后，再运行 `python "<skill_dir>/scripts/check_deps.py" --mode <a|b|c|all> --install` 自动安装并复检通过。
- 若用户拒绝安装，则只使用纯方法论与文本产出，不强行执行依赖该包的脚本。

## Mode Router

Choose the matching mode based on the user's input:

1. **Mode A — 从零创作 5 步流** (user gives a topic, scenario, or rough prompt without a `.pptx` template): Follow the **5-Stage Flow** below.
2. **Mode B — 已有 `.pptx` 模板套用** (user supplies a `.pptx` file path to adapt): Read [template-ooxml.md](./references/template-ooxml.md) and execute the read-only OOXML preservation pipeline.
3. **Mode C — `效果x` 动画调试与模块库** (user sends `效果x：步骤...` or `使用效果x`): Read [effects-catalog.md](./references/effects-catalog.md) and execute the debug/save/reuse loop.

---

## Mode A: 从零创作 5 步流（3 个硬卡点 + 其余一步到位）

> **No-Early-Design Rule**: Before Stage 1 & Stage 2 are settled, do **not** generate slides, images, or layout specs.
> **Auto-Completion Rule**: Once the 3 hard confirmation gates pass, act as a Senior PPT Visual Designer—auto-complete every remaining detail (layout, typography, palette, lighting, texture, animations) without repeatedly interrupting the user.

### 规模与成本预算策略（按页数自动分档，绝不跳过卡点）
- **精简小稿（`<= 5` 页，如内部周报/短汇报）**：仍保留 3 个硬卡点；Stage 3 风格样图可优先使用真实渲染的 16:9 HTML/PPT 风格样张加速对比（除非用户要求 AI 生图），Stage 5 一次完成全页质检。
- **标准中稿（`6~8` 页）**：按标准 5 步流完整执行。
- **大型长稿（`> 8` 页）**：在 Stage 4 生图与 Stage 5 视觉质检前先向用户提示预计页数与轮次，并严格按 `config.json` 中的 `qa.batch_size`（默认每批 `4` 页）分批交给只读子代理审查，防止单次上下文过载或 Token 激增。

### Stage 1: 提需求定目的（缺失再问，齐全跳过）
Confirm the three core coordinates:
- **【主题】**（讲什么）
- **【观看对象 / 受众】**（给谁看）
- **【使用场景】**（在哪讲、什么场合）

- If any item is missing or ambiguous, pause and ask the user concisely.
- If all three are already clear in the prompt, skip asking and proceed immediately to Stage 2.

### Stage 2: 倒推骨架 + 补全文案 — ⏸️ Hard Gate 1
1. **从最终结果倒推内容**（必须先明确写出）：
   - **1. 这份 PPT 最核心的目的是什么？**
   - **2. 观众看完后必须理解什么？**
   - **3. 希望观众最终做出什么判断、决定或行动？**
2. **输出逐页说服骨架表**：
   `页码 | 本页目的 | 页面标题 | 核心内容 | 希望观众看完产生的理解或判断`
   - 要求：**每页只完成一个沟通任务**，前后层层递进。
3. **自动补齐每页完整 PPT 文案**：直接写出每页可用于上屏的主标题、副标题、精炼要点与关键金句。
   - **严禁编造数据或事实**：若用户尚未提供具体数字、案例或时间线，**禁止杜撰数字或用空洞套话敷衍**，必须显式写入标准缺口标记 `[待填：具体指标/事实，如 Q3 营收同比]`，并在骨架末尾汇总列出全部 `[待填]` 清单请用户补齐（最终交付前 `scripts/validate.py` 会强制拦截未清理的 `待填` 残留）。
4. **暂停等待用户确认骨架、文案与 `[待填]` 数据**后再进入 Stage 3。

### Stage 3: 风格推荐与样图预览 — ⏸️ Hard Gate 2
1. 根据 Stage 1–2 的核心目的与受众场景，推荐 **3 种差异化视觉风格**（如质感方向、冷暖/明暗基调、字体与构图气质）。
2. 为**每种风格生成 1 张代表性样图（共 3 张）**呈现给用户挑选：
   - 优先调用图像生成工具生成（小稿快通道可按需先出高清排版样张）。
   - 若生图配额耗尽或当前宿主无生图工具，立即如实告知用户，并降级为**真实渲染的 PPT/HTML 高清风格样张或离线材质样图**（详见 [visual-director.md](./references/visual-director.md) 的配图与兜底规范），绝不使用带水印图或拼凑违和图。
3. **暂停等待用户选定风格**（或指定修改方向）后锁定风格词。

### Stage 4: 锁定风格词 + 高级视觉出图与生成 PPTX
Read [visual-director.md](./references/visual-director.md) completely before generating assets or slides.
1. **锁定同一套风格词 (`STYLE_LOCK`)**：将用户选定风格的色彩（Hex）、明暗/冷暖对比、光影质感、材质纹理、景别视角与禁忌词固化为不可变模板，**后续所有配图必须原样复制同一套 `STYLE_LOCK` 提示词前缀/后缀**，确保整套幻灯片如出一辙。
2. **高级 PPT 视觉设计师原则**（先判功能，再配视觉）：
   - 默认 `16:9` 宽屏（`960×540` pt，导出默认宽度 `1920px`；若场景指定 `4:3` 或其他画幅则全程保比例）。
   - **按页面功能匹配构图与动效**：标题页（对称/留白压迫感）、内容页（黄金分割/冷暖对比）、流程页（对角线/递进节奏）、数据页（清晰层级/重点突出），做到不同但统一。
   - **出图补质感**：按风格实际需要叠加通透光影、柔光+纸质纹理、羽化渐变遮罩等空间层次；不机械套模板、不堆砌装饰、不滥用廉价炫光。
   - 优先使用原生 PowerPoint **平滑切换 (Morph)** 与克制入场动画（若用户提供了参考视频，对齐其节奏与镜头语言）。
3. **生成可编辑 `.pptx`** 到当前会话产物目录（Artifact Directory），**绝不直接写入电脑业务目录**，并执行 `python "<skill_dir>\scripts\validate.py" "<out.pptx>"` 验证包结构与 `0` 占位符残留。

### Stage 5: 跨平台安全渲染与自动视觉质检
1. **导出保比例高清 PNG**：运行统一渲染入口 `./scripts/render.py`（`<skill_dir>` 为当前 `SKILL.md` 所在目录；默认宽度 `1920px`，自动按 `PageSetup` 保持 `16:9` / `4:3` 等原始画幅不拉伸）：
   ```bash
   python "<skill_dir>/scripts/render.py" "<out.pptx>" --out-dir "<preview_dir>"
   ```
   - **Windows**：自动调用 `./scripts/render.ps1`（PowerPoint COM）；若检测到本机 `POWERPNT` 正在运行，默认拒退并返回退出码 `2` 以保护未保存文档（绝不静默跳过，确需复用由用户决定后加 `--reuse-running`）。
   - **macOS / Linux 或无 PowerPoint 的 Windows**：自动探测并尝试 LibreOffice（`soffice` + `pdftoppm`/PyMuPDF）保比例兜底渲染。
   - **无任何可用渲染后端（exit 3）**：如实记录渲染跳过，将静态排版与动效均交由用户本地打开验收。
2. **只读子代理盲审质检**（保护主会话上下文与缓存）：
   - 按 `qa.batch_size`（默认每批 4 页）将渲染 PNG 路径交给只读子代理，严格按 [visual-director.md](./references/visual-director.md) 中的 **8 项视觉质检清单**逐页检查，**仅返回纯文本 PASS/FAIL 清单与具体坐标级修改建议**。
   - 发现任意越界、遮挡、对比度不足、孤立单字换行、破折号折断、水印、残留占位符或风格割裂，立即修复并重新导出、复检，直到**全部静态项 100% PASS**。
3. **交付预览与验收边界声明（⏸️ Hard Gate 3 — 保存门禁）**：
   - 向用户展示逐页高清预览与 `.pptx` 的 `file:///` 链接，并**固定附上一行验收声明**：
     > **验收范围提示**：本次 8 项质检已全覆盖所有静态排版与视觉项；`<p:transition>` 切换、Morph 平滑移动与 `<p:timing>` 动画无法通过静态 PNG 验证，请在本地 PowerPoint 放映模式下最终验收。
   - **只有收到“可存”或明确保存路径指令后，才写入目标目录**。

---

## Mode B: 已有 `.pptx` 模板套用（简明路由）

详细步骤与避坑清单见 [template-ooxml.md](./references/template-ooxml.md)：
1. **原文件严格只读**：严禁修改用户提供的原始 `.pptx`；所有解包与编辑一律在会话 `scratch/` 副本中进行。
2. **全量摸底（视觉 + OOXML + 字体 + 图表警告）**：先确认 `check_deps.py --mode b` 通过 → 用 `./scripts/render.py` 渲染原模板保比例预览 + `./scripts/inspect_template.py <template.pptx>` 导出形状/坐标/Morph (`!!`)/`<p:timing>`、**`<p:graphicFrame>` 图表与表格警告**及**字体缺失审计** + 只读子代理视觉摸底。
3. **直接编辑解包后的 OOXML**：使用本插件自带脚本 `./scripts/fill_template.py`（保留原 `<a:rPr>`、动画与 `!!` Morph 命名）→ `./scripts/clean.py`（清理已移除页面的孤儿文件）→ `./scripts/pack.py` 打包至会话目录 → `./scripts/validate.py <out.pptx> --original <原始模板>` 校验，必须输出 `All validations PASSED!`（exit 0；Morph 命名对象与 timing 节点少于原始模板时会直接 FAIL）。
4. 走 Stage 5 安全渲染、只读子代理 8 项静态质检、动效本地验收提示，同样遵守 **保存门禁**。

---

## Mode C: `效果x` 动画调试与可存模块库（简明路由）

详细规范与结构化台账协议见 [effects-catalog.md](./references/effects-catalog.md)：
1. **`效果x：具体步骤...`**：严格按步骤拆解制作 PPT 动效，先在会话目录生成 PPTX 并用 `./scripts/render.py` 导出关键帧/页面预览给用户调试（附完整时间轴与 Morph 参数供本地放映验证）；每轮修改后继续预览并确认是否保存，**未获“可存”绝不写入 `<vault_dir>`（或用户指定的目标目录）**。
2. **`可存`**：将最终确认的 `.pptx` 默认保存至 `<vault_dir>\效果x.pptx`（用户亦可指定其他目录），并调用 `./scripts/effects_registry.py upsert` 将结构化配方写入 `<vault_dir>\effects.json`（与插件代码解耦，升级不丢失）。
3. **`使用效果x`**：调用 `./scripts/effects_registry.py get`（支持按 ID 或别名查询）检索配方，将用户新素材套入该动效逻辑，生成预览并再次走“先预览、后可存”门禁。

---

## 需求变更回退重走协议（Requirement Change Rollback Protocol）

适用范围：用户在执行中途修改**主题、受众、使用场景、页数、核心内容、视觉风格、数据与案例、模板或动画要求**。

### 强制执行规则
1. **立即停下旧流程**：检测到需求变更后，立即停止沿用旧需求继续生成或渲染。
2. **影响分析与清单拆分**：明确列出哪些已完成产物**仍然有效**、哪些**必须废弃**。
3. **保留历史版本**：将变更前的骨架、文案、`STYLE_LOCK` 或 `.pptx` 草稿保留为历史版本（如 `v1_archived/` 或带时间戳文件名），**绝不直接覆盖唯一副本**，并记录清晰的变更前后版本说明。
4. **按变更范围精确回退**：
   - **主题 / 受众 / 使用场景 / 核心目标变化** → 回退 **Stage 1** 重新确认三坐标并重推 Stage 2/3。
   - **页数 / 说服逻辑 / 页面内容 / 核心文案 / 大面积数据案例变化** → 回退 **Stage 2（Hard Gate 1）** 重新确认骨架与文案。
   - **视觉风格变化** → 回退 **Stage 3（Hard Gate 2）** 重新选型并锁定新的 `STYLE_LOCK`（若启用了联网素材模块，同步重评受影响页面素材）。
   - **模板或全局动画逻辑变化** → 回到对应 Mode B / Mode C 摸底与方案确认起点。
   - **局部文字或单页图片微调**（不影响其他页面逻辑与风格）→ 允许局部调整并重新验收受影响页面，无需推翻全局阶段。
5. **卡点不可绕过**：受影响阶段的确认卡点必须由用户重新确认后才可继续；**绝不因用户催促“快一点/直接改”而绕过受影响的确认卡点**。

### 变更分级示例（局部调整 vs 整体回退）
- **局部调整示例**：用户说“第 4 页把‘同比 +18%’改成‘同比 +21%’，再换一张更清晰的工厂图”——主题、骨架、风格未变，仅局部更新第 4 页文案/素材并重走第 4 页质检即可（保留前一版 `.pptx` 备份）。
- **整体回退示例**：用户说“别给投资人讲了，改成给一线采购团队做落地培训，风格也换成浅色商务风”——受众、场景与视觉风格同时变化，必须存档旧版，立即回退 **Stage 1** 重定受众/场景，并依次重走 **Stage 2（骨架文案确认）** 与 **Stage 3（浅色商务风 `STYLE_LOCK` 确认）**。

---

## 统一安全门禁（全模式通用铁律）

- **绝不未经确认写入 `<vault_dir>` 或用户本地业务文件夹**：所有新建、模板套用与 `效果x` 调试产物，一律先生成于当前会话 Artifact 目录，并导出真实 PowerPoint 渲染 PNG 供用户过目。
- 仅当用户明确回复 **“可存”**（或明确指定了本地保存路径）时，才执行正式落盘复制。
- 回复中引用的所有文件必须使用可点击的 `file:///`（正斜杠路径）链接。
