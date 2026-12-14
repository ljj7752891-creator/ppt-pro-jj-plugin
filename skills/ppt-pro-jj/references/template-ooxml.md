# 已有 `.pptx` 模板套用与原生 OOXML 精修手册

本手册用于 `ppt-pro-jj` 的 **Mode B（套用用户提供的 `.pptx` 模板）**。核心目标是：**100% 保留原模板美术资产、字体样式、动画时序 (`<p:timing>`) 与原生平滑切换 (`Morph / !!1 / !!2`)**，只做精准的文本替换、版面微调与瑕疵消除。

---

## 0. 原文件只读铁律（执行前必读）

1. **原始 `.pptx` 严格只读**：严禁直接就地编辑或覆盖用户提供的原模板文件。
2. **全程在会话 `scratch/` 副本中操作**：先将原模板只读解包至当前会话 `scratch/unpacked/`，全部文本填充、坐标微调、清理与重打包均在 `scratch/` 内完成。
3. **失败即丢弃重来**：若任意一步 XML 编辑报错或校验失败，直接删除并重新从原始 `.pptx` 解包 `scratch/unpacked/`，绝不带病修补或回写源文件。

---

## 1. 标准执行流水线（全自包含脚本链）

`<skill_dir>` 为 `ppt-pro-jj` 技能根目录，脚本全部位于 `<skill_dir>\scripts\`：

### Step 1: 模板全量摸底（视觉 + OOXML + 字体审计 + 图表/表格告警）
0. **依赖预检**：首次运行先执行 `python "<skill_dir>/scripts/check_deps.py" --mode b`；若缺依赖，先告知用户待装包与命令，获同意后再 `--install`。
1. **导出原模板保比例逐页预览**（自动识别 `16:9` / `4:3` / 自定义画幅，默认宽度 `1920px`；Windows 优先走 PowerPoint COM 且运行中默认拒退 `exit 2`，macOS/Linux 自动尝试 LibreOffice 兜底）：
   ```bash
   python "<skill_dir>/scripts/render.py" "<template.pptx>" --out-dir "<tpl_previews>" --prefix tpl
   ```
2. **运行只读结构与字体/图表摸底脚本**：
   ```powershell
   python "<skill_dir>\scripts\inspect_template.py" "<template.pptx>" --json "<scratch_dir>\inspect.json"
   ```
   脚本会自动只读扫描并输出：
   - 画布真实尺寸与宽高比（如 `16:9` 或 `4:3`）
   - 每页全部 `<p:sp>` / `<p:pic>` 的 `name`（高亮带 `!!` 前缀的 Morph 命名对象）、坐标 `(x, y, w, h)`（pt）与原始文字内容
   - 每页 `<p:timing>` 动画节点、演讲者备注（notes）与超链接存在状态
   - **图表 / 表格 / SmartArt 强告警**：自动扫描 `<p:graphicFrame>`（含 `c:chart`、`a:tbl`）与 `dgm:` SmartArt；凡命中图表/表格页，明确打印告警 **`[WARN] 此页含图表/表格/SmartArt，文本替换不会自动更新图表数据`**，严禁静默留旧数据！
   - **跨机字体缺失审计**：扫描 `ppt/theme/*.xml` 与全部幻灯片 `<a:latin typeface>` / `<a:ea typeface>`，与本机已安装字体比对并标注非系统通用字体；若存在缺失字体或小众商用字体，必须向用户显式提示“目标播放设备若未安装以下字体，PowerPoint 将静默回退导致排版偏移”。
3. **委托只读子代理读图摸底**（按 `qa.batch_size` 分批，不向主会话灌入大量 PNG）：输出每页视觉角色、背景亮暗分布、主体安全避让区域及原模板隐藏缺陷（例如跨页预埋元素穿帮、页码重复、末尾多余空白页）。

### Step 2: 骨架对齐、文案剪裁与图表处置
- 将需要填入的文案与模板每一页的**视觉容量**一一对齐（保持模板页数或标记待删的多余空白页）。
- **严格控字**：卡片小字、圆角框内文与描边标签的字数必须匹配原框容量；宁可精炼重写成短句金句，也不硬塞导致换行爆炸。
- **图表 / 表格页显式处理**：若 Step 1 检出图表或表格页，要么明确更新对应的 `ppt/charts/chart*.xml` / 表格 `<a:tbl>` 单元格，要么在交付前醒目标注 **`第 X 页图表/表格未自动更新数据，请按实际数据修改`**，绝不允许静默保留旧数字。

### Step 3: 直接编辑解包后的 OOXML（禁止用 python-pptx 整包重建丢失动效）
1. **只读解包原模板到 `scratch/unpacked/`**（Python `zipfile.ZipFile.extractall`）。
2. **编写映射 JSON（如 `scratch/fill_map.json`）并运行 `scripts/fill_template.py`**：
   - 支持**单行文本**、**多段落文本**（字符串含 `\n` 或段落数组，按段落克隆/保留原 `<a:pPr>` 与 `<a:rPr>` 字体颜色字重）、**字号微调**（`font_size_pt`）与**坐标/尺寸微调**（`xfrm: {x, y, cx, cy}` 单位 pt 或 `dx`/`dy` 偏移），同时 100% 保留 `spPr`、`<p:timing>`、`<p:transition>` 与 `!!` Morph 命名：
   ```powershell
   python "<skill_dir>\scripts\fill_template.py" --unpacked "<scratch_dir>\unpacked" --map "<scratch_dir>\fill_map.json" --dry-run
   python "<skill_dir>\scripts\fill_template.py" --unpacked "<scratch_dir>\unpacked" --map "<scratch_dir>\fill_map.json"
   ```
3. **移除多余残余页（如有）**：从 `ppt/presentation.xml` 的 `<p:sldIdLst>` 中移除对应 `<p:sldId>` 节点，然后运行本插件自带的 `clean.py` 自动清理未引用幻灯片、孤儿 `.rels`、孤儿媒体与 `[Content_Types].xml` 残余项：
   ```powershell
   python "<skill_dir>\scripts\clean.py" "<scratch_dir>\unpacked"
   ```
4. **打包与保真度校验**：
   1. `python "<skill_dir>\scripts\pack.py" "<scratch_dir>\unpacked" "<out.pptx>"` 打包到会话目录后，执行 `python "<skill_dir>\scripts\validate.py" "<out.pptx>" --original "<template.pptx>"` — 必须输出 `All validations PASSED!`（exit code 0；若 Morph 命名对象或 `<p:timing>` 节点少于原始模板会直接 FAIL）。

### Step 4: 真实渲染与精修闭环
1. 运行 `./scripts/render.py` 导出新版保比例全套高清 PNG。
2. 交给只读子代理按 `visual-director.md` 的 **8 项质检清单**逐页验收，**特别扫描原模板自带隐患**。
3. 发现局部越界、遮挡或孤立换行时，直接微调 `scratch/fill_map.json` 中对应 shape 的文案、`font_size_pt` 或 `xfrm` 坐标，重新从原始模板解包（或重跑 `fill_template.py`）+ `clean.py` + `pack.py` + `validate.py --original` + `render.py` + 复检，直至静态项全部 PASS。
4. **交付提醒**：固定附注“静态项已全覆盖；Morph 平滑切换与 `<p:timing>` 动画需由用户在本地 PowerPoint 放映验收”，若存在未改数据的图表页或缺失字体一并醒目列出。

---

## 2. 血泪避坑清单（来自实战复盘）

1. **PowerShell 5.1 禁止内联复杂 `python -c '...'`**：Windows PowerShell 会吞掉或误解析内部双引号导致 `SyntaxError`。**所有自定义 XML 脚本一律写入 `scratch/*.py` 后再执行 `python "scratch/<name>.py"`**。
2. **Morph 跨页预埋元素穿帮**：原模板常用画布外负坐标（如 `y = -167, h = 246`）预埋下一页才入场的 `!!1` 元素，导致 `y + h > 0` 把脚/边缘露在当前页画面顶部。**修正**：保留其 `!!` 名称和水平关系，将其移至完全脱离画布外（例如 `y + h < -10`）再触发 Morph 入场。
3. **圆角矩形内文贴边被裁切**：圆角较大的白色卡片如果只改大外框而内文框沿用 `w=100%`，首尾行会被圆角弧边裁断。**修正**：把内文文本框单独缩进圆角卡片中间平直区（上下左右留出充足安全边距，标题精简为单行）。
4. **模板重复页码/占位残留**：很多模板会在多个分节卡上全部写死 `01` 或残留 `点击添加标题`。**修正**：全局正则扫描与逐页文本核对，确保 `01 / 02 / 03 / 04` 等序号严格递增且 0 占位符残留。
5. **亮色局部插画压字看不清**：若文字区域恰好落在油画/插画的高亮花朵或白墙处，**添加半透明深色柔边圆角衬底**（调整到插画之上、文字之下）或微调文本框位移避开亮斑。
6. **避免中文破折号折断**：不要在窄文本框中出现可能刚好卡在行末的 `——`，可改用全角逗号、冒号或手动插入软换行控制断行位置，杜绝上一行末尾孤立 `—`、下一行开头孤立 `—`。
