# PPT Pro JJ 1.2 (`ppt-pro-jj`)

面向 Antigravity、Claude Code 与 Codex 的端到端 PPT 制作、OOXML 原生模板精修与可复用动效模块库插件。

## 核心能力

1. **Mode A — 从零创作 5 步流（3 个硬卡点 + 自动补全）**
   - 明确主题 / 受众 / 场景 → 从最终目的倒推逐页说服骨架与完整文案（缺失数据以 `[待填：...]` 显式标注，严禁编造）— **卡点 1**
   - 推荐 3 套差异化视觉风格并生成代表样图供挑选 — **卡点 2**
   - 固化单一 `STYLE_LOCK` 风格词块生成统一视觉与可编辑 `.pptx`（支持小稿快速通道与大稿分批执行）
   - 安全调用本机 PowerPoint COM 导出保比例高清 PNG（默认 `1920px` 宽，自动兼容 `16:9` / `4:3` / 自定义画幅）+ 只读子代理 8 项布尔视觉质检 + 动效本地放映验收提醒 — **卡点 3（`可存` 保存门禁）**
2. **Mode B — 已有 `.pptx` 模板套用（只读原件 + OOXML 原生精修）**
   - **原始 `.pptx` 严格只读**，一律解包至临时 `scratch/` 目录编辑，失败即丢弃重来
   - 内置完整自包含 Python 工具链：`inspect_template.py`（形状 / Morph `!!` / `<p:timing>` / 图表表格警告 / 字体缺失审计）→ `fill_template.py`（支持多段落、字号 `sz` 与坐标 `xfrm` 精修）→ `clean.py` → `pack.py` → `validate.py --original`（防断链、防占位符残留、防 Morph/timing 丢失）
3. **Mode C — `效果x` 动画调试与结构化模块库**
   - `效果x：具体步骤...` 在会话目录调试并出预览；确认回复 `可存` 后默认落盘至 `<vault_dir>\效果x.pptx`（用户亦可指定其他目录），并通过 `effects_registry.py` 写入 `<vault_dir>\effects.json`（与插件代码解耦，插件升级不丢台账）
   - 跨会话发送 `使用效果x` 即可检索台账并套用到新素材

## 目录结构

```text
ppt-pro-jj1.2/
├── plugin.json                                # Antigravity 官方插件清单
├── .claude-plugin/
│   └── plugin.json                            # Claude Code 插件清单
├── config.json                                # 产物目录 vault_dir、渲染宽度、质检分批等运行配置
├── README.md                                  # 使用说明、多宿主安装与回归测试指南
├── rules/
│   └── AGENTS.md                              # 插件启用时自动生效的 PPT 默认规范与卡点保护
├── fixtures/
│   └── smoke.pptx                             # 4:3 双页回归测试样本（含 !!hero、多段落、图表与 timing）
└── skills/
    └── ppt-pro-jj/
        ├── SKILL.md                           # 主路由、5 步流与安全门禁核心指令
        ├── references/
        │   ├── visual-director.md             # STYLE_LOCK 协议、8 项视觉质检清单与兜底策略
        │   ├── template-ooxml.md              # 模板只读规范、字体/图表审计与 OOXML 避坑手册
        │   ├── effects-catalog.md             # 效果x 调试协议与 effects.json 结构化 Schema
        │   └── asset-search.md                # 可选 AI 联网素材搜索与统一画风模块说明
        └── scripts/
            ├── check_deps.py                  # 零依赖预检脚本（缺包先告知用户，确认后再 pip install）
            ├── render.py                      # 跨平台统一渲染路由（Windows COM / macOS·Linux LibreOffice）
            ├── render.ps1                     # Windows PowerPoint COM 安全保比例渲染（防 Quit 误杀、防拉伸）
            ├── inspect_template.py            # 模板只读摸底（坐标/Morph/timing/图表表格警告/字体审计）
            ├── fill_template.py               # OOXML 精准填充（单/多段落文本、字号 sz、坐标 xfrm）
            ├── clean.py                       # 清理未引用幻灯片、孤儿 rels/图表/内嵌表/媒体
            ├── pack.py                        # 标准 OOXML 打包（[Content_Types].xml 置顶）
            ├── validate.py                    # 结构完整性、占位符残留与 --original 保真度校验
            ├── effects_registry.py            # <vault_dir>\effects.json 动效台账增查工具
            ├── asset_search.py                # 可选：按页分析、Openverse/Wikimedia 真实联网检索与下载校验
            ├── asset_style.py                 # 可选：STYLE_LOCK 逐条画风评估与跨页一致性检查
            └── visual_qa_check.py             # P2 只读视觉质量与布局风险扫描（不自动改视觉）
```

## 多宿主安装指南

> 将下方 `<plugin_src>` 换成你解压 `ppt-pro-jj1.2` 的父目录，例如 `D:\tools`（与产物保存目录 `<vault_dir>` 无关）。

### 1. Antigravity

- **方式一：复制安装**
  ```powershell
  Copy-Item -Recurse -Force "<plugin_src>\ppt-pro-jj1.2" "$env:USERPROFILE\.gemini\config\plugins\ppt-pro-jj"
  ```
- **方式二：目录联接（本地开发推荐，修改实时同步）**
  ```powershell
  New-Item -ItemType Junction -Path "$env:USERPROFILE\.gemini\config\plugins\ppt-pro-jj" -Target "<plugin_src>\ppt-pro-jj1.2"
  ```

> **提示**：如果你此前在 `~/.gemini/config/skills/ppt-director` 或 `~/.gemini/config/GEMINI.md` 中保留过旧版零散配置，启用本插件前请移除旧版以免双重加载冲突。

### 2. Claude Code

将 `<plugin_src>\ppt-pro-jj1.2` 作为本地插件目录加载即可（根目录已提供合规的 `.claude-plugin/plugin.json`，技能位于 `skills/ppt-pro-jj/` 自动发现）。

### 3. Codex

Codex 无插件目录约定：将 `skills/ppt-pro-jj/SKILL.md` 的 **Mode Router** 与安全门禁说明追加到仓库根目录 `AGENTS.md`，并按实际路径引用本目录内的 `skills/ppt-pro-jj/scripts/` 即可。

## 运行配置 (`config.json`)

- `vault_dir`：默认 `%USERPROFILE%\Documents\PPT`（自动展开环境变量，无硬编码盘符）。如需改存到本机自定义目录，直接修改 `config.json` 中 `vault_dir` 即可。
- `effects_index`：默认 `%vault_dir%\effects.json`，与 `效果x.pptx` 成品同目录存放，升级或重装插件不会清空台账。
- `render.refuse_if_running`：默认 `true`——检测到本机 `POWERPNT` 进程正在运行时，`render.ps1` 将直接拒退（退出码 `2`），绝不误关你未保存的幻灯片；确需边开 PPT 边渲染时可显式传入 `-ReuseRunning` 参数安全复用（不 `Quit`、不改全局设置）。

## 环境依赖与使用前自动预检

- **使用前自动预检 + 下载前告知**：首次运行任何脚本前执行纯标准库脚本 `python "skills/ppt-pro-jj/scripts/check_deps.py"`；若检测到缺少 `lxml`、`Pillow` 或 `python-pptx`，Agent 会**先列出缺失包、用途与 `pip install` 命令告知用户**，征得同意后再执行 `--install` 自动安装并复检，绝不静默联网下载。
- **Python 3.9+（`lxml`、`Pillow`、`python-pptx`）**：供 `skills/ppt-pro-jj/scripts/` 下全部自包含脚本使用；**不依赖外部 `pptx` 技能即可独立运行**。
- **跨平台渲染后端（`scripts/render.py` 自动路由）**：
  - **Windows（首选）**：Microsoft PowerPoint COM（通过 `scripts/render.ps1` 保比例高清导出，运行中默认拒退 `exit 2` 防误杀未保存文档）；
  - **macOS / Linux 或无 PowerPoint 的 Windows（自动兜底）**：LibreOffice（`soffice`）+ `pdftoppm` / `PyMuPDF` / `pypdfium2`；
  - **无可用渲染后端**：自动返回退出码 `3` 优雅跳过静态 PNG 质检，由用户本地打开验收。
- **跨模型 / 跨宿主工具映射**：文档内已完全去除平台私有工具名与个人路径，适用于 Antigravity、Claude Code、Codex 及其他带终端/文件能力的模型（Antigravity 中“图像生成工具”对应 `image-generator`、“只读子代理”对应 `research` 子代理）。

## 快速回归验证（Smoke Test）

包内自带 4:3 双页样本 `fixtures/smoke.pptx`（第 1 页含 `!!hero` 与多段落正文，第 2 页含原生图表与 `<p:timing>`）：

```bash
# 0. 环境依赖预检（纯标准库，绝不静默下载）
python "skills/ppt-pro-jj/scripts/check_deps.py"

# 1. 摸底与字体/图表审计
python "skills/ppt-pro-jj/scripts/inspect_template.py" "fixtures/smoke.pptx"

# 2. 结构校验
python "skills/ppt-pro-jj/scripts/validate.py" "fixtures/smoke.pptx"

# 3. 跨平台 4:3 保比例渲染验证（Windows 下若正开着 PowerPoint 将返回 exit 2 保护现场）
python "skills/ppt-pro-jj/scripts/render.py" "fixtures/smoke.pptx" --out-dir "./tmp_smoke_out"
```
