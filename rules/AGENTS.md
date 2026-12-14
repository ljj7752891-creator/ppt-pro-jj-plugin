# PPT 制作默认规范（PPT Pro JJ 1.2）

当用户提出制作、设计 PPT，套用 `.pptx` 模板，或制作/调试/调用 `效果x`、`使用效果x` 动画时（即使未点名技能名称），**默认必须先读取并严格遵循本插件内置技能 `ppt-pro-jj`**（`skills/ppt-pro-jj/SKILL.md`）。

- 本插件已内置完整的跨平台依赖预检、OOXML 摸底、填充、清理、打包、校验与渲染工具链（`skills/ppt-pro-jj/scripts/` 下的 `check_deps.py`、`inspect_template.py`、`fill_template.py`、`clean.py`、`pack.py`、`validate.py`、`render.py`、`render.ps1`、`effects_registry.py`），不再隐式依赖外部 `pptx` 技能；严禁绕过 `ppt-pro-jj` 的说服骨架与风格双卡点、风格锁定及“未获 `可存` 不得写入 `<vault_dir>`（或用户指定目录）”保存门禁。
- **依赖预检与安装前告知铁律**：在新环境/新会话首次运行插件脚本前，必须先执行零依赖脚本 `python "<skill_dir>/scripts/check_deps.py"`；若检测到缺失 `lxml` / `Pillow` / `python-pptx` 等依赖，**严禁静默下载**，必须先向用户列出缺失包、用途与将执行的 `pip install` 命令，征得用户同意后再执行 `check_deps.py --install` 自动安装。
- **豁免边界（严格收窄）**：
  - 仅要求**纯只读提取/总结**现有 `.pptx` 文档文字时，可不走 `ppt-pro-jj` 流程。
  - 若用户催促“别问了直接做 / 快一点”，**仅允许跳过 Stage 1 的需求追问**（在能合理推断受众与场景的前提下）或启用 `<=5` 页小稿精简样图通道；**绝不允许自动跳过 Stage 2（骨架与文案确认）、Stage 3（风格锁定确认）或 Stage 5（`可存` 保存门禁）**，除非用户逐项点名明确豁免某一个具体卡点。
- **需求变更回退铁律**：用户中途修改主题、受众、场景、页数、核心内容或视觉风格时，必须按 `SKILL.md` 的「需求变更回退重走协议」保留历史版本、分析影响并回退到对应 Stage 重新确认，不得强行沿用旧版或因催促跳过受影响卡点。
