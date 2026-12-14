# AI 联网素材搜索与统一画风模块使用规范 (`asset_search` + `asset_style`)

本模块为 `ppt-pro-jj` 的独立可选扩展模块：
- **默认开关状态**：`config.json` 中 `asset_search.enabled` 默认为 `false`（关闭），保证原有 Mode A/B/C 行为与 1.2 完全一致。
- **启用时机**：用户在 `config.json` 中开启 `enabled: true`，或显式要求联网搜图，或图像生成配额耗尽时按需通过 `--force-enable` 调用。

---

## 1. 联网接口与配置说明

- **默认免费免密公开接口**（零硬编码 API Key）：
  1. **Openverse API** (`https://api.openverse.org/v1/images/`)：返回高清直链、宽高、作者、来源网页及 CC0/CC-BY 等授权标签。
  2. **Wikimedia Commons API** (`https://commons.wikimedia.org/w/api.php`)：返回高清原图、分辨率、MIME、作者及授权说明。
- **版权与安全声明**：
  - 本模块仅记录来源网站、原始链接、落地页及可获取的授权字段，**绝不宣称联网结果全部可无条件商用**；交付前输出完整素材来源清单供用户复核。
  - 严禁绕过付费墙、登录校验或网站反爬限制；严禁在源码中硬编码任何 API 密钥。

---

## 2. 标准 4 步调用流

1. **逐页需求提取与中英关键词生成**：
   ```powershell
   python "<skill_dir>\scripts\asset_search.py" --force-enable analyze --input "<outline.json>"
   ```
   - 仅对需要配图的页面生成中文与英文检索词；不需要配图的纯目录/纯表格页自动跳过。
2. **真实联网多候选检索**（自动过滤水印域名、低分辨率与已拒绝 URL）：
   ```powershell
   python "<skill_dir>\scripts\asset_search.py" --force-enable search --query "<keywords_en>" --manifest "<scratch_dir>\asset_manifest.json" --slide 1
   ```
3. **逐条 `STYLE_LOCK` 画风评估与跨页一致性检查**（绝不自动改写 `STYLE_LOCK` 或 PPT 版式）：
   ```powershell
   python "<skill_dir>\scripts\asset_style.py" --style-lock "<scratch_dir>\style_lock.txt" --candidates "<scratch_dir>\candidates.json"
   ```
4. **用户确认后再下载与校验**（校验 HTTP 200、大小与 Pillow 图像完整性，拒绝脚本/损坏文件）：
   ```powershell
   python "<skill_dir>\scripts\asset_search.py" --force-enable download --url "<confirmed_url>" --out-dir "<scratch_dir>\assets" --name "slide_01_hero"
   ```
   - 支持 `manifest --action confirm|reject|replace` 管理单页素材，拒绝的 URL 不会在同一页重复推荐，替换单页不影响其他页面。
   - 无网络或接口不可用时自动返回降级提示，**绝不阻塞或崩溃原有 PPT 生成流程**。
