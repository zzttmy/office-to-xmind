# Changelog

本文件记录 office-to-xmind 的版本变化，格式参考 Keep a Changelog，版本号遵循语义化版本。

## [1.0.0] - 2026-12-20

### Added

- `SKILL.md`：Skill 定义与四步工作流（提取 → 语义整理 → 构建 → 校验交付），覆盖自动触发条件、输入约定、硬性约束与在线版降级策略。
- `scripts/extract_outline.py`：仅用 Python 标准库解析 `.pptx` / `.docx`，按放映顺序提取标题、正文要点、表格、演讲者备注、图片计数，生成 `outline.json` + `outline.md`，并给出页面角色草稿（cover/toc/focus/transition/content/summary/homework/end）与 `low_text` 截图候选标记。
- `scripts/build_xmind.py`：把 `mind.json` 构建为 xmind-zen 单画布 `.xmind`（默认简洁主题、双向思维导图结构、根节点备注、标红样式 `#C0392B`、内嵌 JPEG/PNG 截图、显示宽 640），支持 `--out` / `--out-dir` / 同名自动加 ` (2)`。
- `scripts/validate_xmind.py`：校验 `content.json`、`metadata.json`、`manifest.json`、唯一 id、图片资源引用、根节点结构、备注与样式，并输出节点数、分支数、最大深度、标红数、截图数。
- `scripts/pptx_to_images.py`：PPTX/PPT/PDF → 页面 JPEG（LibreOffice + PyMuPDF 或 pdftoppm）；长截图自动切页（偏蓝灰分隔带检测 + 超高段按节距修复 + 固定节距兜底）。
- `references/extraction-rules.md`、`references/conversion-rules.md`、`references/xmind-format.md`、`references/troubleshooting.md`：提取、转换、格式、异常处理四份完整规则说明。
- `assets/outline-schema.json`、`assets/mind-schema.json`：提取结果与整理输入的 JSON Schema。
- `examples/`：`sample-outline.json`、`sample-mind.json`、`sample-preview.md` 样例及规则映射说明。
- `tests/smoke_test.py`：合成最小 pptx/docx 的端到端冒烟测试（无第三方依赖）。
- `.github/workflows/ci.yml`：Python 3.8–3.12 矩阵上的编译、冒烟测试、样例构建与校验。
- `README.md`、`LICENSE`（MIT）、`.gitignore`、`CHANGELOG.md`。

### Known limitations

- `.ppt` / `.doc` 旧格式需借助 LibreOffice 转换；PDF 与长截图只走“页面图 + 文字节点”路径，不做完整版面还原。
- 截图渲染依赖本机 LibreOffice 与 PyMuPDF/pdftoppm；缺失时降级为无图版导图。
- 在线版依赖 XMind 连接器与账号名额（上限 10 张）。
- 旧版 Xmind 8 不保证直接打开（未生成 `content.xml` 兼容层）。
