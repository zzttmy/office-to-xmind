---
name: office-to-xmind
description: 将用户上传的 PPT（.pptx/.ppt）或 Word（.docx/.doc）文件自动解析为 XMind 思维导图（.xmind），也支持同一章的课件长截图。当用户只上传了 PPT/Word 文件而没有额外说明，或说“做成思维导图 / 脑图 / 整理成导图 / 提炼知识点 / 转成 xmind / 做成复习提纲”时触发；自动识别章节标题、层级、核心要点与关键词，按统一规则生成并导出可直接打开的 .xmind 文件。Use when the user uploads a .pptx/.docx (with or without instructions) or asks to turn slides, lecture notes or documents into an XMind mind map.
agent_created: true
---

# Office 文档转 XMind 思维导图

## 用途

把一份课件或文档（PPT/Word，或同一章的多张课件长截图）转换成一个结构清晰、层级合理、可直接打开的 `.xmind` 文件。默认只交付**本地 `.xmind` 文件**（内嵌截图，离线可用）；只有在线 XMind 连接器可用且名额未满时，才额外创建在线导图。

处理流程分四步：**提取（脚本）→ 语义整理（模型）→ 构建（脚本）→ 校验交付（脚本）**。脚本只用 Python 标准库，不依赖第三方包。

## 触发与输入

满足任一情况即执行本 skill，无需用户额外说明：

- 用户上传了 `.pptx` / `.docx`（单个或多个）且没有给出其他任务；
- 用户要求把 PPT/Word/长截图“做成思维导图、脑图、xmind、复习提纲、知识框架”。

输入约定：

| 输入 | 处理 |
|------|------|
| `.pptx` / `.docx` | 直接解析，首选路径 |
| 多个文件 | 默认每个文件一份导图；若为同一章的分段（封面/节标题连续、内容重叠），合并为一份并去重 |
| 同一章的多张长截图 | 按分隔带切页后当作课件页处理（见 `references/conversion-rules.md` §7） |
| 旧格式 `.ppt` / `.doc` | 先尝试 `soffice --headless --convert-to pptx/docx`；失败则请用户另存为新格式 |
| `.pdf` | 先用 `pptx_to_images.py --pdf` 转页面图，再按长截图/图片路径处理 |
| 加密、损坏、纯扫描件 | 见 `references/troubleshooting.md`，不要静默输出空导图 |

详细判定规则见 `references/extraction-rules.md`；异常处理见 `references/troubleshooting.md`。

## 工作流程

### 第 1 步 提取草稿

```bash
python scripts/extract_outline.py "<输入文件>" --out outline.json --markdown outline.md
```

- 输出 `outline.json`（机器可读，结构见 `assets/outline-schema.json`）与 `outline.md`（人读概览，快速浏览每页标题与首行要点）。
- 先读 `outline.md` 掌握全貌；`outline.json` 中每页含 `role`（cover/toc/content/summary/homework/end）、`title`、`bullets`、`tables`、`notes`。
- 提取器只做机械抽取，**不做删除、不做改写**；取舍与措辞在下一步完成。

### 第 2 步 语义整理

按 `references/conversion-rules.md` 把 `outline.json` 整理成 `mind.json`（结构见 `assets/mind-schema.json`），至少完成：

1. **定标题**：根节点与文件名用 `第N章 章节名`；无章节号时用文档主标题。
2. **定骨架**：一级分支取章内各节（通常 3–6 个），去掉 `5.1`、`一、`、`（一）` 等编号。
3. **筛页面**：剔除封面、目录、过渡页、作业、END；`summary/小结` 不单独成枝，其要点回填到对应节点或写进根节点备注。
4. **重写节点**：把板书式短语改成完整、可独立阅读的短句或名词短语；把“思考/讨论/重点/难点/了解/掌握”转成结论性内容；补全被箭头省略的主语、单位、符号说明。
5. **控粒度**：标题 ≤ 40 字、正文节点 ≤ 60 字；同级子节点建议 ≤ 12 个，超过就分组；总深度（含根）≤ 5 层；全图建议 60–200 个节点。
6. **标重点**：每章挑 5–10 个关键节点加 `"emphasis": true`（定义、判据、核心公式、关键结论、易错点）。
7. **写备注**：根节点 `"note"` 说明对应源文件的章节/页码范围与截图说明；难以塞进标题的补充说明写进节点 `"note"`。
8. **挂截图**：公式推导、特性曲线、结构图、表格密集的页面，把源页截图挂到对应知识点节点（见第 3 步）。

判断“哪些页该截图”“哪些内容该合并/删减”的完整判据见 `references/conversion-rules.md` §4–§6。

### 第 3 步 生成页面截图（可选）

只有存在“公式/图/表为主”的页面时才做：

```bash
# PPTX → 每页一张 JPEG（依赖 LibreOffice + PyMuPDF，或 pdftoppm）
python scripts/pptx_to_images.py "课件.pptx" --out slides --width 1080

# 已有长截图 → 自动切页（按分隔带或 4:3 / 16:9 节距）
python scripts/pptx_to_images.py "长截图.jpg" --split --out slides
```

把选定页面写进 `mind.json` 节点的 `"image"` 字段（相对 `mind.json` 的路径，推荐 JPEG）。每章截图建议 ≤ 12 张（典型 8–11 张）。

### 第 4 步 构建 `.xmind`

```bash
python scripts/build_xmind.py mind.json --out-dir "<工作区根目录>"
```

- 默认输出文件名取 `mind.json` 的 `filename`，否则由 `title` 推导：`第N章 章节名.xmind`。
- 生成的是 xmind-zen 单画布文件：`content.json` + `manifest.json` + `metadata.json` + `resources/*`，默认简洁主题 + 双向思维导图结构（`org.xmind.ui.map.unbalanced`），内嵌图片并声明 `width: 640`。
- 如用户明确要求指定文件名/目录，用 `--out "<完整路径>"` 覆盖；禁止把多章塞进同一文件的多张画布。

### 第 5 步 校验与交付

```bash
python scripts/validate_xmind.py "<输出的 .xmind>"
```

- 校验必须通过（节点数、唯一 id、图片引用均存在、JSON 可解析）。如本机装有 WorkBuddy XMind 本地编辑器，可再用 `edsdk.py call open_file` 打开并读取 `node_count` 复核，核对后 `close_file`。
- 用文件卡片（`present_files`）把 `.xmind` 交付给用户；回复中简述：根节点、一级分支、节点总数、标红节点数、截图张数及所挂位置、文件名。
- **在线版**：仅当 XMind 连接器可用且在线导图数 < 10 时，才按 `references/xmind-format.md` §4 创建在线导图并挂图；名额已满时只交付本地文件，并提示用户“腾出一张后可以再传在线版”。

## 转换规则速查

完整规则在 `references/conversion-rules.md`，核心约定如下：

- **根节点**：`第N章 章节名`，带 `note` 说明来源与截图情况。
- **一级分支**：本章各节标题（去编号），同级并列、不交叉；不使用“其他/杂项”。
- **节点文字**：一句一个意思，不用句号结尾；并列用 `；`，因果/流程用 `→`，公式写成 `Wr=1/(1/k+1/αks)·C0` 这类纯文本，范围用 `~`，乘号用 `·`。
- **强调样式**：仅加粗标红，`fo:font-weight: bold` + `fo:color: #C0392B`；同一节点不叠加其他样式。
- **截图节点**：直接挂在对应知识点节点上（`image` 字段）；对应页面上确无对应节点时，新建 `附：<页面主题>` 子节点承载截图。
- **命名**：`第N章 章节名.xmind`；无章节号用 `<文档标题> 思维导图.xmind`；非法字符 `\/:*?"<>|` 一律去掉；重名追加 ` (2)`。
- **默认值**（用户未说明时）：输出到工作区根目录、中文、默认简洁主题、双向思维导图、4–6 个一级分支、5–10 个标红节点、≤ 12 张截图、不主动上传在线。

## 文件导航

| 路径 | 何时读 |
|------|--------|
| `references/extraction-rules.md` | 第 1 步前后：页面角色、章节识别、多文件合并、长截图切页 |
| `references/conversion-rules.md` | 第 2、3 步：标题/层级/措辞/取舍/强调/截图/命名/默认规则 |
| `references/xmind-format.md` | 第 4、5 步：xmind-zen 格式、字段、在线版与挂图流程 |
| `references/troubleshooting.md` | 任何一步报错或输入异常时 |
| `assets/outline-schema.json` | 需要确认 `outline.json` 字段时 |
| `assets/mind-schema.json` | 手写 `mind.json` 时 |
| `examples/` | 需要对照样例时：`sample-outline.json`、`sample-mind.json`、`sample-preview.md` |

## 调用示例

- 用户只发来 `第5章 课件.pptx`，无文字 → 提取 → 整理为 4 个一级分支 → 11 张截图挂在公式/曲线/结构图节点 → 生成 `第5章 煤粉燃烧理论基础及燃烧设备.xmind` → 校验并交付。
- 用户说“把这份教案.docx 做成思维导图” → 按 Word 标题层级（Heading 1/2/3）直接映射为一级/二级/三级分支，段落要点转为叶子节点；无标题样式时按编号与加粗行推断层级。
- 用户发来同一章的 3 张长截图 → 切页、识别重叠页去重、合并为同一张导图。
- 用户指定“文件名改成 锅炉燃烧复习.xmind，放在 D:/复习” → `--out "D:/复习/锅炉燃烧复习.xmind"`，根节点标题保持不变。

## 硬性约束

- 不要在没有读取内容的情况下输出空导图或只有标题的骨架；每张有效内容页都应有对应节点或已判定为可剔除页面。
- 不要改动源文件；所有中间产物放在工作区临时目录（如 `.tmp_xmind/`），交付前清理。
- 不要编造课件中没有的知识点；补全省略的主语/单位/符号说明可以，但需与原意一致。
- 截图必须来自源页本身，不重新绘制；截图页面不得带弹窗、水印遮挡核心内容（无法避免时改用文字节点并在 `note` 中说明）。
- 回复语言跟随用户（中文输入用中文）；文件名保留中文。
