# office-to-xmind · PPT / Word 自动转 XMind 思维导图

把用户上传的 **PPT（.pptx）或 Word（.docx）** 自动解析成结构清晰、层级合理、可直接打开的 **XMind 思维导图（.xmind）**。用户只发文件、不写任何说明也能触发：自动识别章节标题、节层级、核心要点与关键词，把公式推导、特性曲线、结构图、大表格等“离开原页就看不懂”的页面截图挂到对应知识点上，最终交付本地 `.xmind` 文件。

本仓库是一个可直接安装使用的 [WorkBuddy Skill](https://www.workbuddy.cn) 包（也可作为普通 GitHub 仓库发布、`git clone` 后复制到 skills 目录）。

## 功能特性

- **零依赖运行**：提取与构建脚本只用 Python 标准库（`zipfile` + `xml.etree`），不需要 `python-pptx`、`python-docx`、Pillow。
- **自动触发**：`SKILL.md` 的 `description` 覆盖“只上传 pptx/docx 没有任何文字”和“做成思维导图 / 脑图 / 复习提纲”等说法。
- **结构先行**：按“提取（脚本）→ 语义整理（模型）→ 构建（脚本）→ 校验（脚本）”四段式执行，脚本负责确定性工作，模型只负责归纳与改写。
- **统一的导图风格**：根节点 `第N章 章节名`，一级分支取章内各节并去编号，节点改写为完整短句；根节点必带来源备注；每章 5–10 个关键节点加粗标红；默认简洁主题 + 双向思维导图结构。
- **截图挂载**：可选 `pptx_to_images.py`（LibreOffice + PyMuPDF/pdftoppm，或直接对长截图自动切页），图片内嵌进 `.xmind` 的 `resources/`，离线可用。
- **可校验**：`validate_xmind.py` 检查节点唯一性、图片资源、manifest 一致性，并输出分支节点数、深度、标红数、图片数等统计。
- **可选在线版**：检测到 XMind 连接器且在线名额未满（< 10）时，可额外生成在线导图并挂图；名额已满则只交付本地文件并说明。
- **容错完整**：对加密/损坏/旧格式/扫描件/弹窗遮挡/超大图片/同名覆盖等情况有明确降级路径，见 [`references/troubleshooting.md`](references/troubleshooting.md)。

## 目录结构

```text
office-to-xmind/
├── SKILL.md                        # Skill 定义文件（frontmatter + 完整工作流程），WorkBuddy 入口
├── README.md                       # 本文件：项目说明、安装、用法、规则摘要
├── CHANGELOG.md                    # 版本变更记录
├── LICENSE                         # MIT 许可证
├── .gitignore                      # 忽略缓存、构建产物与临时文件
├── .github/
│   └── workflows/
│       └── ci.yml                  # GitHub Actions：编译脚本 + 构建并校验样例导图
├── references/
│   ├── extraction-rules.md         # 提取规则：PPTX/DOCX 解析、页面角色、章节识别、多文件合并、长截图切页
│   ├── conversion-rules.md         # 转换规则：标题/命名/层级/文字/取舍/关键词/强调/截图/默认值
│   ├── xmind-format.md             # .xmind（xmind-zen）格式、字段、校验清单、在线版流程
│   └── troubleshooting.md          # 异常处理：输入/提取/整理/截图/构建/在线各阶段与降级策略
├── assets/
│   ├── outline-schema.json         # outline.json 的 JSON Schema（提取脚本输出）
│   └── mind-schema.json            # mind.json 的 JSON Schema（整理后的构建输入）
├── scripts/
│   ├── extract_outline.py          # .pptx/.docx → outline.json + outline.md（纯标准库）
│   ├── build_xmind.py              # mind.json → .xmind（单画布、内嵌图片、样式、备注）
│   ├── validate_xmind.py           # 校验 .xmind 完整性与统计
│   └── pptx_to_images.py           # PPTX/PDF → 页面图；长截图 → 自动切页
├── tests/
│   └── smoke_test.py               # 冒烟测试：合成最小 pptx/docx，跑通 提取 → 构建 → 校验
└── examples/
    ├── sample-outline.json         # 提取结果样例（14 个单元）
    ├── sample-mind.json            # 整理后的 mind.json 样例（26 节点、5 个标红）
    └── sample-preview.md           # 样例树形预览 + 规则映射说明
```

## 快速开始

### 1. 安装为 WorkBuddy Skill

```bash
# macOS / Linux
cp -r office-to-xmind ~/.workbuddy/skills/office-to-xmind

# Windows (PowerShell)
Copy-Item -Recurse office-to-xmind "$env:USERPROFILE\.workbuddy\skills\office-to-xmind"
```

安装后无需重启：下次把 `.pptx` / `.docx` 直接发给 WorkBuddy（或说“把这份课件做成思维导图”），`office-to-xmind` 会自动触发。也可以把整个仓库打成 zip 导入技能市场/分享给同事。

### 2. 环境要求

| 组件 | 要求 | 用途 |
|------|------|------|
| Python | ≥ 3.8 | 全部脚本 |
| Pillow + numpy | 可选 | `pptx_to_images.py --split` 长截图切页 |
| LibreOffice（`soffice`） | 可选 | `.pptx/.ppt → PDF`，`.ppt/.doc` 旧格式转换 |
| PyMuPDF（`pip install pymupdf`）或 poppler `pdftoppm` | 可选 | PDF → 页面 JPEG |
| XMind 连接器（MCP） | 可选 | 创建在线版导图与挂图；不可用时只交付本地 `.xmind` |

缺少可选组件时流程自动降级（无截图文字版 / 只交付本地文件），并在结果说明原因。

## 使用方法

### 自动触发（推荐）

用户只需上传文件，例如：

- “（只上传了 `第5章 煤粉燃烧理论基础及燃烧设备.pptx`，没有文字）”
- “把这份教案 `.docx` 做成思维导图”
- “这几张长截图是同一章，帮我整理成脑图”

Skill 会按 [`SKILL.md`](SKILL.md) 的工作流程执行，交付 `第5章 煤粉燃烧理论基础及燃烧设备.xmind` 并用文件卡片展示。

### 手动执行（调试/批处理）

```bash
# 第 1 步：提取逐页提纲
python scripts/extract_outline.py "课件.pptx" --out outline.json --markdown outline.md

# 第 2 步：按 references/conversion-rules.md 整理成 mind.json（模型完成，或手写）

# 第 3 步（可选）：渲染页面图 / 切长截图
python scripts/pptx_to_images.py "课件.pptx" --out slides --width 1080
python scripts/pptx_to_images.py "本章长截图.jpg" --split --out slides

# 第 4 步：构建 .xmind
python scripts/build_xmind.py mind.json --out-dir .
#   指定路径/文件名（用户要求时）： --out "D:/复习/锅炉燃烧复习.xmind"

# 第 5 步：校验
python scripts/validate_xmind.py "第5章 煤粉燃烧理论基础及燃烧设备.xmind"
```

`build_xmind.py` 成功时输出一行 JSON（`output / nodes / branches / emphasis / images / depth / warnings`）。

### mind.json 最小结构

```json
{
  "title": "第5章 煤粉燃烧理论基础及燃烧设备",
  "filename": "第5章 煤粉燃烧理论基础及燃烧设备.xmind",
  "note": "对应课件 5.1–5.4；公式、曲线、结构图页截图已附在对应节点上。",
  "branches": [
    {
      "title": "燃烧的基本理论",
      "children": [
        { "title": "化学反应速度", "children": [
          { "title": "定义：单位时间内反应物浓度的减少或生成物浓度的增加" },
          { "title": "均相反应·质量作用定律：ω=k·CA^a·CB^b", "emphasis": true }
        ]},
        { "title": "附：燃烧速度推导", "image": "slides/p09.jpg", "note": "对应原课件第 18 页" }
      ]
    }
  ]
}
```

完整字段与约束见 [`assets/mind-schema.json`](assets/mind-schema.json)、`examples/sample-mind.json`。

## 转换规则摘要

完整规则见 [`references/conversion-rules.md`](references/conversion-rules.md)，核心约定：

| 项目 | 规则 |
|------|------|
| 根节点标题 | `第N章 章节名`；无章节号用文档主标题；不超过 80 字 |
| 文件名 | 默认 `第N章 章节名.xmind`；非法字符 `\/:*?"<>|` 删除；重名追加 ` (2)`，不覆盖旧文件 |
| 一级分支 | 章内各节或 3–6 个主题板块（最多 8 个），去掉 `5.1 / 一、/（一）` 等编号 |
| 层级 | 含根节点 ≤ 5 层；单分支子节点 > 12 个时分组；只有 1 个子节点的中间层压平 |
| 节点文字 | 一句一个意思，句末不加句号；分句 `；`、因果 `→`、范围 `~`、乘号 `·`；正文 ≤ 60 字 |
| 公式写法 | 纯文本单行（Xmind 不渲染 LaTeX），如 `Wr=1/(1/k+1/αks)·C0`、`V0=0.0889(Car+0.375Sar)+…`；变量说明写在括号或备注里 |
| 页面取舍 | 封面、目录、重点难点、过渡页、作业、END 不进节点；小结不单独成枝，仅回填要点；弹窗重影页只保留可读文字 |
| 根节点备注 | 必填：对应章节/页码范围 + 截图说明 + 未纳入内容说明 |
| 标红强调 | 每章 5–10 个，仅 `bold + #C0392B`；只标判据、核心公式、关键结论、易错点 |
| 截图 | 公式推导、特性曲线、结构/原理图、对比表、复杂布置图；每章 ≤ 12 张；挂到对应知识点节点，没有对应节点时新建 `附：<页面主题>` |
| 主题与结构 | Xmind 默认简洁主题（不写 `theme`）+ `org.xmind.ui.map.unbalanced` 双向思维导图 |
| 输入扩展 | 同一章的多张长截图可合并；旧格式 `.ppt/.doc` 先经 LibreOffice 转换 |

### 文件命名

| 场景 | 文件名 |
|------|--------|
| 有章节号 | `第5章 煤粉燃烧理论基础及燃烧设备.xmind` |
| 无章节号 | `<文档标题> 思维导图.xmind` |
| 多章/多文件 | 每个文件一份，各自按上面规则命名 |
| 用户指定 | 以 `--out` 为准；根节点标题仍按规则生成 |

## 输出格式

输出为 xmind-zen 单画布 `.xmind`（ZIP）：

```text
第N章 章节名.xmind
├── content.json     # 单 sheet：根节点（structureClass=双向思维导图、notes）+ 节点树（标红样式、image）
├── metadata.json    # creator / dataStructureVersion=2 / activeSheetId
├── manifest.json    # 包内文件清单
└── resources/       # 内嵌页面截图 p01.jpg …（显示宽 640，保持原比例）
```

可直接用 Xmind 桌面版/网页版/App 打开；格式细节与校验项见 [`references/xmind-format.md`](references/xmind-format.md)。

## 初始规则一览

| 项 | 默认值（用户未说明时） |
|----|------------------------|
| 输出位置 | 当前工作区根目录 |
| 输出格式 | 本地 `.xmind`（单画布、内嵌截图） |
| 主题/结构 | 默认简洁主题 + 双向思维导图 |
| 语言 | 跟随输入语言（中文输入即中文） |
| 一级分支数 | 3–6（最多 8） |
| 节点总数 | 60–200（内容少的文档可 30+） |
| 标红节点数 | 5–10 |
| 截图张数 | 0–12（公式/图/表密集课件通常 8–11） |
| 在线版 | 不主动创建；仅连接器可用且名额 < 10 且用户需要时创建 |

## 异常处理摘要

| 情况 | 处理 |
|------|------|
| `.ppt` / `.doc` 旧格式 | LibreOffice 转 `.pptx/.docx`；失败请用户另存新格式 |
| 加密文档 / 损坏 ZIP / 非 Office 文件 | 退出码 2 并给出原因，不生成空导图 |
| 扫描件、公式页、SmartArt | 标记 `low_text`，走“截图 + 少量文字节点”；整份都是扫描件时说明并降级 |
| 长截图切页漏检 | 先按偏蓝灰分隔带切；过高的段按节距再切；仍异常回退固定节距（4:3 高 810 / 16:9 高 608） |
| 截图有弹窗/水印遮挡 | 遮挡轻则保留，严重则弃图改文字并在备注说明 |
| 截图渲染环境缺失 | 交付无图版，列出建议截图位置；不中断任务 |
| 在线导图名额已满（10/10） | 只交付本地文件，提示用户腾出名额后可补在线版 |
| 输出同名文件 | 新文件加 ` (2)`，不覆盖旧文件；除非显式 `--overwrite` |
| 校验失败 | 按报错修复 `mind.json` 或输入文件后重建；交付前必须校验通过 |

完整表格见 [`references/troubleshooting.md`](references/troubleshooting.md)。

## 样例

- [`examples/sample-outline.json`](examples/sample-outline.json)：一个 14 页的《第3章 燃料燃烧计算》样例课件的提取结果，覆盖 `cover/toc/focus/transition/content/summary/homework/end` 全部角色。
- [`examples/sample-mind.json`](examples/sample-mind.json)：整理后的 `mind.json`（3 分支、26 节点、5 个标红、根备注 + 2 条节点备注）。
- [`examples/sample-preview.md`](examples/sample-preview.md)：生成结果的树形预览，以及每条转换规则在样例中的落点。

```bash
python scripts/build_xmind.py examples/sample-mind.json --out-dir .
python scripts/validate_xmind.py "第3章 燃料燃烧计算.xmind"
```

真实使用案例（未随仓库分发）：《锅炉原理》第 5 章 6 万余像素长截图 → 切页 46+48+33 页 → 第5章导图 155 节点、4 个一级分支、8 个标红、11 张截图，`validate_xmind.py` 通过且可被 Xmind 编辑器打开。

## 开发与测试

```bash
python -m py_compile scripts/*.py
python scripts/build_xmind.py examples/sample-mind.json --out-dir dist
python scripts/validate_xmind.py "dist/第3章 燃料燃烧计算.xmind"
```

GitHub Actions（`.github/workflows/ci.yml`）会在 Python 3.8–3.12 上重复上述步骤，并用 `tempfile` 合成的最小 `.pptx` / `.docx` 冒烟测试 `extract_outline.py`。

## 发布到 GitHub

```bash
cd office-to-xmind
git init -b main
git add .
git commit -m "feat: office-to-xmind skill v1.0.0"
gh repo create office-to-xmind --public --source=. --push
# 或 git remote add origin git@github.com:<user>/office-to-xmind.git && git push -u origin main
```

仓库本身即技能包：克隆后把 `office-to-xmind/` 整个目录复制到 `~/.workbuddy/skills/` 即可使用；发布 Release 时附上 zip 即可一键分发。

## 许可

[MIT](LICENSE) © 2026 office-to-xmind contributors
