# XMind 文件格式与在线版（xmind-format）

本文件说明 `build_xmind.py` 生成的 `.xmind` 内部结构、字段含义、校验要点，以及可选在线版的创建流程。格式已在本仓库样例与多份真实课件导图上验证可被 Xmind（2023+，含 WorkBuddy 内置 Xmind 编辑器）直接打开。

## 1. 文件总体结构

`.xmind` 是一个 ZIP 包（ZIP_DEFLATED，UTF-8 文件名）：

```
第N章 章节名.xmind
├── content.json      # 必需：画布与节点树（核心）
├── metadata.json     # 必需：创建者、格式版本、activeSheetId
├── manifest.json     # 必需：包内所有条目清单
├── content.xml       # 可选：旧版兼容层，可省略
└── resources/
    └── p01.jpg …     # 可选：内嵌图片，路径在 content.json 中以 xap:resources/ 引用
```

## 2. content.json

顶层为数组，每个元素是一张画布（sheet）。本 skill 固定**单画布**：

```json
[
  {
    "id": "394497a7d50a4570922b488ac89ab7f3",
    "class": "sheet",
    "title": "第5章 煤粉燃烧理论基础及燃烧设备",
    "rootTopic": { "...": "见 §2.1" }
  }
]
```

### 2.1 节点（topic）字段

| 字段 | 必需 | 说明 |
|------|------|------|
| `id` | 是 | 32 位十六进制字符串（uuid4 hex），全图唯一 |
| `class` | 是 | 固定 `"topic"` |
| `title` | 是 | 节点文字（纯文本，不写 Markdown/LaTeX） |
| `structureClass` | 仅根节点 | 固定 `"org.xmind.ui.map.unbalanced"`（双向思维导图） |
| `notes` | 否 | `{"plain": {"content": "备注文字"}}`；根节点必填，用于说明来源与截图 |
| `style` | 否 | `{"id": "<hex>", "properties": {"fo:font-weight": "bold", "fo:color": "#C0392B"}}`；即“标红重点” |
| `image` | 否 | `{"src": "xap:resources/p09.jpg", "width": 640, "height": 482}`；宽高应与图片纵横比一致，显示宽度固定 640 |
| `children` | 否 | `{"attached": [ topic, ... ]}`，按数组顺序从左到右排列 |

注意：

- 子节点顺序就是显示顺序，不写 `order` 字段。
- 同一节点可同时有 `notes`、`style`、`image`、`children`。
- 不要写 `theme` 字段：缺省即 Xmind 默认简洁主题（白底、蓝灰色分支）。如需自定义主题，界面里再改。
- 不要在 `title` 中使用 `\n`；需要换行信息时拆成子节点或写入 `notes`。
- 生成的 `content.json` 为 UTF-8、`ensure_ascii=False` 的 JSON，中文不转义。

### 2.2 最小示例

```json
[
  {
    "id": "a1b2c3d4e5f60718293a4b5c6d7e8f90",
    "class": "sheet",
    "title": "第1章 示例",
    "rootTopic": {
      "id": "0f1e2d3c4b5a69788796a5b4c3d2e1f0",
      "class": "topic",
      "title": "第1章 示例",
      "structureClass": "org.xmind.ui.map.unbalanced",
      "notes": {"plain": {"content": "对应课件第1章全部内容；无截图。"}},
      "children": {
        "attached": [
          {
            "id": "11111111111111111111111111111111",
            "class": "topic",
            "title": "一级分支",
            "children": {
              "attached": [
                {
                  "id": "22222222222222222222222222222222",
                  "class": "topic",
                  "title": "标红的知识点",
                  "style": {
                    "id": "33333333333333333333333333333333",
                    "properties": {"fo:font-weight": "bold", "fo:color": "#C0392B"}
                  }
                }
              ]
            }
          }
        ]
      }
    }
  }
]
```

## 3. metadata.json 与 manifest.json

`metadata.json`：

```json
{
  "creator": {"name": "WorkBuddy", "version": "1.0.0"},
  "dataStructureVersion": "2",
  "activeSheetId": "394497a7d50a4570922b488ac89ab7f3"
}
```

`activeSheetId` 必须等于 `content.json[0].id`。

`manifest.json` 列出包内全部文件（不含 `manifest.json` 自身）：

```json
{
  "file-entries": {
    "content.json": {},
    "metadata.json": {},
    "resources/p01.jpg": {}
  }
}
```

## 4. 在线版（可选，XMind 连接器）

仅当下列条件同时满足时才创建在线导图，否则只交付本地 `.xmind`：

1. 当前环境有可用的 XMind 连接器（`xmind_create_mindmap` / `xmind_read_mindmap` / `xmind_set_topic_image` 等工具可调用）；
2. 账号在线导图数 < 10（用 `xmind_list_mindmaps` 查看 `total`；达到 10 时新建会被拒绝）；
3. 用户在对话中希望获得在线链接，或明确要求在线版。

创建顺序：

1. `xmind_create_mindmap`：`design=scenario general`、`shape="Mind Map"`、`tone=plain`，标题为 `第N章 章节名`（在线版文件名不带 `.xmind` 后缀也可）。
2. 将整理好的树转为 Markdown 层级（`#` 根、`##` 一级、`###` 二级、`-` 叶子、`>` 备注、`{emphasis}` 标红），写入或更新导图。
3. 读取节点 id（`xmind_read_mindmap` 或 `xmind_get_topic`）。
4. 挂图：`xmind_prepare_upload(filename, size, sha256)` → 用返回的临时 URL `PUT` 上传图片字节 → 拿到 uploadHandle → `xmind_set_topic_image(topicId, uploadHandle)`。uploadHandle 有时效，失败时重新 prepare + PUT。
5. 回读确认节点数与图片数，再交付链接。

在线版与本地版应来自同一份 `mind.json`，保证结构一致；不要出现“本地有 11 张图、在线只有 8 张”的缺图情况。

## 5. 校验清单

`validate_xmind.py` 会检查：

- ZIP 可读，包含 `content.json`、`manifest.json`、`metadata.json`；
- `content.json` 是仅含 1 个 sheet 的数组，sheet 有 `id`、`rootTopic`；
- 根节点有 `title`、`notes`、`structureClass == "org.xmind.ui.map.unbalanced"`；
- 所有节点（含根）都有唯一的 `id`、`class == "topic"`、非空 `title`；
- 所有 `image.src`（`xap:resources/<name>`）在包内存在，且 `width`/`height` 为正数；
- `manifest.json` 的条目与实际资源文件一一对应；
- `metadata.json.activeSheetId == sheet.id`；
- 输出：节点总数、一级分支数、最大深度、标红节点数、图片数、备注数、各分支节点数。

## 6. 兼容性说明

| 打开方式 | 兼容情况 |
|----------|----------|
| Xmind 桌面版 / 网页版 / App（较新版本） | 直接打开，支持图片、备注、样式 |
| WorkBuddy 内置 Xmind 编辑器（editor_sdk） | 可 `open_file` 打开并读 `node_count`；也可用 `mind_set_theme` 切换主题后保存 |
| 旧版 Xmind 8 | 不保证；若需兼容，需额外生成 `content.xml` 与 `META-INF/manifest.xml` |
| 第三方解析器 | 只依赖 `content.json` 的读取方均可正常解析 |

## 7. 常见问题

- **打开后是空白/报错**：多为 `content.json` 不是合法 JSON 数组，或节点缺 `id`/`class`；运行 `validate_xmind.py` 定位。
- **图片不显示**：检查 `manifest.json` 是否列出该资源、`image.src` 是否为 `xap:resources/<文件名>`、文件名大小写是否一致。
- **图片变形**：`height` 必须按原图纵横比计算（`round(640 * h / w)`），不要都写 480。
- **显示成逻辑图而不是思维导图**：根节点缺少 `structureClass: "org.xmind.ui.map.unbalanced"`。
- **文件打开很慢**：检查是否把整张原始长截图（数万像素高）直接嵌入；应先切页并缩到约 900 px 宽。
