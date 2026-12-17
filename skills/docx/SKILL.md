---
name: docx
description: 读取解读 Word 文档（.docx）为 Markdown，按标准样式从 Markdown 创建 .docx，并基于已有 .docx 模板复制改写高要求文档。适用于接收对方文档后分析、产出常规 Word 文档、填充或按固定格式模板生成文档。
---

# Docx

轻量 Word 文档技能，三大工作流：

| 场景 | 入口 | 说明 |
|---|---|---|
| 1. 读取解读对方文档 | `scripts/docx-read` | `.docx` → Markdown + 附件，供 AI 理解、核对、引用 |
| 2. 产出我方标准文档 | `scripts/docx-write` | Markdown → 带默认中文报告样式的 `.docx` |
| 3. 固定格式 / 模板复制改写 | 先读 `refs/template-workflow.md` | 使用 `docx-write --template`、`docx-fill` 或复制模板后结构化改写 |

## 前置要求

- `uv`（Python 包管理）
- Python 3.12+，依赖 `python-docx`、`markdown-it-py` 由脚本自动 `uv sync` 安装
- 需要视觉检查时可使用本机 Word 或 LibreOffice 打开生成文件

## 场景一：读取 .docx

```bash
# Bash/Linux/macOS
scripts/docx-read <input.docx> [output_dir]

# PowerShell/Windows
scripts/docx-read.ps1 <input.docx> [output_dir]
```

默认输出目录：`docs/extracted`

输出：

- `<output_dir>/<filename>.md`：Markdown 正文，含 YAML 元数据（title / author / created / modified 等）
- `<output_dir>/<filename>/`：提取的图片和嵌入附件

读取支持：

- 标题 1-6、普通段落、加粗 / 斜体 / 粗斜体、删除线、下划线、行内代码
- **可点击超链接**（保留 `[text](url)` 与内部锚点）
- 有序列表、无序列表、嵌套列表（保留层级与编号格式）
- 表格（保留单元格内文本格式、链接、图片）
- 图片引用（提取到附件目录）与嵌入文件
- 页眉 / 页脚文本（非空时附加「页眉与页脚」小节）

已知限制（遇到时先如实告知，不要假装完整读取）：

- 页眉页脚只提取文本，不保留动态域/页码逻辑
- 不展开脚注、尾注、批注、修订记录、文本框、SmartArt、图表数据
- 合并单元格会按行重复输出
- 仅支持 `.docx`；`.doc` 请先由用户转换为 `.docx`

## 场景二：创建标准 .docx

```bash
# Bash
scripts/docx-write <input.md> [output.docx] [options]

# PowerShell
scripts/docx-write.ps1 <input.md> [output.docx] [options]
```

- 默认输出同名 `.docx`（与输入 Markdown 同目录）
- 默认样式：A4、正文微软雅黑 11pt / 1.5 倍行距、H1-H6 逐级递减加粗、代码块浅灰底、表头加粗浅色底、图片等比缩放
- 生成后自动运行校验；`[ERROR]` 会返回非零退出码，需处理后再交付；可用 `--skip-validation` 跳过
- 样式覆盖：CLI 参数或 JSON 配置，字段说明见 `refs/style-config.md`

支持范围：

- 标题 1-6、普通段落
- 加粗、斜体、粗斜体、删除线、行内代码
- 引用块、无序 / 有序 / 嵌套列表、分隔线、代码块
- 表格（首行表头加粗、浅色底、跨页重复表头）
- 图片（仅在超过 `max_width_inches` / `max_height_inches` 时等比缩小，不拉伸小图）
- 可点击外部超链接、内部锚点引用、软换行 / 硬换行

不直接支持（需要时走场景三或手动编辑）：目录 TOC、页码、页眉页脚、封面模板、图表、LaTeX 公式、批注、修订。

## 场景三：模板 / 固定格式文档

当用户提供现成 `.docx` 作为模板，要求保留固定版式并复制改写时，**先加载 `refs/template-workflow.md`**，按其中流程执行：

- **路线 A（样式壳）**：`scripts/docx-write content.md output.docx --template template.docx`，保留模板样式、页面设置、页眉页脚，清空正文后按 Markdown 生成
- **路线 B（占位符填充）**：`scripts/docx-fill template.docx output.docx --data values.json`，支持 `{{key}}` / `${key}` / `【key】`，覆盖正文、表格、页眉页脚
- **路线 C（结构化改写）**：复制模板到新文件后用 python-docx 增删章节、替换段落、改表格，原模板只读

## AI 使用约定

1. **接收文档解读**：先 `scripts/docx-read` 转 Markdown，再基于正文与附件回答；需要引用细节时回原 docx 或附件核对。
2. **生成标准文档**：若用户没有提供 Markdown，先在 `docs/` 或 `.tmp/` 写 Markdown，再调用 `scripts/docx-write`；不要把大段正文直接塞进命令行参数。
3. **模板文档**：先读 `refs/template-workflow.md`，不确定模板结构时先用 `scripts/docx-read` 与参考里的探查脚本查看样式、section、页眉页脚。
4. **缺失信息用占位符**：推荐 `【待补充：字段名】`，不编造事实，不留 `TBD` / `undefined` / `null`。
5. **保护原文件**：默认输出新文件，不覆盖输入 `.docx` 或模板；用户明确要求原地修改时先在同目录备份为 `<stem>_backup.docx`。
6. **交付前验证**：`scripts/docx-write` 已自动校验；模板改写和手动编辑后运行 `scripts/docx-validate <output.docx>`，并按需 `scripts/docx-read` 回读确认。
7. **不要用 docx 技能做纯文本之外的格式转换**：`.doc`、PDF、图片转换不在本技能范围，建议使用本机 Word / LibreOffice 或专门工具。

## 常用命令

```bash
# 读取并解读
scripts/docx-read report.docx .tmp/extracted

# 标准生成
scripts/docx-write report.md report.docx
scripts/docx-write report.md report.docx --body-size 12 --h1-size 22
scripts/docx-write report.md report.docx --style-config .tmp/docx-style.json

# 模板生成
scripts/docx-write report.md output.docx --template template.docx

# 模板占位符填充
scripts/docx-fill template.docx output.docx --data values.json
scripts/docx-fill template.docx output.docx --set project_name=XX项目 --set date=2026-12-15

# 校验已有 docx
scripts/docx-validate output.docx
scripts/docx-validate output.docx --json --strict
```

所有脚本均有对应的 `.ps1` PowerShell 版本。

## 文件与参考

- `scripts/docx-read` / `scripts/docx-read.ps1` — 读取 `.docx` 为 Markdown
- `scripts/docx-write` / `scripts/docx-write.ps1` — Markdown 生成 `.docx`
- `scripts/docx-fill` / `scripts/docx-fill.ps1` — 模板占位符填充
- `scripts/docx-validate` / `scripts/docx-validate.ps1` — 生成后质量校验
- `refs/template-workflow.md` — 固定格式 / 模板复制改写完整流程
- `refs/style-config.md` — 默认样式、CLI 参数与 JSON 配置 schema
- `packages/docx/` — Python 实现与依赖锁文件
