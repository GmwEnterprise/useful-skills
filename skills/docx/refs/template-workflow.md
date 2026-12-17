# 模板文档工作流（固定格式 / 复制改写）

当用户提供一份现成 `.docx` 作为**固定格式模板**，要求复制其版式并替换/改写内容时，按本流程执行。

## 核心原则

1. **原文件只读**：默认输出新文件（如 `<stem>_updated.docx` 或用户指定路径），绝不覆盖输入模板。
2. 用户明确要求原地修改时，先在同目录创建 `<stem>_backup.docx`，再修改原文件。
3. **能保留模板格式就不要重新生成**：优先使用模板自身的样式、编号、页眉页脚、页面设置和主题。
4. **不编造缺失信息**：模板字段缺失数据时使用占位符（推荐 `【待补充：字段名】`），不要留空或编造。
5. 产出后必须运行 `scripts/docx-validate <output.docx>`，并尽量用 `scripts/docx-read` 回读核对内容。

## 第一步：理解模板

先用快速读取命令获取正文结构：

```bash
# Bash/Linux/macOS
scripts/docx-read template.docx .tmp/template-read

# PowerShell/Windows
scripts/docx-read.ps1 template.docx .tmp/template-read
```

如果只看正文还不够，需要了解样式、章节、页眉页脚时，用以下 Python 探查脚本（在技能目录的 `packages/docx` 下运行，`<template.docx>` 换成绝对路径）：

```bash
cd <skill_dir>/packages/docx
uv run python - <<'PY'
from docx import Document
import sys

path = r"<template.docx>"
doc = Document(path)

print("=== Sections ===")
for i, section in enumerate(doc.sections, 1):
    print(
        i,
        "page(cm):",
        round(section.page_width.cm, 2) if section.page_width else None,
        "x",
        round(section.page_height.cm, 2) if section.page_height else None,
        "margins(cm):",
        [round(x.cm, 2) if x else None for x in (
            section.top_margin, section.bottom_margin,
            section.left_margin, section.right_margin,
        )],
    )
    for kind, container in (("header", section.header), ("footer", section.footer)):
        texts = [p.text for p in container.paragraphs if p.text.strip()]
        if texts:
            print(f"  {kind}:", " | ".join(texts))

print("=== Paragraphs ===")
for i, p in enumerate(doc.paragraphs, 1):
    if p.text.strip():
        print(f"p{i} [{p.style.name}] {p.text[:120]}")

print("=== Tables ===")
for i, table in enumerate(doc.tables, 1):
    print(f"table {i}: {len(table.rows)} rows x {len(table.columns)} cols, style={table.style.name if table.style else None}")
    for row in table.rows[:3]:
        print("  ", [cell.text[:40] for cell in row.cells])

print("=== Available Styles ===")
print(", ".join(sorted(s.name for s in doc.styles if s.type == 1))[:2000])

print("=== Placeholders? ===")
import re
pattern = re.compile(r"\{\{[^{}]+\}\}|\$\{[^{}]+\}|【[^【】]+】")
for p in doc.paragraphs:
    for m in pattern.finditer(p.text):
        print(m.group(0))
PY
```

重点确认：

- 模板是**样式壳**（只有样式/页面/页眉页脚，正文需全部生成），还是**带固定内容/占位符的成稿**（只需局部替换和改写）。
- 是否存在多个 section（封面 / 正文 / 附件）、目录字段、表格、页眉页脚。
- 正文、标题、表格、列表分别使用哪些样式名。

## 第二步：选择路线

### 路线 A：模板作为样式与版式基础（清空正文重新生成）

适合：模板只定义页面设置、样式、主题、页眉页脚，内容需要整篇按 Markdown 重新生成。

```bash
scripts/docx-write content.md output.docx --template template.docx
```

行为：

- 以 `template.docx` 为 `Document` 基础，保留页面设置（最后一个 section 的 `sectPr`）、样式表、主题、页眉页脚。
- 清空原有正文，按 Markdown 生成内容：
  - H1-H6 → 模板的 `Heading 1` - `Heading 6` 样式；
  - 正文 → `Normal`；
  - 引用 → 模板存在 `Quote` 样式时使用 `Quote`；
  - 列表 → 自定义编号 + `List Paragraph`（模板存在时）；
  - 表格/图片/链接/代码块使用内置能力。
- 不在普通 run 上强行写入默认字体字号，保留模板样式继承。
- 如果同时传入 `--style-config` 或 CLI 样式参数，则以显式覆盖为准。
- 路线 A 沿用模板的页眉页脚原样；如果页眉页脚里也有占位符，可在路线 A 生成结果上再运行一次 `docx-fill` 输出到新文件。

注意：路线 A 只保留**最后一个 section** 的页面属性。如果模板包含封面、多 section 分栏或复杂固定页面，优先使用路线 B，避免丢失封面和分节结构。

### 路线 B：占位符填充（保留全部固定格式）

适合：模板已有完整版式、封面、页眉页脚、表格，内容中用 `{{key}}`、`${key}` 或 `【key】` 标出了待填写位置。

准备 `values.json`：

```json
{
  "project_name": "XX 项目验收报告",
  "date": "2026-12-15",
  "owner": "张三"
}
```

执行：

```bash
scripts/docx-fill template.docx output.docx --data values.json
```

也支持少量直接传值：

```bash
scripts/docx-fill template.docx output.docx --set project_name=XX项目 --set date=2026-12-15
```

能力与限制：

- 支持 `{{key}}`、`${key}`、`【key】` 三种占位符；
- 遍历正文段落、表格（含嵌套表格）、页眉、页脚；
- 占位符落在单个 run 时替换该 run 文本并保留其格式；跨 run 时把替换值放入第一个 run 并保留该 run 格式；
- 跨段落占位符不支持（请拆成单段或使用路线 C 手动编辑）；
- 输出路径不能与模板相同；未填写的占位符会在命令末尾警告；
- 文本框、批注、修订标记内的占位符不在自动处理范围。

### 路线 C：复制模板后做结构化改写

适合：模板内容很长，需要删除/新增章节、替换整段、增删表格行，或需要精确控制复杂版式。

1. 复制模板到新文件，不修改原模板。
2. 用 `python-docx`（已随技能安装）修改输出文件，常见做法：

```python
from docx import Document

src = r"<template.docx>"
out = r"<output.docx>"
doc = Document(src)

# 保留段落样式/编号，替换整段文字：
for paragraph in doc.paragraphs:
    if "旧章节标题" in paragraph.text:
        paragraph.clear()
        paragraph.add_run("新章节标题")  # 继承段落样式
        break

doc.save(out)
```

- 删除/新增段落时优先复用模板已有段落作为克隆源，保持样式一致：

```python
from copy import deepcopy

template_p = None
for paragraph in doc.paragraphs:
    if paragraph.text.strip() == "【待替换段落示例】":
        template_p = paragraph
        break
if template_p is not None:
    new_p = deepcopy(template_p._p)
    template_p._p.addnext(new_p)
    # 然后用 python-docx 包装 new_p 修改文字，或保留为空白模板段
```

- 修改表格行、克隆行、调整列宽、页眉页脚等也可直接用 `python-docx` 对象模型完成。
- 需要保留目录、修订、批注等复杂 OOXML 结构时，修改前先备份，并优先只改文字节点而不是整篇重建。

## 第三步：验证

```bash
scripts/docx-validate output.docx
scripts/docx-read output.docx .tmp/output-check
```

检查项：

- `scripts/docx-validate` 返回 0 且无 `[ERROR]`（超链接关系、图片目标/尺寸、标题层级、占位符残留等）；
- 回读 Markdown 后确认正文、表格、链接、图片内容正确；
- 模板页眉页脚、页码、样式是否仍在；
- 若环境有 Word / LibreOffice，建议再人工打开或转 PDF 检查分页、封面、目录（目录可能需要 Word 中按 F9 更新域）；
- 最终交付前确认原模板文件未被修改。

## 常见坑

- **覆盖原模板**：`docx-write --template` 和 `docx-fill` 都会拒绝输出路径等于模板路径；需要原地修改时自己先备份再复制到目标路径。
- **模板样式缺失**：如果模板没有 `Heading N` 或 `List Paragraph` 样式，Word 会回退到默认样式；先探查样式名，必要时使用模板自带样式名或在参考中说明。
- **目录页码不更新**：生成后目录域需要 Word 中右键更新域 / F9；脚本不强制计算页码。
- **图片过大或变形**：默认只在超过 `image.max_width_inches` / `max_height_inches` 时等比缩小；可在 `refs/style-config.md` 中调整。
- **占位符残留**：`docx-fill` 结束时会列出未填 key，交付前必须处理。
