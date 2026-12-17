# docx

读取 Word 文档（`.docx`）为 Markdown，按标准样式从本地 Markdown 生成 `.docx`，以及基于已有 `.docx` 模板填充/改写高要求文档。

## 安装

```bash
npx skills add https://github.com/GmwEnterprise/useful-skills --skill docx
```

## 读取

```bash
scripts/docx-read document.docx
scripts/docx-read document.docx output
```

支持标题、段落格式、超链接、有序/无序/嵌套列表、表格、图片与附件提取、页眉页脚文本。默认输出到 `docs/extracted`。

## 标准创建

```bash
scripts/docx-write report.md report.docx
scripts/docx-write report.md report.docx --body-size 12 --h1-size 22
scripts/docx-write report.md report.docx --style-config .tmp/docx-style.json
```

默认样式：A4、正文微软雅黑 11pt / 1.5 倍行距、标题逐级递减、代码块浅灰底、表格表头强调、图片等比缩放只在超限时缩小。生成后自动运行校验。

支持的 Markdown：标题 1-6、段落、加粗/斜体/粗斜体、删除线、行内代码、引用块、列表（含嵌套）、分隔线、代码块、表格、图片、可点击超链接、换行。

## 模板文档

使用已有 `.docx` 作为固定格式模板时，先阅读 `refs/template-workflow.md`。常用命令：

```bash
# 模板作为样式/版式基础
scripts/docx-write report.md output.docx --template template.docx

# 占位符填充（支持 {{key}} / ${key} / 【key】）
scripts/docx-fill template.docx output.docx --data values.json
```

## 校验

```bash
scripts/docx-validate output.docx
```

检查超链接关系、图片目标与尺寸、标题层级、占位符残留、Markdown 残留等。

## 样式配置

见 `refs/style-config.md`。
