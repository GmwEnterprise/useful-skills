# 样式配置说明（style-config）

标准创建模式默认样式定义在 `packages/docx/main.py` 的 `DEFAULT_STYLE`。覆盖优先级：**CLI 参数 > JSON 配置文件 > 默认值**。

## CLI 参数

```bash
scripts/docx-write input.md output.docx \
  --body-font "Microsoft YaHei" \
  --body-size 11 \
  --h1-size 20 \
  --h2-size 18 \
  --h3-size 16 \
  --h4-size 14 \
  --h5-size 13 \
  --h6-size 12 \
  --image-max-width 5.7 \
  --style-config style.json
```

支持的全部 CLI 参数：

| 参数 | 作用 |
|---|---|
| `--template <file.docx>` | 以现有 docx 作为样式/版式模板（保留模板样式、页面设置、页眉页脚） |
| `--style-config <file.json>` | 加载 JSON 样式覆盖配置 |
| `--body-font <font>` | 正文字体（eastAsia 字体，拉丁字符沿用 `body.ascii_font`） |
| `--body-size <pt>` | 正文字号 |
| `--h1-font` ~ `--h6-font` | 各级标题字体 |
| `--h1-size` ~ `--h6-size` | 各级标题字号 |
| `--image-max-width <in>` | 图片最大宽度（英寸） |
| `--skip-validation` | 跳过生成后的自动校验 |

## JSON 配置结构

完整字段与默认值：

```json
{
  "page": {
    "size": "A4",
    "margin_top": 2.54,
    "margin_bottom": 2.54,
    "margin_left": 3.18,
    "margin_right": 3.18
  },
  "body": {
    "font": "Microsoft YaHei",
    "ascii_font": "Calibri",
    "size": 11,
    "line_spacing": 1.5,
    "space_after": 6
  },
  "headings": {
    "1": { "font": "Microsoft YaHei", "size": 20, "bold": true },
    "2": { "font": "Microsoft YaHei", "size": 18, "bold": true },
    "3": { "font": "Microsoft YaHei", "size": 16, "bold": true },
    "4": { "font": "Microsoft YaHei", "size": 14, "bold": true },
    "5": { "font": "Microsoft YaHei", "size": 13, "bold": true },
    "6": { "font": "Microsoft YaHei", "size": 12, "bold": true }
  },
  "blockquote": {
    "font": "Microsoft YaHei",
    "ascii_font": "Calibri",
    "size": 11,
    "italic": true,
    "left_indent": 0.74,
    "space_after": 6
  },
  "code_inline": {
    "font": "Consolas",
    "size": 10,
    "background_color": "F3F3F3"
  },
  "code_block": {
    "font": "Consolas",
    "size": 10,
    "background_color": "F3F3F3",
    "space_after": 6
  },
  "table": {
    "header_bold": true,
    "header_bg_color": "D9EAF7",
    "border": true
  },
  "image": {
    "max_width_inches": 5.7,
    "max_height_inches": 8.0
  }
}
```

只写需要覆盖的字段即可，其余字段自动合并默认值，例如：

```json
{
  "body": { "size": 12 },
  "headings": { "1": { "size": 22 } }
}
```

## 字段说明

- `page.margin_*` 单位 cm；`page.size` 目前支持 `A4`。
- `body.line_spacing` 为倍数；`space_after` 单位 pt。
- `blockquote.left_indent` 单位英寸；`italic` 控制引用段落是否斜体。
- `code_inline` / `code_block.background_color` 为 16 进制颜色（不带 `#`）。
- `table.header_bg_color` 为表头单元格底色；`header_bold` 控制表头加粗；表格默认使用 `Table Grid` 边框并给首行设置跨页重复标题行。
- `image.max_width_inches` / `max_height_inches`：图片超过限制时按比例缩小，小于限制时保持原始尺寸。

## 模板模式说明

使用 `--template template.docx` 时：

- 页面设置、主题、样式表、页眉页脚来自模板，不使用默认 `page` 配置；
- 正文/标题默认不写入显式字体字号，继承模板的 `Normal`、`Heading 1-6` 等样式；
- 只有显式传入样式参数或 `--style-config` 时才应用字体/字号覆盖；
- `image`、`table`、`code_block` 的样式仍使用默认或覆盖配置，以保证图片缩放和代码块可读性。
