import base64
import json
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Inches

from main import (
    fill_docx,
    markdown_to_docx,
    parse_write_options,
    validate_docx,
)

TINY_PNG_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aF9s"
    "AAAAASUVORK5CYII="
)


def _write_tiny_png(path: Path) -> None:
    path.write_bytes(base64.b64decode(TINY_PNG_B64))


def test_markdown_to_docx_writes_headings_table_image_and_code_block(tmp_path: Path):
    markdown_path = tmp_path / "report.md"
    docx_path = tmp_path / "report.docx"
    image_path = tmp_path / "demo.png"
    _write_tiny_png(image_path)

    markdown_path.write_text(
        "# 标题\n\n"
        "正文含 **加粗**、*斜体*、~~删除线~~ 和 `code`。\n\n"
        "> 引用\n\n"
        "- 列表项\n\n"
        "---\n\n"
        "```python\nprint('hi')\n```\n\n"
        "| A | B |\n| --- | --- |\n| 1 | 2 |\n\n"
        f"![示例图]({image_path.name})\n",
        encoding="utf-8",
    )

    markdown_to_docx(markdown_path, docx_path)

    document = Document(docx_path)

    assert docx_path.exists()
    assert any(paragraph.text == "标题" for paragraph in document.paragraphs)
    assert any(paragraph.text == "引用" for paragraph in document.paragraphs)
    assert any(paragraph.text == "列表项" for paragraph in document.paragraphs)
    assert any("print('hi')" in paragraph.text for paragraph in document.paragraphs)
    assert len(document.tables) == 1
    assert document.tables[0].cell(0, 0).text == "A"
    assert document.tables[0].cell(1, 1).text == "2"
    assert len(document.inline_shapes) == 1

    content_paragraph = next(
        paragraph
        for paragraph in document.paragraphs
        if paragraph.text.startswith("正文含")
    )
    run_states = {
        run.text: (run.bold, run.italic, run.font.strike)
        for run in content_paragraph.runs
    }

    assert run_states["加粗"] == (True, False, False)
    assert run_states["斜体"] == (False, True, False)
    assert run_states["删除线"] == (False, False, True)


def test_cli_style_overrides_json_config(tmp_path: Path):
    config_path = tmp_path / "style.json"
    config_path.write_text(
        json.dumps({"body": {"size": 10}, "headings": {"1": {"size": 18}}}),
        encoding="utf-8",
    )

    parsed = parse_write_options(
        [
            "input.md",
            "output.docx",
            "--style-config",
            str(config_path),
            "--body-size",
            "12",
            "--h1-size",
            "22",
        ]
    )

    assert parsed["body"]["size"] == 12
    assert parsed["headings"]["1"]["size"] == 22


def test_writer_creates_real_hyperlinks_nested_lists_and_scaled_images(tmp_path: Path):
    markdown_path = tmp_path / "report.md"
    docx_path = tmp_path / "report.docx"
    image_path = tmp_path / "tiny.png"
    _write_tiny_png(image_path)
    markdown_path.write_text(
        "# 标题\n\n"
        "访问 [OpenAI](https://openai.com)。\n\n"
        "1. 第一项\n"
        "2. 第二项\n"
        "   - 子项 A\n"
        "   - 子项 B\n"
        "3. 第三项\n\n"
        "| 列A | 列B |\n| --- | --- |\n| 1 | 2 |\n\n"
        "![小图](tiny.png)\n",
        encoding="utf-8",
    )

    markdown_to_docx(markdown_path, docx_path)
    document = Document(docx_path)

    # 真超链接与关系
    assert any(
        rel.target_ref == "https://openai.com" for rel in document.part.rels.values()
    )
    xml = document.element.body.xml
    assert "<w:hyperlink" in xml

    # 小图不应被拉伸到 5.8 英寸
    assert len(document.inline_shapes) == 1
    assert document.inline_shapes[0].width.inches < 0.1

    # 列表使用 numPr，且嵌套项层级正确
    list_paragraphs = [
        p
        for p in document.paragraphs
        if p._p.pPr is not None and p._p.pPr.find(qn("w:numPr")) is not None
    ]
    levels = []
    num_ids = []
    for p in list_paragraphs:
        num_pr = p._p.pPr.find(qn("w:numPr"))
        ilvl = num_pr.find(qn("w:ilvl")).get(qn("w:val"))
        num_id = num_pr.find(qn("w:numId")).get(qn("w:val"))
        levels.append(int(ilvl))
        num_ids.append(num_id)
    assert levels == [0, 0, 1, 1, 0]
    assert num_ids[0] == num_ids[1] == num_ids[4]
    assert num_ids[2] == num_ids[3]

    # 表头跨页重复
    table = document.tables[0]
    assert table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")) is not None


def test_writer_scales_only_when_exceeding_image_limit(tmp_path: Path):
    markdown_path = tmp_path / "report.md"
    docx_path = tmp_path / "report.docx"
    image_path = tmp_path / "tiny.png"
    _write_tiny_png(image_path)
    markdown_path.write_text("![小图](tiny.png)\n", encoding="utf-8")

    style = parse_write_options(
        [str(markdown_path), str(docx_path), "--image-max-width", "0.001"]
    )
    markdown_to_docx(markdown_path, docx_path, style)
    document = Document(docx_path)

    assert len(document.inline_shapes) == 1
    assert document.inline_shapes[0].width.inches <= 0.01


def test_template_mode_preserves_styles_headers_and_page_setup(tmp_path: Path):
    template_path = tmp_path / "template.docx"
    markdown_path = tmp_path / "content.md"
    output_path = tmp_path / "out.docx"

    template = Document()
    template.sections[0].left_margin = Cm(2.0)
    template.sections[0].header.paragraphs[0].text = "模板页眉"
    template.add_paragraph("旧正文")
    template.save(template_path)

    markdown_path.write_text(
        "# 新标题\n\n正文含 [链接](https://example.com) 与 **加粗**。\n",
        encoding="utf-8",
    )
    markdown_to_docx(
        markdown_path,
        output_path,
        template_path=template_path,
        explicit_fonts=False,
    )

    document = Document(output_path)
    texts = [p.text for p in document.paragraphs]
    assert "旧正文" not in texts
    assert "新标题" in texts
    heading = next(p for p in document.paragraphs if p.text == "新标题")
    assert heading.style.name == "Heading 1"
    assert heading.runs[0].font.size is None
    assert abs(document.sections[0].left_margin.cm - 2.0) < 0.01
    assert document.sections[0].header.paragraphs[0].text == "模板页眉"
    assert "<w:hyperlink" in document.element.body.xml
    assert "https://example.com" in document.element.body.xml or any(
        rel.target_ref == "https://example.com" for rel in document.part.rels.values()
    )


def test_template_output_must_not_overwrite_template(tmp_path: Path):
    template_path = tmp_path / "template.docx"
    markdown_path = tmp_path / "content.md"
    Document().save(template_path)
    markdown_path.write_text("# 标题\n", encoding="utf-8")

    with pytest.raises(ValueError, match="differ"):
        markdown_to_docx(markdown_path, template_path, template_path=template_path)


def test_fill_docx_replaces_placeholders_across_runs_tables_and_headers(tmp_path: Path):
    template_path = tmp_path / "template.docx"
    output_path = tmp_path / "filled.docx"
    document = Document()

    paragraph = document.add_paragraph()
    run1 = paragraph.add_run("Hello {{na")
    run1.bold = True
    paragraph.add_run("me}}")

    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "日期：${date}"

    document.sections[0].header.paragraphs[0].text = "负责人：${owner}"
    document.save(template_path)

    counts, remaining = fill_docx(
        template_path,
        output_path,
        {"name": "World", "date": "2026-12-15", "owner": "Alice"},
    )

    assert counts["_total"] == 3
    assert remaining == []

    filled = Document(output_path)
    assert filled.paragraphs[0].text == "Hello World"
    assert filled.paragraphs[0].runs[0].bold is True
    assert filled.tables[0].cell(0, 0).text == "日期：2026-12-15"
    assert filled.sections[0].header.paragraphs[0].text == "负责人：Alice"

    # 原模板不被修改
    original = Document(template_path)
    assert "{{na" in original.paragraphs[0].text


def test_fill_docx_refuses_to_overwrite_template(tmp_path: Path):
    template_path = tmp_path / "template.docx"
    Document().save(template_path)

    with pytest.raises(ValueError, match="differ"):
        fill_docx(template_path, template_path, {"name": "World"})


def test_validate_docx_reports_placeholders_and_image_overflow(tmp_path: Path):
    valid_md = tmp_path / "valid.md"
    valid_docx = tmp_path / "valid.docx"
    valid_md.write_text("# 标题\n\n正文\n", encoding="utf-8")
    markdown_to_docx(valid_md, valid_docx)
    assert validate_docx(str(valid_docx)) == []

    placeholder_docx = tmp_path / "placeholder.docx"
    document = Document()
    document.add_paragraph("请填写【待补充：姓名】")
    document.save(placeholder_docx)
    issues = validate_docx(str(placeholder_docx))
    assert any(issue["code"] == "placeholders" for issue in issues)

    overflow_docx = tmp_path / "overflow.docx"
    image_path = tmp_path / "tiny.png"
    _write_tiny_png(image_path)
    document = Document()
    document.add_picture(str(image_path), width=Inches(10))
    document.save(overflow_docx)
    issues = validate_docx(str(overflow_docx))
    assert any(
        issue["code"] == "image-overflow" and issue["level"] == "error"
        for issue in issues
    )
