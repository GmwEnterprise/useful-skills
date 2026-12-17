from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from main import docx_to_markdown, markdown_to_docx


def test_docx_to_markdown_preserves_heading_and_formatting(tmp_path: Path):
    docx_path = tmp_path / "sample.docx"
    output_dir = tmp_path / "out"

    document = Document()
    document.add_heading("测试标题", level=1)
    paragraph = document.add_paragraph()
    paragraph.add_run("普通")
    bold_run = paragraph.add_run("加粗")
    bold_run.bold = True
    italic_run = paragraph.add_run("斜体")
    italic_run.italic = True
    document.save(docx_path)

    markdown = docx_to_markdown(str(docx_path), output_dir)

    assert "# 测试标题" in markdown
    assert "**加粗**" in markdown
    assert "*斜体*" in markdown
    assert "# **测试标题**" not in markdown


def test_docx_to_markdown_reads_real_word_hyperlink(tmp_path: Path):
    docx_path = tmp_path / "has_link.docx"
    document = Document()
    paragraph = document.add_paragraph("前缀 ")
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(
        qn("r:id"),
        document.part.relate_to(
            "https://example.com",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            is_external=True,
        ),
    )
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "示例链接"
    run.append(text)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    paragraph.add_run(" 后缀")
    document.save(docx_path)

    markdown = docx_to_markdown(str(docx_path), tmp_path / "out")

    assert "前缀 [示例链接](https://example.com) 后缀" in markdown


def test_docx_to_markdown_ordered_nested_lists_and_links_roundtrip(tmp_path: Path):
    markdown_path = tmp_path / "input.md"
    docx_path = tmp_path / "output.docx"
    markdown_path.write_text(
        "# 标题\n\n"
        "正文含 [OpenAI](https://openai.com) 与 `code`。\n\n"
        "1. 第一项\n"
        "2. 第二项\n"
        "   - 子项 A\n"
        "   - 子项 B\n"
        "3. 第三项\n",
        encoding="utf-8",
    )

    markdown_to_docx(markdown_path, docx_path)
    markdown = docx_to_markdown(str(docx_path), tmp_path / "out")

    assert "# 标题" in markdown
    assert "# **标题**" not in markdown
    assert "[OpenAI](https://openai.com)" in markdown
    assert "`code`" in markdown
    assert "1. 第一项" in markdown
    assert "2. 第二项" in markdown
    assert "    - 子项 A" in markdown
    assert "    - 子项 B" in markdown
    assert "3. 第三项" in markdown


def test_docx_to_markdown_extracts_headers_and_footers(tmp_path: Path):
    docx_path = tmp_path / "with_header.docx"
    document = Document()
    document.add_paragraph("正文")
    document.sections[0].header.paragraphs[0].text = "内部资料 注意保密"
    document.sections[0].footer.paragraphs[0].text = "第 1 页"
    document.save(docx_path)

    markdown = docx_to_markdown(str(docx_path), tmp_path / "out")

    assert "正文" in markdown
    assert "## 页眉与页脚" in markdown
    assert "内部资料 注意保密" in markdown
    assert "第 1 页" in markdown


def test_docx_to_markdown_infers_list_level_from_style_name(tmp_path: Path):
    docx_path = tmp_path / "list_styles.docx"
    document = Document()
    document.add_paragraph("父项", style="List Number")
    document.add_paragraph("子项", style="List Bullet 2")
    document.save(docx_path)

    markdown = docx_to_markdown(str(docx_path), tmp_path / "out")

    assert "1. 父项" in markdown
    assert "    - 子项" in markdown
