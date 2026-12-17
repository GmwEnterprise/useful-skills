#!/usr/bin/env python3
import argparse
import json
import posixpath
import re
import sys
import zipfile
from copy import deepcopy
from datetime import UTC, datetime
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.text.run import Run
from markdown_it import MarkdownIt
from markdown_it.token import Token

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}

PAGE_SIZE_A4 = (Cm(21.0), Cm(29.7))
CODE_FONTS = {
    "consolas",
    "courier new",
    "courier",
    "menlo",
    "monaco",
    "lucida console",
}
PLACEHOLDER_RE = re.compile(r"\{\{([^{}]+)\}\}|\$\{([^{}]+)\}|【([^【】]+)】")

DEFAULT_STYLE = {
    "page": {
        "size": "A4",
        "margin_top": 2.54,
        "margin_bottom": 2.54,
        "margin_left": 3.18,
        "margin_right": 3.18,
    },
    "body": {
        "font": "Microsoft YaHei",
        "ascii_font": "Calibri",
        "size": 11,
        "line_spacing": 1.5,
        "space_after": 6,
    },
    "headings": {
        "1": {"font": "Microsoft YaHei", "size": 20, "bold": True},
        "2": {"font": "Microsoft YaHei", "size": 18, "bold": True},
        "3": {"font": "Microsoft YaHei", "size": 16, "bold": True},
        "4": {"font": "Microsoft YaHei", "size": 14, "bold": True},
        "5": {"font": "Microsoft YaHei", "size": 13, "bold": True},
        "6": {"font": "Microsoft YaHei", "size": 12, "bold": True},
    },
    "blockquote": {
        "font": "Microsoft YaHei",
        "ascii_font": "Calibri",
        "size": 11,
        "italic": True,
        "left_indent": 0.74,
        "space_after": 6,
    },
    "code_inline": {
        "font": "Consolas",
        "size": 10,
        "background_color": "F3F3F3",
    },
    "code_block": {
        "font": "Consolas",
        "size": 10,
        "background_color": "F3F3F3",
        "space_after": 6,
    },
    "table": {
        "header_bold": True,
        "header_bg_color": "D9EAF7",
        "border": True,
    },
    "image": {
        "max_width_inches": 5.7,
        "max_height_inches": 8.0,
    },
}


def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def _yaml_string(value) -> str:
    return json.dumps(str(value), ensure_ascii=False)


# ---------------------------------------------------------------------------
# Reader helpers
# ---------------------------------------------------------------------------


def _run_is_code(run: Run, r_el) -> bool:
    r_pr = r_el.find(qn("w:rPr"))
    if r_pr is not None:
        shading = r_pr.find(qn("w:shd"))
        if shading is not None:
            fill = (shading.get(qn("w:fill")) or "").upper()
            if fill and fill not in {"AUTO", "FFFFFF"}:
                return True
    font_name = run.font.name if run.font else None
    return bool(font_name and font_name.lower() in CODE_FONTS)


def _wrap_code(text: str) -> str:
    if "`" in text:
        return f"`` {text} ``"
    return f"`{text}`"


def _format_run(run: Run, r_el, state: dict) -> str:
    text = run.text
    if not text:
        return ""

    if state.get("in_link"):
        underline = False
    else:
        underline = bool(run.underline)

    bold = bool(run.bold) and not state.get("suppress_bold")
    italic = bool(run.italic)
    strike = bool(run.font.strike) if run.font else False
    code = state.get("code") or _run_is_code(run, r_el)

    if code:
        text = _wrap_code(text)

    if bold and italic:
        text = f"***{text}***"
    elif bold:
        text = f"**{text}**"
    elif italic:
        text = f"*{text}*"

    if strike:
        text = f"~~{text}~~"
    if underline:
        text = f"<u>{text}</u>"
    return text


def _extract_images_from_element(
    elem, image_map: dict[str, str], assets_name: str
) -> list[str]:
    refs = []
    for drawing in elem.iter(qn("w:drawing")):
        blip = None
        for b in drawing.iter(qn("a:blip")):
            blip = b
            break
        if blip is None:
            continue
        rid = blip.get(qn("r:embed"), "")
        if not rid or rid not in image_map:
            continue
        filename = image_map[rid]
        alt = filename
        doc_pr = None
        for dp in drawing.iter(qn("wp:docPr")):
            doc_pr = dp
            break
        if doc_pr is not None and doc_pr.get("name"):
            alt = doc_pr.get("name")
        refs.append(f"![{alt}]({assets_name}/{filename})")
    return refs


def _resolve_hyperlink_url(hyperlink_el, paragraph) -> str:
    rid = hyperlink_el.get(qn("r:id"), "")
    if rid:
        try:
            rel = paragraph.part.rels[rid]
            return rel.target_ref or ""
        except Exception:
            return ""
    anchor = hyperlink_el.get(qn("w:anchor"), "")
    if anchor:
        return f"#{anchor}"
    return ""


def paragraph_to_markdown(
    paragraph,
    image_map: dict[str, str],
    assets_name: str,
    suppress_bold: bool = False,
) -> tuple[str, list[str]]:
    pieces: list[str] = []
    images: list[str] = []

    def render_container(container, state: dict) -> list[str]:
        rendered: list[str] = []
        for child in container.iterchildren():
            tag = _local_name(child.tag)
            if tag == "r":
                run = Run(child, paragraph)
                content = _format_run(run, child, state)
                if content:
                    rendered.append(content)
                images.extend(
                    _extract_images_from_element(child, image_map, assets_name)
                )
            elif tag == "hyperlink":
                url = _resolve_hyperlink_url(child, paragraph)
                inner = "".join(render_container(child, {**state, "in_link": True}))
                if inner:
                    if url:
                        rendered.append(f"[{inner}]({url})")
                    else:
                        rendered.append(inner)
            elif tag in {"ins", "smartTag", "sdt", "sdtContent", "fldSimple"}:
                rendered.extend(render_container(child, state))
            elif tag in {"del", "moveFrom"}:
                continue
        return rendered

    state = {"suppress_bold": suppress_bold}
    pieces = render_container(paragraph._p, state)
    return "".join(pieces), images


def format_paragraph_text(paragraph) -> str:
    """Compatibility helper: plain formatted text without images."""
    return paragraph_to_markdown(paragraph, {}, "")[0]


def heading_level(paragraph) -> int | None:
    style_name = paragraph.style.name if paragraph.style else ""
    if style_name.startswith("Heading"):
        try:
            return int(style_name.replace("Heading", "").strip())
        except ValueError:
            return None
    return None


def _build_numbering_map(doc) -> dict[str, dict[int, str]]:
    numbering: dict[str, dict[int, str]] = {}
    try:
        root = doc.part.numbering_part.element
    except Exception:
        return numbering

    abstract: dict[str, dict[int, str]] = {}
    for abstract_el in root.findall(qn("w:abstractNum")):
        abs_id = abstract_el.get(qn("w:abstractNumId"), "")
        levels: dict[int, str] = {}
        for lvl in abstract_el.findall(qn("w:lvl")):
            ilvl = int(lvl.get(qn("w:ilvl"), "0"))
            fmt_el = lvl.find(qn("w:numFmt"))
            fmt = fmt_el.get(qn("w:val"), "") if fmt_el is not None else ""
            levels[ilvl] = fmt
        abstract[abs_id] = levels

    for num_el in root.findall(qn("w:num")):
        num_id = num_el.get(qn("w:numId"), "")
        abs_el = num_el.find(qn("w:abstractNumId"))
        if abs_el is None:
            continue
        abs_id = abs_el.get(qn("w:val"), "")
        numbering[num_id] = abstract.get(abs_id, {})
    return numbering


def _num_pr_from_ppr(ppr) -> tuple[str | None, int]:
    if ppr is None:
        return None, 0
    num_pr = ppr.find(qn("w:numPr"))
    if num_pr is None:
        return None, 0
    num_id_el = num_pr.find(qn("w:numId"))
    ilvl_el = num_pr.find(qn("w:ilvl"))
    num_id = num_id_el.get(qn("w:val")) if num_id_el is not None else None
    ilvl = int(ilvl_el.get(qn("w:val"), "0")) if ilvl_el is not None else 0
    return num_id, ilvl


def _get_list_info(
    paragraph, numbering: dict[str, dict[int, str]]
) -> tuple[str, int, str] | None:
    num_id, ilvl = _num_pr_from_ppr(paragraph._p.pPr)
    style = paragraph.style
    if num_id is None and style is not None:
        seen = set()
        current = style
        while current is not None and id(current._element) not in seen:
            seen.add(id(current._element))
            ppr = current._element.find(qn("w:pPr"))
            found_id, found_ilvl = _num_pr_from_ppr(ppr)
            if found_id is not None:
                num_id, ilvl = found_id, found_ilvl
                break
            current = current.base_style

    style_name = paragraph.style.name if paragraph.style else ""
    if num_id is not None and "List" in style_name:
        level_match = re.search(r"(\d+)\s*$", style_name)
        if level_match and ilvl == 0:
            ilvl = max(0, int(level_match.group(1)) - 1)

    if num_id is None or str(num_id) == "0":
        if "List" not in style_name:
            return None
        num_id = f"style:{style_name}"
        fmt = "bullet" if "Bullet" in style_name else "decimal"
        return num_id, ilvl, fmt

    level_map = numbering.get(str(num_id), {})
    fmt = level_map.get(ilvl, "")
    if not fmt:
        if "Bullet" in style_name:
            fmt = "bullet"
        elif "Number" in style_name:
            fmt = "decimal"
        else:
            return None
    return str(num_id), ilvl, fmt


def _roman(number: int) -> str:
    values = [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ]
    result = []
    for value, symbol in values:
        while number >= value:
            result.append(symbol)
            number -= value
    return "".join(result)


def _format_number(number: int, fmt: str) -> str:
    if fmt == "lowerLetter":
        return chr(ord("a") + (number - 1) % 26)
    if fmt == "upperLetter":
        return chr(ord("A") + (number - 1) % 26)
    if fmt == "lowerRoman":
        return _roman(number).lower()
    if fmt == "upperRoman":
        return _roman(number)
    if fmt == "decimalZero":
        return f"{number:02d}"
    return str(number)


def table_to_markdown(
    table,
    image_map: dict[str, str] | None = None,
    assets_name: str = "",
) -> str:
    if not table.rows:
        return ""
    image_map = image_map or {}
    lines = []
    for row_idx, row in enumerate(table.rows):
        cells = []
        for cell in row.cells:
            parts = []
            for paragraph in cell.paragraphs:
                text, images = paragraph_to_markdown(
                    paragraph,
                    image_map,
                    assets_name,
                    suppress_bold=(row_idx == 0),
                )
                if text.strip():
                    parts.append(text.strip())
                parts.extend(images)
            cell_text = "<br>".join(parts) if parts else " "
            cell_text = cell_text.replace("|", "\\|").replace("\n", " ")
            cells.append(cell_text)
        lines.append("| " + " | ".join(cells) + " |")
        if row_idx == 0:
            lines.append("| " + " | ".join("---" for _ in cells) + " |")
    return "\n".join(lines)


def extract_images_and_attachments(docx_path: str, assets_dir: Path) -> list[str]:
    extracted = []
    docx_file = Path(docx_path)
    assets_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(docx_file, "r") as zf:
        attachment_extensions = {
            ".xlsx",
            ".xls",
            ".pptx",
            ".ppt",
            ".pdf",
            ".doc",
            ".docx",
            ".zip",
            ".rar",
            ".csv",
            ".txt",
        }

        for entry in zf.namelist():
            name = Path(entry)
            ext = name.suffix.lower()

            if name.parent.name == "media" and "word" in entry.split("/"):
                out_path = assets_dir / name.name
            elif ext in attachment_extensions and "embeddings" in entry.split("/"):
                out_path = assets_dir / name.name
            else:
                continue

            if out_path.exists():
                stem = out_path.stem
                counter = 1
                while out_path.exists():
                    out_path = assets_dir / f"{stem}_{counter}{ext}"
                    counter += 1

            data = zf.read(entry)
            out_path.write_bytes(data)
            extracted.append(str(out_path))

    return extracted


def build_image_map(docx_path: str) -> dict[str, str]:
    image_map: dict[str, str] = {}
    docx_file = Path(docx_path)

    with zipfile.ZipFile(docx_file, "r") as zf:
        if "word/_rels/document.xml.rels" not in zf.namelist():
            return image_map

        rels_xml = zf.read("word/_rels/document.xml.rels")
        root = ET.fromstring(rels_xml)

        for rel in root:
            rid = rel.get("Id", "")
            target = rel.get("Target", "")
            rel_type = rel.get("Type", "")

            if any(t in rel_type for t in ("image", "oleObject")):
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif not target.startswith("word/"):
                    target = "word/" + target

                target_name = Path(target).name
                image_map[rid] = target_name

    return image_map


def get_inline_images(
    paragraph, image_map: dict[str, str], assets_name: str
) -> list[str]:
    return _extract_images_from_element(paragraph._p, image_map, assets_name)


def extract_metadata(doc, docx_path: str) -> str:
    props = doc.core_properties
    lines = ["---"]

    if props.title:
        lines.append(f"title: {_yaml_string(props.title)}")
    if props.author:
        lines.append(f"author: {_yaml_string(props.author)}")
    if props.created:
        lines.append(f"created: {_yaml_string(props.created.isoformat())}")
    if props.modified:
        lines.append(f"modified: {_yaml_string(props.modified.isoformat())}")
    if props.subject:
        lines.append(f"subject: {_yaml_string(props.subject)}")
    if props.keywords:
        lines.append(f"keywords: {_yaml_string(props.keywords)}")
    if props.category:
        lines.append(f"category: {_yaml_string(props.category)}")

    lines.append(f"source: {_yaml_string(Path(docx_path).name)}")
    lines.append("---")

    return "\n".join(lines)


def extract_headers_footers(doc) -> list[tuple[str, str]]:
    found: list[tuple[str, str]] = []
    seen: set[tuple[str, str]] = set()

    for section in doc.sections:
        for label, obj in (
            ("页眉", getattr(section, "header", None)),
            ("页脚", getattr(section, "footer", None)),
        ):
            if obj is None:
                continue
            parts = []
            try:
                for paragraph in obj.paragraphs:
                    text, _ = paragraph_to_markdown(paragraph, {}, "")
                    if text.strip():
                        parts.append(text.strip())
                for table in obj.tables:
                    table_text = table_to_markdown(table)
                    if table_text.strip():
                        parts.append(table_text.strip())
            except Exception:
                continue
            content = " / ".join(parts)
            if content and (label, content) not in seen:
                seen.add((label, content))
                found.append((label, content))
    return found


def docx_to_markdown(docx_path: str, output_dir: Path) -> str:
    doc = Document(docx_path)
    docx_name = Path(docx_path).stem
    assets_name = docx_name
    assets_dir = output_dir / assets_name

    extract_images_and_attachments(docx_path, assets_dir)
    image_map = build_image_map(docx_path)
    numbering = _build_numbering_map(doc)

    paragraphs_by_el = {id(p._p): p for p in doc.paragraphs}
    tables_by_el = {id(t._element): t for t in doc.tables}
    counters: dict[str, list[int]] = {}

    md_lines = []
    metadata = extract_metadata(doc, docx_path)
    md_lines.append(metadata)
    md_lines.append("")

    for element in doc.element.body:
        tag = _local_name(element.tag)

        if tag == "tbl":
            table = tables_by_el.get(id(element))
            if table is not None:
                md_lines.append(table_to_markdown(table, image_map, assets_name))
                md_lines.append("")
            continue

        if tag != "p":
            continue

        paragraph = paragraphs_by_el.get(id(element))
        if paragraph is None:
            continue

        text, inline_images = paragraph_to_markdown(
            paragraph,
            image_map,
            assets_name,
            suppress_bold=heading_level(paragraph) is not None,
        )

        level = heading_level(paragraph)
        if level is not None:
            md_lines.append(f"{'#' * level} {text}")
            md_lines.append("")
        else:
            list_info = _get_list_info(paragraph, numbering)
            if list_info is not None:
                num_id, ilvl, fmt = list_info
                indent = "    " * ilvl
                if fmt == "bullet":
                    prefix = "- "
                else:
                    values = counters.setdefault(num_id, [0] * 9)
                    values[ilvl] = values[ilvl] + 1
                    for deeper in range(ilvl + 1, len(values)):
                        values[deeper] = 0
                    prefix = f"{_format_number(values[ilvl], fmt)}. "
                md_lines.append(f"{indent}{prefix}{text}")
                md_lines.append("")
            elif not text.strip() and not inline_images:
                md_lines.append("")
            else:
                if text.strip():
                    alignment = paragraph.alignment
                    if alignment == WD_ALIGN_PARAGRAPH.CENTER:
                        md_lines.append(f'<div align="center">{text}</div>')
                    elif alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                        md_lines.append(f'<div align="right">{text}</div>')
                    else:
                        md_lines.append(text)
                    md_lines.append("")

        for img in inline_images:
            md_lines.append(img)
            md_lines.append("")

    headers_footers = extract_headers_footers(doc)
    if headers_footers:
        md_lines.append("## 页眉与页脚")
        md_lines.append("")
        for label, content in headers_footers:
            md_lines.append(f"- **{label}**：{content}")
        md_lines.append("")

    result = "\n".join(md_lines)
    while "\n\n\n" in result:
        result = result.replace("\n\n\n", "\n\n")

    return result.strip() + "\n"


# ---------------------------------------------------------------------------
# Writer helpers
# ---------------------------------------------------------------------------


def merge_style_config(defaults: dict, overrides: dict) -> dict:
    merged = deepcopy(defaults)
    for key, value in overrides.items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = merge_style_config(merged[key], value)
        else:
            merged[key] = value
    return merged


def build_markdown_parser() -> MarkdownIt:
    return (
        MarkdownIt("commonmark", {"breaks": True})
        .enable("table")
        .enable("strikethrough")
    )


def set_run_fonts(run, font_name: str, ascii_font: str | None = None) -> None:
    run.font.name = ascii_font or font_name
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), ascii_font or font_name)
    r_fonts.set(qn("w:hAnsi"), ascii_font or font_name)
    r_fonts.set(qn("w:eastAsia"), font_name)


def set_run_shading(run, fill: str) -> None:
    r_pr = run._element.get_or_add_rPr()
    shading = r_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        r_pr.append(shading)
    shading.set(qn("w:fill"), fill)


def set_paragraph_border(paragraph) -> None:
    p_pr = paragraph._element.get_or_add_pPr()
    borders = p_pr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        p_pr.append(borders)
    bottom = borders.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        borders.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "BFBFBF")


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:fill"), fill)


def apply_paragraph_style(paragraph, config: dict) -> None:
    paragraph_format = paragraph.paragraph_format
    if "line_spacing" in config:
        paragraph_format.line_spacing = config["line_spacing"]
    if "space_after" in config:
        paragraph_format.space_after = Pt(config["space_after"])
    if "left_indent" in config:
        paragraph_format.left_indent = Inches(config["left_indent"])


def _has_style(document, style_name: str) -> bool:
    try:
        document.styles[style_name]
        return True
    except KeyError:
        return False


def _move_run_to_container(paragraph, container, run) -> None:
    if container is None:
        return
    paragraph._p.remove(run._r)
    container.append(run._r)


def add_styled_run(
    paragraph,
    text: str,
    style_state: dict,
    config: dict,
    container=None,
    explicit_fonts: bool = True,
):
    run = paragraph.add_run(text)
    if explicit_fonts:
        font_name = config.get("font", DEFAULT_STYLE["body"]["font"])
        ascii_font = config.get("ascii_font", DEFAULT_STYLE["body"]["ascii_font"])
        size = config.get("size", DEFAULT_STYLE["body"]["size"])
        set_run_fonts(run, font_name, ascii_font)
        run.font.size = Pt(size)
    run.bold = style_state.get("bold") or False
    run.italic = style_state.get("italic") or False
    run.font.strike = style_state.get("strike") or False
    if style_state.get("underline"):
        run.underline = True
    if style_state.get("link"):
        run.underline = True
        run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
    if style_state.get("code"):
        set_run_fonts(run, config["code_inline"]["font"], config["code_inline"]["font"])
        run.font.size = Pt(config["code_inline"]["size"])
        set_run_shading(run, config["code_inline"]["background_color"])
    _move_run_to_container(paragraph, container, run)
    return run


def find_matching_token(
    tokens: list[Token], start: int, open_type: str, close_type: str
) -> int:
    depth = 1
    index = start + 1
    while index < len(tokens):
        token = tokens[index]
        if token.type == open_type:
            depth += 1
        elif token.type == close_type:
            depth -= 1
            if depth == 0:
                return index
        index += 1
    raise ValueError(f"Missing closing token for {open_type}")


def _add_image(
    paragraph,
    image_path: Path,
    config: dict,
    container=None,
) -> None:
    run = paragraph.add_run()
    inline = run.add_picture(str(image_path))
    max_width = Inches(float(config["image"].get("max_width_inches", 5.7)))
    max_height = Inches(float(config["image"].get("max_height_inches", 8.0)))
    width = inline.width
    height = inline.height
    scale = 1.0
    if width and width > max_width:
        scale = min(scale, max_width / width)
    if height and height > max_height:
        scale = min(scale, max_height / height)
    if scale < 1.0:
        inline.width = int(width * scale)
        inline.height = int(height * scale)
    _move_run_to_container(paragraph, container, run)


def render_inline_tokens(
    paragraph,
    tokens: list[Token],
    config: dict,
    markdown_path: Path,
    style_state: dict | None = None,
    container=None,
    explicit_fonts: bool = True,
) -> None:
    state = style_state or {}
    index = 0
    while index < len(tokens):
        token = tokens[index]
        if token.type == "text":
            add_styled_run(
                paragraph,
                token.content,
                state,
                config,
                container=container,
                explicit_fonts=explicit_fonts,
            )
        elif token.type in {"softbreak", "hardbreak"}:
            run = paragraph.add_run()
            run.add_break(WD_BREAK.LINE)
            _move_run_to_container(paragraph, container, run)
        elif token.type == "code_inline":
            add_styled_run(
                paragraph,
                token.content,
                {**state, "code": True},
                config,
                container=container,
                explicit_fonts=explicit_fonts,
            )
        elif token.type == "image":
            src = token.attrGet("src") or ""
            image_path = (
                (markdown_path.parent / src).resolve()
                if not Path(src).is_absolute()
                else Path(src)
            )
            if not image_path.exists():
                raise FileNotFoundError(f"Image file not found: {image_path}")
            _add_image(paragraph, image_path, config, container=container)
        elif token.type in {"strong_open", "em_open", "s_open"}:
            close_type = token.type.replace("_open", "_close")
            end = find_matching_token(tokens, index, token.type, close_type)
            nested_state = dict(state)
            if token.type == "strong_open":
                nested_state["bold"] = True
            elif token.type == "em_open":
                nested_state["italic"] = True
            elif token.type == "s_open":
                nested_state["strike"] = True
            render_inline_tokens(
                paragraph,
                tokens[index + 1 : end],
                config,
                markdown_path,
                nested_state,
                container=container,
                explicit_fonts=explicit_fonts,
            )
            index = end
        elif token.type == "link_open":
            close_type = "link_close"
            end = find_matching_token(tokens, index, token.type, close_type)
            href = token.attrGet("href") or ""
            if href and not state.get("link"):
                hyperlink = OxmlElement("w:hyperlink")
                if href.startswith("#"):
                    hyperlink.set(qn("w:anchor"), href[1:])
                else:
                    r_id = paragraph.part.relate_to(
                        href, RT.HYPERLINK, is_external=True
                    )
                    hyperlink.set(qn("r:id"), r_id)
                paragraph._p.append(hyperlink)
                render_inline_tokens(
                    paragraph,
                    tokens[index + 1 : end],
                    config,
                    markdown_path,
                    {**state, "link": True},
                    container=hyperlink,
                    explicit_fonts=explicit_fonts,
                )
            else:
                render_inline_tokens(
                    paragraph,
                    tokens[index + 1 : end],
                    config,
                    markdown_path,
                    {**state, "link": True},
                    container=container,
                    explicit_fonts=explicit_fonts,
                )
            index = end
        index += 1


def collect_table_rows(
    tokens: list[Token], start: int
) -> tuple[list[list[list[Token]]], int]:
    rows: list[list[list[Token]]] = []
    index = start + 1
    current_row: list[list[Token]] = []

    while index < len(tokens):
        token = tokens[index]
        if token.type == "table_close":
            if current_row:
                rows.append(current_row)
            return rows, index
        if token.type == "tr_open":
            current_row = []
        elif token.type in {"th_open", "td_open"}:
            inline_token = tokens[index + 1]
            current_row.append(inline_token.children or [])
        elif token.type == "tr_close":
            rows.append(current_row)
            current_row = []
        index += 1

    raise ValueError("Unclosed table token")


def add_table(
    document,
    rows: list[list[list[Token]]],
    config: dict,
    markdown_path: Path,
    explicit_fonts: bool = True,
) -> None:
    if not rows:
        return
    max_cols = max(len(row) for row in rows)
    table = document.add_table(rows=len(rows), cols=max_cols)
    try:
        table.style = "Table Grid"
    except KeyError:
        pass
    for row_index, row in enumerate(rows):
        for cell_index in range(max_cols):
            cell = table.cell(row_index, cell_index)
            paragraph = cell.paragraphs[0]
            paragraph.clear()
            if explicit_fonts:
                apply_paragraph_style(paragraph, config["body"])
            cell_tokens = row[cell_index] if cell_index < len(row) else []
            render_inline_tokens(
                paragraph,
                cell_tokens,
                config,
                markdown_path,
                explicit_fonts=explicit_fonts,
            )
            if row_index == 0:
                for run in paragraph.runs:
                    run.bold = config["table"].get("header_bold", True)
                set_cell_shading(cell, config["table"]["header_bg_color"])
    if rows:
        tr_pr = table.rows[0]._tr.get_or_add_trPr()
        if tr_pr.find(qn("w:tblHeader")) is None:
            tr_pr.append(OxmlElement("w:tblHeader"))


def configure_document(document, config: dict) -> None:
    section = document.sections[0]
    section.start_type = WD_SECTION.NEW_PAGE
    if config["page"].get("size") == "A4":
        section.page_width, section.page_height = PAGE_SIZE_A4
    section.top_margin = Cm(config["page"]["margin_top"])
    section.bottom_margin = Cm(config["page"]["margin_bottom"])
    section.left_margin = Cm(config["page"]["margin_left"])
    section.right_margin = Cm(config["page"]["margin_right"])


def _clear_document_body(document) -> None:
    body = document.element.body
    for child in list(body.iterchildren()):
        if child.tag == qn("w:sectPr"):
            continue
        body.remove(child)


class NumberingManager:
    def __init__(self, document):
        self.root = None
        try:
            self.root = document.part.numbering_part.element
        except Exception:
            self.root = None
        self.abstract_ids: dict[str, int] = {}

    def _next_abstract_id(self) -> int:
        ids = [
            int(el.get(qn("w:abstractNumId")))
            for el in self.root.findall(qn("w:abstractNum"))
            if el.get(qn("w:abstractNumId")) is not None
        ]
        return max(ids, default=-1) + 1

    def _next_num_id(self) -> int:
        ids = [
            int(el.get(qn("w:numId")))
            for el in self.root.findall(qn("w:num"))
            if el.get(qn("w:numId")) is not None
        ]
        return max(ids, default=0) + 1

    def _ensure_abstract(self, kind: str) -> int:
        if kind in self.abstract_ids:
            return self.abstract_ids[kind]
        abstract_id = self._next_abstract_id()
        abstract = OxmlElement("w:abstractNum")
        abstract.set(qn("w:abstractNumId"), str(abstract_id))
        nsid = OxmlElement("w:nsid")
        nsid.set(qn("w:val"), f"{abstract_id + 1:08X}")
        abstract.append(nsid)
        multi = OxmlElement("w:multiLevelType")
        multi.set(qn("w:val"), "multilevel")
        abstract.append(multi)

        for ilvl in range(9):
            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(ilvl))
            start = OxmlElement("w:start")
            start.set(qn("w:val"), "1")
            lvl.append(start)
            num_fmt = OxmlElement("w:numFmt")
            num_fmt.set(qn("w:val"), "bullet" if kind == "bullet" else "decimal")
            lvl.append(num_fmt)
            lvl_text = OxmlElement("w:lvlText")
            lvl_text.set(qn("w:val"), "•" if kind == "bullet" else f"%{ilvl + 1}.")
            lvl.append(lvl_text)
            lvl_jc = OxmlElement("w:lvlJc")
            lvl_jc.set(qn("w:val"), "left")
            lvl.append(lvl_jc)
            p_pr = OxmlElement("w:pPr")
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), str(420 * (ilvl + 1)))
            ind.set(qn("w:hanging"), "420")
            p_pr.append(ind)
            lvl.append(p_pr)
            abstract.append(lvl)

        first_num = self.root.find(qn("w:num"))
        if first_num is not None:
            position = list(self.root).index(first_num)
            self.root.insert(position, abstract)
        else:
            self.root.append(abstract)
        self.abstract_ids[kind] = abstract_id
        return abstract_id

    def new_list(self, kind: str) -> int | None:
        if self.root is None:
            return None
        abstract_id = self._ensure_abstract(kind)
        num_id = self._next_num_id()
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(num_id))
        abstract_ref = OxmlElement("w:abstractNumId")
        abstract_ref.set(qn("w:val"), str(abstract_id))
        num.append(abstract_ref)
        self.root.append(num)
        return num_id

    @staticmethod
    def apply(paragraph, num_id: int, ilvl: int) -> None:
        p_pr = paragraph._p.get_or_add_pPr()
        existing = p_pr.find(qn("w:numPr"))
        if existing is not None:
            p_pr.remove(existing)
        num_pr = OxmlElement("w:numPr")
        ilvl_el = OxmlElement("w:ilvl")
        ilvl_el.set(qn("w:val"), str(ilvl))
        num_pr.append(ilvl_el)
        num_id_el = OxmlElement("w:numId")
        num_id_el.set(qn("w:val"), str(num_id))
        num_pr.append(num_id_el)
        p_style = p_pr.find(qn("w:pStyle"))
        if p_style is not None:
            p_pr.insert(list(p_pr).index(p_style) + 1, num_pr)
        else:
            p_pr.insert(0, num_pr)


def markdown_to_docx(
    markdown_path: Path,
    output_path: Path,
    style_config: dict | None = None,
    template_path: Path | None = None,
    explicit_fonts: bool | None = None,
) -> None:
    if markdown_path.suffix.lower() != ".md":
        raise ValueError(
            f"Unsupported input format: {markdown_path.suffix}. Only .md is supported."
        )
    if template_path is not None:
        template_path = Path(template_path)
        if not template_path.exists():
            raise FileNotFoundError(f"Template not found: {template_path}")
        if template_path.suffix.lower() != ".docx":
            raise ValueError("Template must be a .docx file")
        if output_path.resolve() == template_path.resolve():
            raise ValueError("Output path must differ from template path")

    config = merge_style_config(DEFAULT_STYLE, style_config or {})
    if explicit_fonts is None:
        explicit_fonts = template_path is None

    parser = build_markdown_parser()
    tokens = parser.parse(markdown_path.read_text(encoding="utf-8"))

    if template_path is not None:
        document = Document(str(template_path))
        _clear_document_body(document)
        numbering_manager = NumberingManager(document)
    else:
        document = Document()
        configure_document(document, config)
        now = datetime.now(UTC).replace(microsecond=0, tzinfo=None)
        props = document.core_properties
        props.author = ""
        props.last_modified_by = ""
        props.created = now
        props.modified = now
        numbering_manager = NumberingManager(document)

    list_stack: list[dict] = []
    blockquote_depth = 0
    index = 0
    while index < len(tokens):
        token = tokens[index]
        if token.type == "heading_open":
            level = int(token.tag[1])
            inline_token = tokens[index + 1]
            paragraph = document.add_heading(level=level)
            paragraph.clear()
            if explicit_fonts:
                apply_paragraph_style(paragraph, config["body"])
            render_inline_tokens(
                paragraph,
                inline_token.children or [],
                config,
                markdown_path,
                explicit_fonts=explicit_fonts,
            )
            if explicit_fonts:
                heading_config = config["headings"][str(level)]
                for run in paragraph.runs:
                    set_run_fonts(
                        run,
                        heading_config["font"],
                        config["body"].get("ascii_font", heading_config["font"]),
                    )
                    run.font.size = Pt(heading_config["size"])
                    run.bold = heading_config.get("bold", True)
            index += 2
        elif token.type == "paragraph_open":
            inline_token = tokens[index + 1]
            frame = list_stack[-1] if list_stack else None
            paragraph_style = "Normal"
            if frame is not None:
                paragraph_style = (
                    "List Paragraph"
                    if _has_style(document, "List Paragraph")
                    else "Normal"
                )
            elif (
                blockquote_depth
                and template_path is not None
                and _has_style(document, "Quote")
            ):
                paragraph_style = "Quote"
            paragraph = document.add_paragraph(style=paragraph_style)
            paragraph.clear()
            if frame is not None:
                if explicit_fonts:
                    apply_paragraph_style(paragraph, config["body"])
                if frame["num_id"] is not None:
                    numbering_manager.apply(paragraph, frame["num_id"], frame["depth"])
                else:
                    fallback_style = (
                        "List Bullet" if frame["kind"] == "bullet" else "List Number"
                    )
                    if _has_style(document, fallback_style):
                        paragraph.style = document.styles[fallback_style]
            else:
                paragraph_config = (
                    config["blockquote"] if blockquote_depth else config["body"]
                )
                if explicit_fonts:
                    apply_paragraph_style(paragraph, paragraph_config)
            render_inline_tokens(
                paragraph,
                inline_token.children or [],
                config,
                markdown_path,
                explicit_fonts=explicit_fonts,
            )
            if blockquote_depth and explicit_fonts:
                for run in paragraph.runs:
                    run.italic = config["blockquote"].get("italic", False) or run.italic
            index += 2
        elif token.type == "bullet_list_open":
            depth = len(list_stack)
            num_id = numbering_manager.new_list("bullet")
            list_stack.append({"kind": "bullet", "num_id": num_id, "depth": depth})
        elif token.type == "ordered_list_open":
            depth = len(list_stack)
            num_id = numbering_manager.new_list("ordered")
            list_stack.append({"kind": "ordered", "num_id": num_id, "depth": depth})
        elif token.type in {"bullet_list_close", "ordered_list_close"}:
            if list_stack:
                list_stack.pop()
        elif token.type == "blockquote_open":
            blockquote_depth += 1
        elif token.type == "blockquote_close":
            blockquote_depth = max(0, blockquote_depth - 1)
        elif token.type in {"fence", "code_block"}:
            paragraph = document.add_paragraph()
            apply_paragraph_style(paragraph, config["code_block"])
            run = paragraph.add_run(token.content.rstrip("\n"))
            set_run_fonts(
                run, config["code_block"]["font"], config["code_block"]["font"]
            )
            run.font.size = Pt(config["code_block"]["size"])
            set_run_shading(run, config["code_block"]["background_color"])
        elif token.type == "hr":
            paragraph = document.add_paragraph()
            set_paragraph_border(paragraph)
        elif token.type == "table_open":
            rows, end_index = collect_table_rows(tokens, index)
            add_table(
                document,
                rows,
                config,
                markdown_path,
                explicit_fonts=explicit_fonts,
            )
            index = end_index
        index += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def build_style_overrides(args: argparse.Namespace) -> dict:
    overrides: dict = {}
    if getattr(args, "style_config", None):
        config_path = Path(args.style_config)
        if not config_path.exists():
            raise FileNotFoundError(f"Style config not found: {config_path}")
        overrides = json.loads(config_path.read_text(encoding="utf-8"))
        if not isinstance(overrides, dict):
            raise ValueError("Style config must be a JSON object")

    if getattr(args, "body_font", None) or getattr(args, "body_size", None):
        overrides.setdefault("body", {})
    if getattr(args, "body_font", None):
        overrides["body"]["font"] = args.body_font
    if getattr(args, "body_size", None):
        overrides["body"]["size"] = args.body_size

    for level in (1, 2, 3, 4, 5, 6):
        font_value = getattr(args, f"h{level}_font", None)
        size_value = getattr(args, f"h{level}_size", None)
        if font_value or size_value:
            overrides.setdefault("headings", {})
            overrides["headings"].setdefault(str(level), {})
        if font_value:
            overrides["headings"][str(level)]["font"] = font_value
        if size_value:
            overrides["headings"][str(level)]["size"] = size_value

    if getattr(args, "image_max_width", None):
        overrides.setdefault("image", {})
        overrides["image"]["max_width_inches"] = args.image_max_width

    return merge_style_config(DEFAULT_STYLE, overrides)


def parse_write_options(argv: list[str]) -> dict:
    parser = argparse.ArgumentParser(prog="main.py write")
    parser.add_argument("input_md")
    parser.add_argument("output_docx", nargs="?")
    parser.add_argument("--style-config")
    parser.add_argument("--body-font")
    parser.add_argument("--body-size", type=float)
    for level in (1, 2, 3, 4, 5, 6):
        parser.add_argument(f"--h{level}-font")
        parser.add_argument(f"--h{level}-size", type=float)
    parser.add_argument("--image-max-width", type=float)
    args = parser.parse_args(argv)
    return build_style_overrides(args)


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------


def _parse_rels(zf: zipfile.ZipFile) -> dict[str, tuple[str, str, str]]:
    rels: dict[str, tuple[str, str, str]] = {}
    path = "word/_rels/document.xml.rels"
    if path not in zf.namelist():
        return rels
    root = ET.fromstring(zf.read(path))
    for rel in root:
        rid = rel.get("Id", "")
        rel_type = rel.get("Type", "")
        target = rel.get("Target", "")
        mode = rel.get("TargetMode", "")
        if rid:
            rels[rid] = (rel_type, target, mode)
    return rels


def _normalize_target(target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("word", target))


def iter_all_paragraphs(document):
    seen: set[int] = set()

    def yield_new(paragraph):
        key = id(paragraph._p)
        if key in seen:
            return
        seen.add(key)
        yield paragraph

    def iter_table(table):
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield from yield_new(paragraph)
                for nested in cell.tables:
                    yield from iter_table(nested)

    for paragraph in document.paragraphs:
        yield from yield_new(paragraph)
    for table in document.tables:
        yield from iter_table(table)

    for section in document.sections:
        for attr in (
            "header",
            "footer",
            "first_page_header",
            "first_page_footer",
            "even_page_header",
            "even_page_footer",
        ):
            try:
                container = getattr(section, attr)
            except Exception:
                continue
            if container is None:
                continue
            try:
                for paragraph in container.paragraphs:
                    yield from yield_new(paragraph)
                for table in container.tables:
                    yield from iter_table(table)
            except Exception:
                continue


def validate_docx(docx_path: str) -> list[dict]:
    issues: list[dict] = []

    def add(level: str, code: str, message: str) -> None:
        issues.append({"level": level, "code": code, "message": message})

    path = Path(docx_path)
    if not path.exists():
        add("error", "file-not-found", f"File not found: {docx_path}")
        return issues

    try:
        document = Document(str(path))
    except Exception as exc:
        add("error", "open-failed", f"Cannot open document: {exc}")
        return issues

    usable_width = None
    usable_height = None
    if document.sections:
        section = document.sections[0]
        try:
            usable_width = (
                section.page_width - section.left_margin - section.right_margin
            )
            usable_height = (
                section.page_height - section.top_margin - section.bottom_margin
            )
        except Exception:
            pass

    for index, shape in enumerate(document.inline_shapes, 1):
        if usable_width and shape.width > usable_width + 45720:
            width_value = shape.width / 914400
            limit_value = usable_width / 914400
            message = (
                f"Image {index} width {width_value:.2f}in exceeds usable width "
                f"{limit_value:.2f}in"
            )
            add("error", "image-overflow", message)
        if usable_height and shape.height > usable_height + 45720:
            height_value = shape.height / 914400
            limit_height = usable_height / 914400
            message = (
                f"Image {index} height {height_value:.2f}in exceeds usable height "
                f"{limit_height:.2f}in"
            )
            add("error", "image-overflow", message)

    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = set(zf.namelist())
            rels = _parse_rels(zf)
            if "word/document.xml" not in names:
                add("error", "broken-package", "Missing word/document.xml")
            else:
                root = ET.fromstring(zf.read("word/document.xml"))
                for hyperlink in root.iter(qn("w:hyperlink")):
                    rid = hyperlink.get(qn("r:id"))
                    anchor = hyperlink.get(qn("w:anchor"))
                    if not rid and not anchor:
                        add(
                            "warning",
                            "empty-hyperlink",
                            "Hyperlink element has no target",
                        )
                        continue
                    if rid:
                        rel = rels.get(rid)
                        if rel is None:
                            add(
                                "error",
                                "broken-hyperlink",
                                f"Hyperlink relationship {rid} not found",
                            )
                        else:
                            rel_type, target, _mode = rel
                            if "hyperlink" not in rel_type:
                                message = f"Relationship {rid} type is not hyperlink"
                                add("warning", "unusual-hyperlink", message)
                            if not target:
                                add(
                                    "error",
                                    "empty-hyperlink",
                                    f"Hyperlink relationship {rid} has empty target",
                                )
                for blip in root.iter(qn("a:blip")):
                    rid = blip.get(qn("r:embed"))
                    if not rid:
                        continue
                    rel = rels.get(rid)
                    if rel is None:
                        add(
                            "error",
                            "broken-image",
                            f"Image relationship {rid} not found",
                        )
                        continue
                    _type, target, _mode = rel
                    resolved = _normalize_target(target)
                    if resolved not in names:
                        add(
                            "error",
                            "broken-image",
                            f"Image target missing from package: {resolved}",
                        )
    except zipfile.BadZipFile:
        add("error", "invalid-package", "File is not a valid docx/zip package")

    previous_heading: int | None = None
    empty_paragraphs = 0
    placeholder_counts: dict[str, int] = {}
    markdown_residue: list[str] = []

    for paragraph in document.paragraphs:
        text = paragraph.text or ""
        style_name = paragraph.style.name if paragraph.style else ""
        if style_name.startswith("Heading"):
            try:
                level = int(style_name.replace("Heading", "").strip())
            except ValueError:
                level = None
            if level is not None:
                if previous_heading is not None and level > previous_heading + 1:
                    message = (
                        f"Heading level jumps from H{previous_heading} to H{level}: "
                        f"{text[:40]}"
                    )
                    add("warning", "heading-skip", message)
                previous_heading = level
        if not text.strip():
            empty_paragraphs += 1
            if empty_paragraphs >= 5:
                add(
                    "warning",
                    "empty-paragraphs",
                    "Five or more consecutive empty paragraphs detected",
                )
                empty_paragraphs = 0
        else:
            empty_paragraphs = 0
        for match in PLACEHOLDER_RE.finditer(text):
            key = next(group for group in match.groups() if group is not None)
            placeholder_counts[key] = placeholder_counts.get(key, 0) + 1
        if (
            re.match(r"^\s{0,3}#{1,6}\s+", text)
            or re.search(r"\*\*[^*]+\*\*", text)
            or re.search(r"\]\([^)]+\)", text)
        ):
            markdown_residue.append(text[:60])

    if placeholder_counts:
        keys = "、".join(sorted(placeholder_counts)[:5])
        add(
            "warning",
            "placeholders",
            f"Unfilled placeholder(s) detected ({len(placeholder_counts)}): {keys}",
        )
    if markdown_residue:
        message = (
            f"Possible Markdown residue in {len(markdown_residue)} paragraph(s): "
            f"{markdown_residue[0]}"
        )
        add("warning", "markdown-residue", message)

    return issues


def format_validation_issues(issues: list[dict]) -> str:
    lines = []
    for issue in issues:
        level = issue["level"].upper()
        lines.append(f"[{level}] {issue['code']}: {issue['message']}")
    return "\n".join(lines)


def _report_validation(
    docx_path: str, json_output: bool = False, strict: bool = False
) -> int:
    issues = validate_docx(docx_path)
    errors = [issue for issue in issues if issue["level"] == "error"]
    warnings = [issue for issue in issues if issue["level"] == "warning"]

    if json_output:
        print(
            json.dumps(
                {"path": str(docx_path), "ok": not errors, "issues": issues},
                ensure_ascii=False,
                indent=2,
            )
        )
    elif issues:
        print(format_validation_issues(issues))
    else:
        print("Validation: passed")

    if errors:
        return 1
    if strict and warnings:
        return 1
    return 0


# ---------------------------------------------------------------------------
# Template placeholder filling
# ---------------------------------------------------------------------------


def _replace_in_paragraph(paragraph, mapping: dict[str, str]) -> int:
    replaced = 0
    for _ in range(500):
        runs = paragraph.runs
        combined = "".join(run.text or "" for run in runs)
        if not combined:
            break
        match = None
        for candidate in PLACEHOLDER_RE.finditer(combined):
            key = next(group for group in candidate.groups() if group is not None)
            if key in mapping:
                match = (candidate, key)
                break
        if match is None:
            break
        candidate, key = match
        start, end = candidate.start(), candidate.end()
        value = str(mapping[key])

        spans = []
        position = 0
        for run in runs:
            text = run.text or ""
            spans.append((run, position, position + len(text), text))
            position += len(text)

        first_index = None
        last_index = None
        for i, (_run, s, e, _text) in enumerate(spans):
            if s <= start < e:
                first_index = i
                break
        for i, (_run, s, e, _text) in enumerate(spans):
            if s < end <= e:
                last_index = i
        if first_index is None or last_index is None:
            break

        first_run, first_start, _first_end, first_text = spans[first_index]
        last_run, last_start, _last_end, last_text = spans[last_index]
        prefix = first_text[: start - first_start]
        suffix = last_text[end - last_start :]

        if first_index == last_index:
            first_run.text = prefix + value + suffix
        else:
            first_run.text = prefix + value
            for i in range(first_index + 1, last_index):
                spans[i][0].text = ""
            last_run.text = suffix
        replaced += 1
    return replaced


def fill_docx(
    template_path: Path,
    output_path: Path,
    mapping: dict[str, str],
) -> tuple[dict[str, int], list[str]]:
    template_path = Path(template_path)
    output_path = Path(output_path)
    if not template_path.exists():
        raise FileNotFoundError(f"File not found: {template_path}")
    if template_path.suffix.lower() != ".docx":
        raise ValueError("Input must be a .docx file")
    if output_path.resolve() == template_path.resolve():
        raise ValueError("Output path must differ from template path; use a new file")

    document = Document(str(template_path))
    counts: dict[str, int] = {}
    for paragraph in iter_all_paragraphs(document):
        count = _replace_in_paragraph(paragraph, mapping)
        if count:
            counts["_total"] = counts.get("_total", 0) + count

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)

    remaining: list[str] = []
    for paragraph in iter_all_paragraphs(document):
        for match in PLACEHOLDER_RE.finditer(paragraph.text or ""):
            key = next(group for group in match.groups() if group is not None)
            if key not in remaining:
                remaining.append(key)
    return counts, remaining


# ---------------------------------------------------------------------------
# CLI handlers
# ---------------------------------------------------------------------------


def handle_read_command(file_path: str, output_dir: str | None) -> int:
    path = Path(file_path)
    if not path.exists():
        print(f"Error: File not found: {file_path}", file=sys.stderr)
        return 1

    if path.suffix.lower() != ".docx":
        print(
            f"Error: Unsupported format: {path.suffix}. Only .docx is supported.",
            file=sys.stderr,
        )
        return 1

    out = Path(output_dir) if output_dir else Path.cwd() / "docs" / "extracted"
    out.mkdir(parents=True, exist_ok=True)

    md_content = docx_to_markdown(str(path), out)
    md_file = out / f"{path.stem}.md"
    md_file.write_text(md_content, encoding="utf-8")

    assets_dir = out / path.stem
    asset_count = 0
    if assets_dir.exists():
        asset_count = len([file for file in assets_dir.iterdir() if file.is_file()])

    print(f"Success: {path.name}")
    print(f"Markdown: {md_file}")
    if asset_count > 0:
        print(f"Assets: {assets_dir} ({asset_count} files)")
    return 0


def _add_write_arguments(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("input_md")
    parser.add_argument("output_docx", nargs="?")
    parser.add_argument("--style-config")
    parser.add_argument("--body-font")
    parser.add_argument("--body-size", type=float)
    for level in (1, 2, 3, 4, 5, 6):
        parser.add_argument(f"--h{level}-font")
        parser.add_argument(f"--h{level}-size", type=float)
    parser.add_argument("--image-max-width", type=float)


def _has_explicit_style_overrides(args: argparse.Namespace) -> bool:
    if getattr(args, "style_config", None):
        return True
    if getattr(args, "body_font", None) or getattr(args, "body_size", None):
        return True
    if getattr(args, "image_max_width", None):
        return True
    for level in (1, 2, 3, 4, 5, 6):
        if getattr(args, f"h{level}_font", None) or getattr(
            args, f"h{level}_size", None
        ):
            return True
    return False


def handle_write_command(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(prog="main.py write")
    _add_write_arguments(parser)
    parser.add_argument(
        "--template", help="Use an existing .docx as style/layout template"
    )
    parser.add_argument("--skip-validation", action="store_true")
    args = parser.parse_args(argv)

    input_md = Path(args.input_md)
    if not input_md.exists():
        print(f"Error: File not found: {input_md}", file=sys.stderr)
        return 1
    if input_md.suffix.lower() != ".md":
        print(
            f"Error: Unsupported format: {input_md.suffix}. Only .md is supported.",
            file=sys.stderr,
        )
        return 1

    output_docx = (
        Path(args.output_docx) if args.output_docx else input_md.with_suffix(".docx")
    )
    template_path = Path(args.template) if args.template else None
    style = build_style_overrides(args)
    explicit_fonts = template_path is None or _has_explicit_style_overrides(args)
    markdown_to_docx(
        input_md,
        output_docx,
        style,
        template_path=template_path,
        explicit_fonts=explicit_fonts,
    )

    if not args.skip_validation:
        issues = validate_docx(str(output_docx))
        errors = [issue for issue in issues if issue["level"] == "error"]
        warnings = [issue for issue in issues if issue["level"] == "warning"]
        if errors:
            print("Validation failed:", file=sys.stderr)
            print(format_validation_issues(errors), file=sys.stderr)
            return 1
        print(f"Success: {output_docx}")
        if warnings:
            print(format_validation_issues(warnings))
    else:
        print(f"Success: {output_docx}")
    return 0


def handle_validate_command(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(prog="main.py validate")
    parser.add_argument("docx_path")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args(argv)
    return _report_validation(args.docx_path, json_output=args.json, strict=args.strict)


def handle_fill_command(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(prog="main.py fill")
    parser.add_argument("input_docx")
    parser.add_argument("output_docx", nargs="?")
    parser.add_argument("--data", help="JSON file mapping placeholder keys to values")
    parser.add_argument(
        "--set", dest="set_values", action="append", default=[], metavar="KEY=VALUE"
    )
    parser.add_argument("--skip-validation", action="store_true")
    args = parser.parse_args(argv)

    input_path = Path(args.input_docx)
    if not input_path.exists():
        print(f"Error: File not found: {input_path}", file=sys.stderr)
        return 1
    if input_path.suffix.lower() != ".docx":
        print("Error: Input must be a .docx file", file=sys.stderr)
        return 1

    output_path = (
        Path(args.output_docx)
        if args.output_docx
        else input_path.with_name(f"{input_path.stem}_filled.docx")
    )

    mapping: dict[str, str] = {}
    try:
        if args.data:
            data_path = Path(args.data)
            if not data_path.exists():
                print(f"Error: Data file not found: {data_path}", file=sys.stderr)
                return 1
            loaded = json.loads(data_path.read_text(encoding="utf-8"))
            if not isinstance(loaded, dict):
                print("Error: Data file must contain a JSON object", file=sys.stderr)
                return 1
            mapping.update({str(k): str(v) for k, v in loaded.items()})
        for item in args.set_values:
            key, separator, value = item.partition("=")
            if not separator or not key:
                print(f"Error: Invalid --set value: {item}", file=sys.stderr)
                return 1
            mapping[key] = value
        if not mapping:
            print(
                "Error: Provide --data <values.json> and/or --set KEY=VALUE",
                file=sys.stderr,
            )
            return 1

        counts, remaining = fill_docx(input_path, output_path, mapping)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Success: {output_path}")
    print(f"Replaced: {counts.get('_total', 0)} placeholder(s)")
    if remaining:
        print(f"Warning: Unfilled placeholders remain: {', '.join(remaining)}")

    if not args.skip_validation:
        issues = validate_docx(str(output_path))
        errors = [issue for issue in issues if issue["level"] == "error"]
        if errors:
            print("Validation failed:", file=sys.stderr)
            print(format_validation_issues(errors), file=sys.stderr)
            return 1
        warnings = [issue for issue in issues if issue["level"] == "warning"]
        if warnings:
            print(format_validation_issues(warnings))
    return 0


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: python main.py <docx_file> [output_dir]", file=sys.stderr)
        print("       python main.py read <docx_file> [output_dir]", file=sys.stderr)
        print(
            "       python main.py write <input.md> [output.docx] [options]",
            file=sys.stderr,
        )
        print(
            "       python main.py validate <file.docx> [--json] [--strict]",
            file=sys.stderr,
        )
        print(
            "       python main.py fill <template.docx> [output.docx] "
            "--data values.json",
            file=sys.stderr,
        )
        return 1

    try:
        if sys.argv[1] == "write":
            return handle_write_command(sys.argv[2:])
        if sys.argv[1] == "validate":
            return handle_validate_command(sys.argv[2:])
        if sys.argv[1] == "fill":
            return handle_fill_command(sys.argv[2:])
        if sys.argv[1] == "read":
            return handle_read_command(
                sys.argv[2],
                sys.argv[3] if len(sys.argv) > 3 else None,
            )
        return handle_read_command(
            sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None
        )
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
