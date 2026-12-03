#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""自动排版技能的确定性 DOCX 辅助脚本。

只负责可重复的结构检查、格式套用、文本替换和修改报告生成；
期刊规范判断、病句改写、公式内容提取仍由 Agent 结合参考资料完成。
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Emu, Inches, Mm, Pt
from docx.text.paragraph import Paragraph

SCHEMA_VERSION = "1.0"

ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

DEFAULT_RULES = {
    "title": {"max_index": 4},
    "author": {"patterns": []},
    "abstract": [r"^摘\s*要[:：]?", r"^Abstract\b"],
    "keywords": [r"^关\s*键\s*词[:：]?", r"^Key\s*words?\b"],
    "heading1": [
        r"^第[一二三四五六七八九十百零0-9]+[章部分]",
        r"^\d+\s+[^\d]",
    ],
    "heading2": [r"^\d+\.\d+\s+"],
    "heading3": [r"^\d+\.\d+\.\d+\s+"],
    "caption": [r"^(图|表|Fig\.?|Figure|Table)\s*\d+"],
    "reference": [r"^参考文献\s*$", r"^References\s*$"],
}

DEFAULT_PROFILE = {
    "schema_version": SCHEMA_VERSION,
    "journal": {
        "name": "",
        "source_urls": [],
        "retrieved_at": "",
        "notes": "",
    },
    "page": {
        "width_cm": 21.0,
        "height_cm": 29.7,
        "orientation": "portrait",
        "margin_top_cm": 2.54,
        "margin_bottom_cm": 2.54,
        "margin_left_cm": 3.17,
        "margin_right_cm": 3.17,
        "header_distance_cm": 1.5,
        "footer_distance_cm": 1.75,
    },
    "styles": {
        "normal": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 12,
            "bold": False,
            "italic": False,
            "line_spacing": 1.5,
            "space_before_pt": 0,
            "space_after_pt": 0,
            "alignment": "justify",
            "first_line_chars": 2,
        },
        "title": {
            "font_cn": "黑体",
            "font_en": "Times New Roman",
            "size_pt": 18,
            "bold": True,
            "alignment": "center",
            "line_spacing": 1.5,
            "space_before_pt": 12,
            "space_after_pt": 12,
        },
        "author": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 12,
            "alignment": "center",
            "space_before_pt": 6,
            "space_after_pt": 6,
        },
        "abstract": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 10.5,
            "line_spacing": 1.25,
            "alignment": "justify",
            "first_line_chars": 0,
        },
        "keywords": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 10.5,
            "line_spacing": 1.25,
            "alignment": "justify",
            "first_line_chars": 0,
        },
        "heading1": {
            "font_cn": "黑体",
            "font_en": "Times New Roman",
            "size_pt": 14,
            "bold": True,
            "alignment": "left",
            "line_spacing": 1.5,
            "space_before_pt": 12,
            "space_after_pt": 6,
        },
        "heading2": {
            "font_cn": "黑体",
            "font_en": "Times New Roman",
            "size_pt": 12,
            "bold": True,
            "alignment": "left",
            "line_spacing": 1.5,
            "space_before_pt": 8,
            "space_after_pt": 4,
        },
        "heading3": {
            "font_cn": "黑体",
            "font_en": "Times New Roman",
            "size_pt": 12,
            "bold": True,
            "alignment": "left",
            "line_spacing": 1.5,
            "space_before_pt": 6,
            "space_after_pt": 3,
        },
        "caption": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 10.5,
            "alignment": "center",
            "line_spacing": 1.25,
            "space_before_pt": 3,
            "space_after_pt": 6,
        },
        "reference": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 10.5,
            "line_spacing": 1.25,
            "alignment": "justify",
            "first_line_chars": 0,
            "hanging_indent_chars": 2,
        },
        "table": {
            "font_cn": "宋体",
            "font_en": "Times New Roman",
            "size_pt": 10.5,
            "alignment": "center",
        },
    },
    "paragraph_rules": DEFAULT_RULES,
    "role_overrides": {},
    "figures": {
        "max_width_cm": 14.5,
        "max_height_cm": 20.0,
        "center": True,
        "keep_ratio": True,
        "shrink_only": False,
        "allow_enlarge": True,
        "target_width_ratio": 0.92,
        "max_enlarge_ratio": 1.15,
        "min_print_dpi": 150,
        "boundary_tolerance_cm": 0.15,
        "caption_reserve_cm": 1.0,
        "paragraph_space_before_pt": 3,
        "paragraph_space_after_pt": 6,
        "keep_with_next": True,
    },
    "tables": {"center": True, "apply_cell_font": True},
    "formulas": {
        "engine": "MathType",
        "insert_mode": "toggle_tex",
        "marker_prefix": "@@MATH:",
        "display_numbering": "right",
        "require_mathType": True,
    },
    "report": {"include_before_after": True},
}


def now_iso() -> str:
    return dt.datetime.now().astimezone().isoformat(timespec="seconds")


def load_json(path: str | Path) -> Any:
    with Path(path).open("r", encoding="utf-8-sig") as f:
        return json.load(f)


def save_json(path: str | Path, data: Any) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def append_jsonl(path: str | Path, records: Iterable[dict[str, Any]]) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8") as f:
        for record in records:
            f.write(json.dumps(record, ensure_ascii=False, sort_keys=False) + "\n")


def parse_length(value: Any, default_unit: str = "cm") -> int:
    if isinstance(value, (int, float)):
        unit = default_unit
        number = float(value)
    else:
        text = str(value).strip().lower()
        match = re.match(r"^([0-9]+(?:\.[0-9]+)?)\s*(cm|mm|pt|in|inch|inches)?$", text)
        if not match:
            raise ValueError(f"无法解析长度：{value}")
        number = float(match.group(1))
        unit = match.group(2) or default_unit
    if unit == "cm":
        return int(Cm(number))
    if unit == "mm":
        return int(Mm(number))
    if unit == "pt":
        return int(Pt(number))
    if unit in {"in", "inch", "inches"}:
        return int(Inches(number))
    raise ValueError(f"不支持的长度单位：{unit}")


def set_run_font(run, spec: dict[str, Any] | None) -> None:
    if not spec:
        return
    font_cn = spec.get("font_cn") or spec.get("font_name_cn")
    font_en = spec.get("font_en") or spec.get("font_name_en") or font_cn
    if font_en:
        run.font.name = font_en
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    if font_cn:
        r_fonts.set(qn("w:eastAsia"), font_cn)
    if font_en:
        r_fonts.set(qn("w:ascii"), font_en)
        r_fonts.set(qn("w:hAnsi"), font_en)
    if spec.get("size_pt") is not None:
        run.font.size = Pt(float(spec["size_pt"]))
    if "bold" in spec:
        run.font.bold = bool(spec["bold"])
    if "italic" in spec:
        run.font.italic = bool(spec["italic"])
    if "underline" in spec:
        run.font.underline = bool(spec["underline"])
    if spec.get("color"):
        run.font.color.rgb = spec["color"]


def set_style_font(doc, style_name: str, spec: dict[str, Any]) -> None:
    try:
        style = doc.styles[style_name]
    except KeyError:
        return
    font_cn = spec.get("font_cn") or spec.get("font_name_cn")
    font_en = spec.get("font_en") or spec.get("font_name_en") or font_cn
    if font_en:
        style.font.name = font_en
    if spec.get("size_pt") is not None:
        style.font.size = Pt(float(spec["size_pt"]))
    if "bold" in spec:
        style.font.bold = bool(spec["bold"])
    if "italic" in spec:
        style.font.italic = bool(spec["italic"])
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    if font_cn:
        r_fonts.set(qn("w:eastAsia"), font_cn)
    if font_en:
        r_fonts.set(qn("w:ascii"), font_en)
        r_fonts.set(qn("w:hAnsi"), font_en)


def set_paragraph_format(paragraph: Paragraph, spec: dict[str, Any]) -> None:
    pf = paragraph.paragraph_format
    if spec.get("alignment"):
        pf.alignment = ALIGN_MAP.get(str(spec["alignment"]).lower(), WD_ALIGN_PARAGRAPH.JUSTIFY)
    if spec.get("line_spacing") is not None:
        value = spec["line_spacing"]
        if isinstance(value, str) and value.lower() in {"exact", "at_least"}:
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY if value.lower() == "exact" else WD_LINE_SPACING.AT_LEAST
            pf.line_spacing = Pt(float(spec.get("line_spacing_pt", 12)))
        else:
            pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            pf.line_spacing = float(value)
    if spec.get("space_before_pt") is not None:
        pf.space_before = Pt(float(spec["space_before_pt"]))
    if spec.get("space_after_pt") is not None:
        pf.space_after = Pt(float(spec["space_after_pt"]))
    if spec.get("left_indent_cm") is not None:
        pf.left_indent = Cm(float(spec["left_indent_cm"]))
    if spec.get("right_indent_cm") is not None:
        pf.right_indent = Cm(float(spec["right_indent_cm"]))

    p_pr = paragraph._p.get_or_add_pPr()
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)
    if spec.get("first_line_chars") is not None:
        chars = int(float(spec["first_line_chars"]) * 100)
        if chars > 0:
            ind.set(qn("w:firstLineChars"), str(chars))
            ind.set(qn("w:firstLine"), str(int(float(spec.get("size_pt", 12)) * 2 * 20)))
        else:
            for attr in ("w:firstLineChars", "w:firstLine"):
                if ind.get(qn(attr)) is not None:
                    del ind.attrib[qn(attr)]
    if spec.get("hanging_indent_chars") is not None:
        chars = int(float(spec["hanging_indent_chars"]) * 100)
        ind.set(qn("w:hangingChars"), str(chars))
        ind.set(qn("w:hanging"), str(int(float(spec.get("size_pt", 10.5)) * chars / 100 * 20)))


def paragraph_snapshot(paragraph: Paragraph) -> dict[str, Any]:
    pf = paragraph.paragraph_format
    first_run = paragraph.runs[0] if paragraph.runs else None
    return {
        "text": paragraph.text[:120],
        "style": paragraph.style.name if paragraph.style else "",
        "alignment": str(pf.alignment) if pf.alignment is not None else "",
        "font_cn": (first_run.font.name if first_run and first_run.font.name else ""),
        "size_pt": first_run.font.size.pt if first_run and first_run.font.size else None,
        "bold": first_run.font.bold if first_run else None,
        "line_spacing": pf.line_spacing,
        "space_before_pt": pf.space_before.pt if pf.space_before else None,
        "space_after_pt": pf.space_after.pt if pf.space_after else None,
        "first_line_indent": str(pf.first_line_indent) if pf.first_line_indent else "",
    }


def all_paragraphs(doc: Document) -> list[Paragraph]:
    return [Paragraph(p_el, doc) for p_el in doc.element.body.iter(qn("w:p"))]


def classify_paragraph(paragraph: Paragraph, index: int, profile: dict[str, Any], in_table: bool = False) -> str:
    overrides = profile.get("role_overrides", {})
    if str(index) in overrides:
        return overrides[str(index)]
    text = re.sub(r"\s+", " ", paragraph.text.strip())
    if not text:
        return "body"
    rules = profile.get("paragraph_rules", DEFAULT_RULES)
    if in_table:
        if any(re.search(p, text, re.I) for p in rules.get("caption", [])):
            return "caption"
        return "table"

    if index <= int(rules.get("title", {}).get("max_index", 4)) and not any(
        re.search(p, text, re.I) for role in ("abstract", "keywords", "heading1") for p in rules.get(role, [])
    ):
        if index == 0 or (index <= 2 and len(text) <= 80 and not text.endswith(("。", ".", "；", ";"))):
            return "title"

    for role in ("abstract", "keywords", "caption", "reference", "heading3", "heading2", "heading1"):
        patterns = rules.get(role, [])
        if patterns and any(re.search(p, text, re.I) for p in patterns):
            return role
    return "body"


def apply_page_setup(doc: Document, page: dict[str, Any], changes: list[dict[str, Any]]) -> None:
    for section_index, section in enumerate(doc.sections):
        before = {
            "width_cm": round(section.page_width.cm, 3),
            "height_cm": round(section.page_height.cm, 3),
            "top_cm": round(section.top_margin.cm, 3),
            "bottom_cm": round(section.bottom_margin.cm, 3),
            "left_cm": round(section.left_margin.cm, 3),
            "right_cm": round(section.right_margin.cm, 3),
        }
        width = parse_length(page.get("width_cm", 21.0))
        height = parse_length(page.get("height_cm", 29.7))
        section.page_width = width
        section.page_height = height
        section.orientation = WD_ORIENT.PORTRAIT if width <= height else WD_ORIENT.LANDSCAPE
        section.top_margin = parse_length(page.get("margin_top_cm", 2.54))
        section.bottom_margin = parse_length(page.get("margin_bottom_cm", 2.54))
        section.left_margin = parse_length(page.get("margin_left_cm", 3.17))
        section.right_margin = parse_length(page.get("margin_right_cm", 3.17))
        section.header_distance = parse_length(page.get("header_distance_cm", 1.5))
        section.footer_distance = parse_length(page.get("footer_distance_cm", 1.75))
        columns = page.get("columns")
        if columns:
            cols = section._sectPr.find(qn("w:cols"))
            if cols is None:
                cols = OxmlElement("w:cols")
                section._sectPr.append(cols)
            cols.set(qn("w:num"), str(int(columns)))
            if int(columns) == 2:
                cols.set(qn("w:space"), str(int(float(page.get("column_space_cm", 0.65)) * 566.929)))
                cols.set(qn("w:equalWidth"), "1")
        after = {
            "width_cm": round(section.page_width.cm, 3),
            "height_cm": round(section.page_height.cm, 3),
            "top_cm": round(section.top_margin.cm, 3),
            "bottom_cm": round(section.bottom_margin.cm, 3),
            "left_cm": round(section.left_margin.cm, 3),
            "right_cm": round(section.right_margin.cm, 3),
        }
        if before != after:
            changes.append({
                "category": "page_setup",
                "location": f"section:{section_index}",
                "before": json.dumps(before, ensure_ascii=False),
                "after": json.dumps(after, ensure_ascii=False),
                "reason": "按格式要求统一纸张、方向和页边距",
                "status": "applied",
            })


def apply_header_footer_cleanup(doc: Document, profile: dict[str, Any], changes: list[dict[str, Any]]) -> None:
    page = profile.get("page", {})
    if not page.get("clear_headers_footers", False):
        return

    for section_index, section in enumerate(doc.sections):
        for story_name, story in (("header", section.header), ("footer", section.footer)):
            before_text = "\n".join(p.text for p in story.paragraphs)
            has_field = any(
                paragraph._p.findall(".//" + qn("w:fldChar"))
                for paragraph in story.paragraphs
            )
            if not before_text.strip() and not has_field:
                continue
            story.is_linked_to_previous = False
            for paragraph in story.paragraphs:
                for child in list(paragraph._p):
                    if child.tag != qn("w:pPr"):
                        paragraph._p.remove(child)
            changes.append({
                "category": "header_footer_cleanup",
                "location": f"section:{section_index}:{story_name}",
                "before": before_text[:500],
                "after": "",
                "reason": "按期刊投稿要求清空页眉页脚文本和页码域；保留空页眉页脚部件。",
                "status": "applied",
            })


def apply_styles(doc: Document, profile: dict[str, Any], changes: list[dict[str, Any]]) -> None:
    style_map = {
        "normal": "Normal",
        "title": "Title",
        "author": "Subtitle",
        "heading1": "Heading 1",
        "heading2": "Heading 2",
        "heading3": "Heading 3",
        "caption": "Caption",
    }
    for role, style_name in style_map.items():
        spec = profile.get("styles", {}).get(role)
        if spec:
            set_style_font(doc, style_name, spec)


def apply_paragraphs(doc: Document, profile: dict[str, Any], changes: list[dict[str, Any]]) -> None:
    styles = profile.get("styles", {})
    paragraphs = all_paragraphs(doc)
    table_paragraph_ids = set()
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                table_paragraph_ids.update(id(p._p) for p in cell.paragraphs)

    for index, paragraph in enumerate(paragraphs):
        if not paragraph.text.strip():
            continue
        in_table = id(paragraph._p) in table_paragraph_ids
        role = classify_paragraph(paragraph, index, profile, in_table=in_table)
        spec = styles.get(role) or styles.get("normal")
        before = paragraph_snapshot(paragraph)
        if spec:
            set_paragraph_format(paragraph, spec)
            for run in paragraph.runs:
                set_run_font(run, spec)
        after = paragraph_snapshot(paragraph)
        relevant = {
            "alignment", "font_cn", "size_pt", "bold", "line_spacing",
            "space_before_pt", "space_after_pt", "first_line_indent",
        }
        if any(before.get(k) != after.get(k) for k in relevant):
            changes.append({
                "category": "paragraph_format",
                "location": f"paragraph:{index}",
                "before": json.dumps({k: before.get(k) for k in relevant}, ensure_ascii=False),
                "after": json.dumps({k: after.get(k) for k in relevant}, ensure_ascii=False),
                "reason": f"按{role}样式统一字体、字号、缩进、行距和对齐",
                "status": "applied",
                "text": paragraph.text[:160],
            })


def figure_content_limits(doc: Document, profile: dict[str, Any], cfg: dict[str, Any]) -> tuple[int, int, float, float]:
    page = profile.get("page", {})
    if page:
        page_w = float(page.get("width_cm", 21.0))
        page_h = float(page.get("height_cm", 29.7))
        top = float(page.get("margin_top_cm", 2.54))
        bottom = float(page.get("margin_bottom_cm", 2.54))
        left = float(page.get("margin_left_cm", 3.17))
        right = float(page.get("margin_right_cm", 3.17))
        columns = max(1, int(page.get("columns", 1) or 1))
        column_space = float(page.get("column_space_cm", 0.65)) if columns > 1 else 0.0
        available_w = max(1.0, page_w - left - right - (columns - 1) * column_space) / columns
        available_h = max(1.0, page_h - top - bottom)
    else:
        section = doc.sections[0]
        available_w = section.page_width.cm - section.left_margin.cm - section.right_margin.cm
        available_h = section.page_height.cm - section.top_margin.cm - section.bottom_margin.cm

    tolerance = float(cfg.get("boundary_tolerance_cm", 0.15))
    caption_reserve = float(cfg.get("caption_reserve_cm", 1.0))
    max_w_cm = min(float(cfg.get("max_width_cm", available_w)), available_w - tolerance)
    max_h_cm = min(float(cfg.get("max_height_cm", available_h - caption_reserve)), available_h - caption_reserve)
    return int(Cm(max_w_cm)), int(Cm(max_h_cm)), max_w_cm, max_h_cm


def inline_image_dpi(shape: Any, target_width_cm: float) -> float | None:
    try:
        image = shape.image
    except Exception:
        return None
    content_type = str(getattr(image, "content_type", "")).lower()
    if any(token in content_type for token in ("svg", "emf", "wmf", "vector")):
        return 10000.0
    px_width = getattr(image, "px_width", None)
    if not px_width:
        return None
    return float(px_width) / max(target_width_cm, 0.1) * 2.54


def adjust_inline_figure_paragraph(shape: Any, doc: Document, cfg: dict[str, Any], changes: list[dict[str, Any]], index: int) -> None:
    if not cfg.get("center", True):
        return
    paragraph_el = shape._inline.getparent()
    while paragraph_el is not None and not paragraph_el.tag.endswith("}p"):
        paragraph_el = paragraph_el.getparent()
    if paragraph_el is None:
        return

    paragraph = Paragraph(paragraph_el, doc)
    if paragraph.text.strip():
        return

    before = {
        "alignment": str(paragraph.alignment),
        "first_line_indent_cm": round(paragraph.paragraph_format.first_line_indent.cm, 3) if paragraph.paragraph_format.first_line_indent is not None else None,
        "space_before_pt": paragraph.paragraph_format.space_before.pt if paragraph.paragraph_format.space_before is not None else None,
        "space_after_pt": paragraph.paragraph_format.space_after.pt if paragraph.paragraph_format.space_after is not None else None,
    }
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = 0
    if cfg.get("paragraph_space_before_pt") is not None:
        paragraph.paragraph_format.space_before = Pt(float(cfg["paragraph_space_before_pt"]))
    if cfg.get("paragraph_space_after_pt") is not None:
        paragraph.paragraph_format.space_after = Pt(float(cfg["paragraph_space_after_pt"]))
    if cfg.get("keep_with_next", True):
        paragraph.paragraph_format.keep_with_next = True

    after = {
        "alignment": str(paragraph.alignment),
        "first_line_indent_cm": round(paragraph.paragraph_format.first_line_indent.cm, 3) if paragraph.paragraph_format.first_line_indent is not None else None,
        "space_before_pt": paragraph.paragraph_format.space_before.pt if paragraph.paragraph_format.space_before is not None else None,
        "space_after_pt": paragraph.paragraph_format.space_after.pt if paragraph.paragraph_format.space_after is not None else None,
    }
    if before != after:
        changes.append({
            "category": "figure_position",
            "location": f"inline_shape:{index}:paragraph",
            "before": json.dumps(before, ensure_ascii=False),
            "after": json.dumps(after, ensure_ascii=False),
            "reason": "图片段落居中、清除首行缩进并统一段间距，使图片与题注排版更美观",
            "status": "applied",
        })


def adjust_figures(doc: Document, profile: dict[str, Any], changes: list[dict[str, Any]]) -> None:
    cfg = profile.get("figures", {})
    max_w, max_h, max_w_cm, _ = figure_content_limits(doc, profile, cfg)
    allow_enlarge = cfg.get("allow_enlarge", True) and not cfg.get("shrink_only", False)
    target_w_cm = max_w_cm * float(cfg.get("target_width_ratio", 0.92))

    for index, shape in enumerate(doc.inline_shapes):
        before = {"width_cm": round(shape.width.cm, 3), "height_cm": round(shape.height.cm, 3)}
        current_w_cm = shape.width.cm
        hard_scale = min(max_w / shape.width, max_h / shape.height, 1.0)
        scale = hard_scale

        if allow_enlarge and hard_scale >= 1.0 and current_w_cm < target_w_cm:
            dpi = inline_image_dpi(shape, target_w_cm)
            if dpi is not None and dpi >= float(cfg.get("min_print_dpi", 150)):
                enlarge_scale = min(
                    target_w_cm / current_w_cm,
                    max_h / shape.height,
                    float(cfg.get("max_enlarge_ratio", 1.15)),
                )
                scale = max(scale, enlarge_scale)

        if cfg.get("keep_ratio", True):
            shape.width = int(shape.width * scale)
            shape.height = int(shape.height * scale)
        else:
            shape.width = min(shape.width, max_w)
            shape.height = min(shape.height, max_h)

        after = {"width_cm": round(shape.width.cm, 3), "height_cm": round(shape.height.cm, 3)}
        if before != after:
            reason = "等比缩放图片以适配版心并避免超页" if scale <= 1.0 else "在分辨率允许时适度放大图片，使版面更饱满"
            changes.append({
                "category": "figure_size",
                "location": f"inline_shape:{index}",
                "before": json.dumps(before, ensure_ascii=False),
                "after": json.dumps(after, ensure_ascii=False),
                "reason": reason,
                "status": "applied",
            })
        adjust_inline_figure_paragraph(shape, doc, cfg, changes, index)

    for index, anchor in enumerate(doc.element.body.iter(qn("wp:anchor"))):
        extent = anchor.find(qn("wp:extent"))
        if extent is None:
            continue
        before = {"width_cm": round(int(extent.get("cx")) / 360000, 3), "height_cm": round(int(extent.get("cy")) / 360000, 3)}
        cx, cy = int(extent.get("cx")), int(extent.get("cy"))
        scale = min(max_w / cx, max_h / cy, 1.0)
        extent.set("cx", str(int(cx * scale)))
        extent.set("cy", str(int(cy * scale)))
        after = {"width_cm": round(int(extent.get("cx")) / 360000, 3), "height_cm": round(int(extent.get("cy")) / 360000, 3)}
        if before != after:
            changes.append({
                "category": "figure_size",
                "location": f"floating_anchor:{index}",
                "before": json.dumps(before, ensure_ascii=False),
                "after": json.dumps(after, ensure_ascii=False),
                "reason": "等比缩放浮动图片以适配版心；浮动位置需人工确认是否遮挡文字",
                "status": "applied",
            })


def adjust_tables(doc: Document, profile: dict[str, Any], changes: list[dict[str, Any]]) -> None:
    cfg = profile.get("tables", {})
    if not cfg.get("center", True):
        return
    spec = profile.get("styles", {}).get("table")
    for index, table in enumerate(doc.tables):
        before = str(table.alignment)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        if before != str(table.alignment):
            changes.append({
                "category": "table_layout",
                "location": f"table:{index}",
                "before": before,
                "after": str(table.alignment),
                "reason": "表格居中并统一单元格字体",
                "status": "applied",
            })
        if cfg.get("apply_cell_font", True) and spec:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            set_run_font(run, spec)


def cmd_init_profile(args: argparse.Namespace) -> int:
    profile = json.loads(json.dumps(DEFAULT_PROFILE))
    profile["journal"]["name"] = args.journal or ""
    profile["journal"]["retrieved_at"] = now_iso()
    save_json(args.output, profile)
    print(f"已生成格式配置：{args.output}")
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    doc = Document(args.input)
    paragraphs = []
    for index, p in enumerate(all_paragraphs(doc)):
        paragraphs.append({
            "index": index,
            "text": p.text,
            "style": p.style.name if p.style else "",
            "alignment": str(p.alignment) if p.alignment is not None else "",
            "font": p.runs[0].font.name if p.runs and p.runs[0].font.name else "",
            "size_pt": p.runs[0].font.size.pt if p.runs and p.runs[0].font.size else None,
            "bold": p.runs[0].font.bold if p.runs else None,
            "line_spacing": p.paragraph_format.line_spacing,
        })
    sections = []
    for i, s in enumerate(doc.sections):
        sections.append({
            "index": i,
            "page_width_cm": round(s.page_width.cm, 3),
            "page_height_cm": round(s.page_height.cm, 3),
            "margins_cm": {
                "top": round(s.top_margin.cm, 3),
                "bottom": round(s.bottom_margin.cm, 3),
                "left": round(s.left_margin.cm, 3),
                "right": round(s.right_margin.cm, 3),
            },
        })
    data = {
        "file": str(Path(args.input).resolve()),
        "inspected_at": now_iso(),
        "sections": sections,
        "paragraph_count": len(paragraphs),
        "paragraphs": paragraphs,
        "table_count": len(doc.tables),
        "inline_shape_count": len(doc.inline_shapes),
        "inline_shapes": [
            {"index": i, "width_cm": round(s.width.cm, 3), "height_cm": round(s.height.cm, 3)}
            for i, s in enumerate(doc.inline_shapes)
        ],
        "omml_equation_count": len(doc.element.body.findall(".//" + qn("m:oMath"))),
        "ole_object_count": len(doc.element.body.findall(".//" + qn("w:object"))),
    }
    save_json(args.output, data)
    print(f"已生成结构检查结果：{args.output}")
    return 0


def cmd_extract_template(args: argparse.Namespace) -> int:
    doc = Document(args.template)
    profile = json.loads(json.dumps(DEFAULT_PROFILE))
    if doc.sections:
        s = doc.sections[0]
        profile["page"].update({
            "width_cm": round(s.page_width.cm, 3),
            "height_cm": round(s.page_height.cm, 3),
            "margin_top_cm": round(s.top_margin.cm, 3),
            "margin_bottom_cm": round(s.bottom_margin.cm, 3),
            "margin_left_cm": round(s.left_margin.cm, 3),
            "margin_right_cm": round(s.right_margin.cm, 3),
        })
    style_roles = {
        "Normal": "normal", "Title": "title", "Subtitle": "author",
        "Heading 1": "heading1", "Heading 2": "heading2", "Heading 3": "heading3",
        "Caption": "caption",
    }
    for style in doc.styles:
        role = style_roles.get(style.name)
        if not role:
            continue
        spec = profile["styles"][role]
        font = style.font
        if font.name:
            spec["font_en"] = font.name
        if font.size:
            spec["size_pt"] = font.size.pt
        if font.bold is not None:
            spec["bold"] = font.bold
        r_pr = style.element.find(qn("w:rPr"))
        if r_pr is not None:
            r_fonts = r_pr.find(qn("w:rFonts"))
            if r_fonts is not None and r_fonts.get(qn("w:eastAsia")):
                spec["font_cn"] = r_fonts.get(qn("w:eastAsia"))
        pf = style.paragraph_format
        if pf.line_spacing is not None:
            spec["line_spacing"] = pf.line_spacing
        if pf.space_before is not None:
            spec["space_before_pt"] = pf.space_before.pt
        if pf.space_after is not None:
            spec["space_after_pt"] = pf.space_after.pt
    profile["journal"]["notes"] = f"从模板提取：{Path(args.template).name}；仍需人工核对期刊官方要求。"
    save_json(args.output, profile)
    print(f"已从模板提取初始配置：{args.output}")
    return 0


def cmd_apply_profile(args: argparse.Namespace) -> int:
    input_path = Path(args.input)
    output_path = Path(args.output)
    if input_path.resolve() == output_path.resolve():
        backup = input_path.with_suffix(input_path.suffix + ".bak.docx")
        shutil.copy2(input_path, backup)
    else:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(input_path, output_path)
    profile = load_json(args.profile)
    doc = Document(output_path)
    changes: list[dict[str, Any]] = []
    apply_page_setup(doc, profile.get("page", {}), changes)
    apply_header_footer_cleanup(doc, profile, changes)
    apply_styles(doc, profile, changes)
    apply_paragraphs(doc, profile, changes)
    adjust_figures(doc, profile, changes)
    adjust_tables(doc, profile, changes)
    doc.save(output_path)
    if args.changes_output:
        append_jsonl(args.changes_output, changes)
    print(f"已输出排版文档：{output_path}")
    print(f"记录格式修改 {len(changes)} 条：{args.changes_output or '未指定 --changes-output'}")
    return 0


def cmd_apply_edits(args: argparse.Namespace) -> int:
    edits = load_json(args.edits)
    if isinstance(edits, dict):
        edits = edits.get("edits", [])
    input_path = Path(args.input)
    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(input_path, output_path)
    doc = Document(output_path)
    paragraphs = all_paragraphs(doc)
    changes = []
    failures = []
    for edit in edits:
        index = int(edit["paragraph_index"])
        old = edit.get("old", "")
        new = edit.get("new", "")
        if index < 0 or index >= len(paragraphs):
            failures.append({"id": edit.get("id"), "reason": "paragraph_index 越界"})
            continue
        paragraph = paragraphs[index]
        before = paragraph.text
        if old not in before:
            failures.append({"id": edit.get("id"), "reason": "未找到 old 原文", "old": old})
            continue
        replaced = False
        original_runs = [(run, run.text) for run in paragraph.runs]
        start = before.find(old)
        end = start + len(old)
        pos = 0
        for run, original_text in original_runs:
            r_start, r_end = pos, pos + len(original_text)
            pos = r_end
            if r_end <= start or r_start >= end:
                continue
            local_start = max(start, r_start) - r_start
            local_end = min(end, r_end) - r_start
            if r_start <= start < r_end:
                run.text = original_text[:local_start] + new + original_text[local_end:]
            else:
                run.text = original_text[:local_start] + original_text[local_end:]
            replaced = True
        if not replaced and paragraph.runs:
            paragraph.runs[0].text = before.replace(old, new, 1)
            replaced = True
        after = paragraph.text
        if replaced:
            changes.append({
                "id": edit.get("id", f"G{len(changes)+1:03d}"),
                "category": edit.get("category", "grammar"),
                "location": f"paragraph:{index}",
                "before": before,
                "after": after,
                "reason": edit.get("reason", "病句或文字表达修正"),
                "status": "applied",
            })
    doc.save(output_path)
    if args.changes_output:
        append_jsonl(args.changes_output, changes)
    if failures:
        failure_path = Path(args.changes_output).with_suffix(".failures.json") if args.changes_output else output_path.with_suffix(".failures.json")
        save_json(failure_path, failures)
        print(f"有 {len(failures)} 条替换失败，详见：{failure_path}")
    print(f"已应用文本修改 {len(changes)} 条：{output_path}")
    return 0 if not failures else 2


def cmd_log_change(args: argparse.Namespace) -> int:
    record = {
        "id": args.id or f"C{now_iso().replace('-', '').replace(':', '').replace('+', '_')}",
        "category": args.category,
        "location": args.location,
        "before": args.before or "",
        "after": args.after or "",
        "reason": args.reason or "",
        "status": args.status or "applied",
        "created_at": now_iso(),
    }
    append_jsonl(args.changes, [record])
    print(f"已追加修改记录：{args.changes}")
    return 0


def load_change_records(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    text = path.read_text(encoding="utf-8-sig").strip()
    if not text:
        return []
    try:
        data = json.loads(text)
        if isinstance(data, list):
            return [item for item in data if isinstance(item, dict)]
        if isinstance(data, dict):
            if isinstance(data.get("results"), list):
                return [item for item in data["results"] if isinstance(item, dict)]
            return [data]
    except json.JSONDecodeError:
        pass
    records = []
    for line in text.splitlines():
        line = line.strip()
        if line:
            records.append(json.loads(line))
    return records


def cmd_report(args: argparse.Namespace) -> int:
    changes: list[dict[str, Any]] = []
    for path in args.changes:
        changes.extend(load_change_records(Path(path)))
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(10.5)
    normal_r_pr = normal_style.element.get_or_add_rPr()
    normal_r_fonts = normal_r_pr.find(qn("w:rFonts"))
    if normal_r_fonts is None:
        normal_r_fonts = OxmlElement("w:rFonts")
        normal_r_pr.append(normal_r_fonts)
    normal_r_fonts.set(qn("w:eastAsia"), "宋体")
    doc.add_heading("论文排版修改报告", level=0)
    meta = doc.add_table(rows=0, cols=2)
    meta.style = "Table Grid"
    for key, value in [
        ("原始论文", args.input or ""),
        ("排版后论文", args.output_docx or ""),
        ("期刊/格式来源", args.journal or ""),
        ("生成时间", now_iso()),
        ("修改记录总数", str(len(changes))),
    ]:
        row = meta.add_row().cells
        row[0].text = key
        row[1].text = str(value or "")
    counter = Counter(c.get("category", "未分类") for c in changes)
    doc.add_heading("一、修改统计", level=1)
    summary = doc.add_table(rows=1, cols=2)
    summary.style = "Table Grid"
    summary.rows[0].cells[0].text = "类别"
    summary.rows[0].cells[1].text = "数量"
    for category, count in sorted(counter.items()):
        row = summary.add_row().cells
        row[0].text = category
        row[1].text = str(count)
    doc.add_heading("二、修改明细", level=1)
    if not changes:
        doc.add_paragraph("未读取到修改记录。若本次仅完成人工检查，请补充 changes.jsonl 后重新生成报告。")
    else:
        table = doc.add_table(rows=1, cols=6)
        table.style = "Table Grid"
        headers = ["编号", "类别", "位置", "修改前", "修改后", "原因/状态"]
        for i, h in enumerate(headers):
            table.rows[0].cells[i].text = h
        for c in changes:
            row = table.add_row().cells
            row[0].text = str(c.get("id", ""))
            row[1].text = str(c.get("category", ""))
            row[2].text = str(c.get("location", ""))
            row[3].text = str(c.get("before", ""))[:1000]
            row[4].text = str(c.get("after", ""))[:1000]
            row[5].text = f"{c.get('reason', '')}；{c.get('status', '')}"
    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    print(f"已生成修改报告：{output}")
    return 0


def cmd_lint_text(args: argparse.Namespace) -> int:
    if args.input.lower().endswith(".docx"):
        doc = Document(args.input)
        texts = [p.text for p in all_paragraphs(doc)]
    else:
        texts = Path(args.input).read_text(encoding="utf-8-sig").splitlines()
    rules = [
        ("重复标点", re.compile(r"([，。；：！？,.!?;:])\1+")),
        ("中文间多余空格", re.compile(r"[\u4e00-\u9fff]\s+[\u4e00-\u9fff]")),
        ("重复词语", re.compile(r"([\u4e00-\u9fff]{1,3})\1")),
        ("中文语境英文逗号", re.compile(r"[\u4e00-\u9fff],\s*[\u4e00-\u9fff]")),
        ("未闭合括号", re.compile(r"[（(][^）)]*$")),
    ]
    findings = []
    for i, text in enumerate(texts):
        for name, pattern in rules:
            for match in pattern.finditer(text):
                findings.append({
                    "paragraph_index": i,
                    "rule": name,
                    "match": match.group(0),
                    "context": text[max(0, match.start() - 30):min(len(text), match.end() + 30)],
                })
    save_json(args.output, {"input": args.input, "generated_at": now_iso(), "findings": findings})
    print(f"已生成疑似问题清单：{args.output}，共 {len(findings)} 条")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="自动排版技能辅助脚本")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("init-profile", help="生成格式配置模板")
    p.add_argument("--output", required=True)
    p.add_argument("--journal", default="")
    p.set_defaults(func=cmd_init_profile)

    p = sub.add_parser("inspect", help="检查 DOCX 结构")
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    p.set_defaults(func=cmd_inspect)

    p = sub.add_parser("extract-template", help="从 DOCX 模板提取初始配置")
    p.add_argument("--template", required=True)
    p.add_argument("--output", required=True)
    p.set_defaults(func=cmd_extract_template)

    p = sub.add_parser("apply-profile", help="按 JSON 配置排版")
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    p.add_argument("--profile", required=True)
    p.add_argument("--changes-output")
    p.set_defaults(func=cmd_apply_profile)

    p = sub.add_parser("apply-edits", help="按 JSON 编辑清单替换病句")
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    p.add_argument("--edits", required=True)
    p.add_argument("--changes-output")
    p.set_defaults(func=cmd_apply_edits)

    p = sub.add_parser("log-change", help="追加一条修改记录")
    p.add_argument("--changes", required=True)
    p.add_argument("--category", required=True)
    p.add_argument("--location", required=True)
    p.add_argument("--before", default="")
    p.add_argument("--after", default="")
    p.add_argument("--reason", default="")
    p.add_argument("--status", default="applied")
    p.add_argument("--id")
    p.set_defaults(func=cmd_log_change)

    p = sub.add_parser("report", help="生成 DOCX 修改报告")
    p.add_argument("--changes", nargs="+", required=True)
    p.add_argument("--output", required=True)
    p.add_argument("--input", default="")
    p.add_argument("--output-docx", default="")
    p.add_argument("--journal", default="")
    p.set_defaults(func=cmd_report)

    p = sub.add_parser("lint-text", help="输出基础文本疑似问题")
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    p.set_defaults(func=cmd_lint_text)
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
