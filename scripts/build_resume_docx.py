#!/usr/bin/env python3
"""Build a one-page Chinese resume DOCX in either approved style.

Usage:
    python build_resume_docx.py --input resume_data.json --output resume.docx --style A

Style A: 墨蓝稳投版 (ATS main version)
Style B: 青灰轻设计版 (lighter visual version, still single-column)
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT_ASCII = "Arial"
FONT_EAST = "微软雅黑"

STYLES = {
    "A": {
        "name": "墨蓝稳投版",
        "accent": "1F3A5F",
        "dark": "17324D",
        "text": "1F2937",
        "muted": "5F6B76",
        "date": "566370",
        "separator": "B0BAC4",
        "summary_text": "2B3945",
        "summary_fill": "F3F6F8",
        "summary_border_sz": 26,
        "section_text": "172B3A",
        "section_fill": None,
        "section_left_sz": 26,
        "section_has_bottom": True,
        "divider": "D3DCE4",
        "role_detail": "6B7280",
        "edu_detail": "34464F",
        "top_margin": 1.5,
    },
    "B": {
        "name": "青灰轻设计版",
        "accent": "1E6B72",
        "dark": "172B3A",
        "text": "1F2937",
        "muted": "5F6B76",
        "date": "566370",
        "separator": "B0BAC4",
        "summary_text": "263A3D",
        "summary_fill": "EDF6F6",
        "summary_border_sz": 24,
        "section_text": "174446",
        "section_fill": "EAF3F3",
        "section_left_sz": 28,
        "section_has_bottom": False,
        "divider": "D3DCE4",
        "role_detail": "6B7280",
        "edu_detail": "34464F",
        "top_margin": 1.4,
        "head_fill": "1E4E52",
        "head_text": "FFFFFF",
        "head_role": "D6ECEC",
        "head_contact": "C7E1E1",
    },
}


def rgb(hex_color: str) -> RGBColor:
    hex_color = hex_color.lstrip("#")
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))


def style_run(run, size: float, color: str, bold: bool = False) -> None:
    run.font.name = FONT_ASCII
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_EAST)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)


def add_run(paragraph, text: str, size: float, color: str, bold: bool = False):
    run = paragraph.add_run(text)
    style_run(run, size, color, bold)
    return run


def set_spacing(paragraph, before: float = 0, after: float = 0, line: float = 1.0,
                left: float | None = None, right: float | None = None,
                first_line: float | None = None, keep_next: bool = False) -> None:
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if left is not None:
        pf.left_indent = Cm(left)
    if right is not None:
        pf.right_indent = Cm(right)
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)
    pf.keep_with_next = keep_next
    pf.widow_control = True


def set_shading(paragraph, fill: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    shd = pPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        pPr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)


def set_border(paragraph, edge: str, color: str, size_eighths: int, space_pt: int) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    existing = pBdr.find(qn(f"w:{edge}"))
    if existing is not None:
        pBdr.remove(existing)
    border = OxmlElement(f"w:{edge}")
    border.set(qn("w:val"), "single")
    border.set(qn("w:sz"), str(size_eighths))
    border.set(qn("w:space"), str(space_pt))
    border.set(qn("w:color"), color.strip("#"))
    pBdr.append(border)


def add_right_tab(paragraph, cm: float = 18.0) -> None:
    paragraph.paragraph_format.tab_stops.add_tab_stop(Cm(cm), WD_TAB_ALIGNMENT.RIGHT)


def split_highlights(text: str, highlights: list[str]):
    """Yield (chunk, is_highlight) preserving order; longest match wins."""
    candidates = sorted({h for h in highlights if h}, key=len, reverse=True)
    chunks = []
    i = 0
    while i < len(text):
        matched = next((h for h in candidates if text.startswith(h, i)), None)
        if matched:
            if chunks and chunks[-1][1]:
                chunks[-1] = (chunks[-1][0] + matched, True)
            else:
                chunks.append((matched, True))
            i += len(matched)
        else:
            if chunks and not chunks[-1][1]:
                chunks[-1] = (chunks[-1][0] + text[i], False)
            else:
                chunks.append((text[i], False))
            i += 1
    return chunks


def add_rich(paragraph, text: str, highlights: list[str], base_color: str,
             accent: str, size: float = 10.0, base_bold: bool = False) -> None:
    for chunk, is_hl in split_highlights(text, highlights):
        add_run(paragraph, chunk, size, accent if is_hl else base_color,
                bold=True if is_hl else base_bold)


def normalize_item(item) -> dict:
    if isinstance(item, str):
        return {"label": "", "text": item}
    if isinstance(item, dict):
        return {"label": str(item.get("label", "")), "text": str(item.get("text", ""))}
    raise ValueError("list items must be strings or {label, text} objects")


def validate_data(data: dict) -> dict:
    personal = data.get("personal") or {}
    for key in ("name", "target_role"):
        if not str(personal.get(key, "")).strip():
            raise ValueError(f"missing personal.{key}")
    summary = data.get("summary")
    if isinstance(summary, str):
        summary = {"text": summary}
    if not isinstance(summary, dict) or not str(summary.get("text", "")).strip():
        raise ValueError("missing summary.text")
    data["summary"] = summary
    data.setdefault("advantages", [])
    data.setdefault("experience", [])
    data.setdefault("skills", [])
    data.setdefault("education", [])
    data.setdefault("highlights", [])
    if not data["experience"] and not data["education"]:
        raise ValueError("at least one of experience or education is required")
    return data


def header_a(doc: Document, data: dict, st: dict) -> None:
    p = doc.add_paragraph()
    set_spacing(p, before=10, after=4, line=1.0)
    add_right_tab(p, 18.0)
    personal = data["personal"]
    add_run(p, personal["name"], 30, "17324D", True)
    add_run(p, "\t", 12, st["accent"])
    add_run(p, personal["target_role"], 12, st["accent"], True)

    p = doc.add_paragraph()
    set_spacing(p, before=0, after=8, line=1.0)
    set_border(p, "bottom", st["divider"], 6, 9)
    parts = [personal.get("location", ""), personal.get("phone", ""), personal.get("email", "")]
    for idx, part in enumerate([x for x in parts if x]):
        if idx:
            add_run(p, "   ｜   ", 9.5, st["separator"])
        add_run(p, part, 9.5, st["muted"])


def header_b(doc: Document, data: dict, st: dict) -> None:
    personal = data["personal"]
    head_fill = st["head_fill"]

    p = doc.add_paragraph()
    set_spacing(p, before=12, after=0, line=1.0, left=0.35, right=0.3)
    set_shading(p, head_fill)
    add_run(p, personal["name"], 31, st["head_text"], True)
    add_run(p, "   " + personal["target_role"], 12, st["head_role"], True)

    tags = [str(x) for x in data.get("header_tags", []) if str(x).strip()]
    p = doc.add_paragraph()
    set_spacing(p, before=0, after=0, line=1.1, left=0.35, right=0.3)
    set_shading(p, head_fill)
    if tags:
        add_run(p, "  ｜  ".join(tags), 9.5, st["head_role"])

    p = doc.add_paragraph()
    set_spacing(p, before=0, after=11, line=1.15, left=0.35, right=0.3)
    set_shading(p, head_fill)
    parts = [personal.get("location", ""), personal.get("phone", ""), personal.get("email", "")]
    add_run(p, "  ｜  ".join([x for x in parts if x]), 9.5, st["head_contact"])


def summary_box(doc: Document, data: dict, st: dict, variant: str) -> None:
    p = doc.add_paragraph()
    before, after = (11, 7) if variant == "A" else (5, 5)
    set_spacing(p, before=before, after=after, line=1.4, left=0.25, right=0.2)
    set_shading(p, st["summary_fill"])
    set_border(p, "left", st["accent"], st["summary_border_sz"], 4)
    summary = data["summary"]
    highlights = summary.get("highlights", data.get("highlights", []))
    add_rich(p, summary["text"], highlights, st["summary_text"], st["accent"], 10.0)


def section_header(doc: Document, title: str, st: dict, variant: str) -> None:
    p = doc.add_paragraph()
    if variant == "A":
        set_spacing(p, before=15, after=6, line=1.0, left=0.2, keep_next=True)
        set_border(p, "left", st["accent"], st["section_left_sz"], 5)
        set_border(p, "bottom", st["divider"], 6, 3)
        add_run(p, title, 11.5, st["section_text"], True)
    else:
        set_spacing(p, before=13, after=6, line=1.0, left=0.25, right=0.1, keep_next=True)
        set_shading(p, st["section_fill"])
        set_border(p, "left", st["accent"], st["section_left_sz"], 4)
        add_run(p, title, 11.0, st["section_text"], True)


def bullet(doc: Document, item, st: dict, default_highlights: list[str], after: float = 3.0) -> None:
    item = normalize_item(item)
    p = doc.add_paragraph()
    set_spacing(p, before=0, after=after, line=1.38, left=0.55, first_line=-0.35)
    add_run(p, "•  ", 10.0, st["accent"], True)
    label = item["label"].strip()
    if label:
        add_run(p, label + "：", 10.0, st["accent"], True)
    highlights = item.get("highlights", default_highlights)
    add_rich(p, item["text"], highlights, st["text"], st["accent"], 10.0)


def experience_block(doc: Document, exp: dict, st: dict, default_highlights: list[str]) -> None:
    p = doc.add_paragraph()
    set_spacing(p, before=1, after=1, line=1.0)
    add_right_tab(p, 18.0)
    add_run(p, str(exp.get("company", "")), 10.5, st["dark"], True)
    add_run(p, "\t", 9, st["date"])
    add_run(p, str(exp.get("date", "")), 9, st["date"])

    role = str(exp.get("role", "")).strip()
    location = str(exp.get("location", "")).strip()
    if role or location:
        p = doc.add_paragraph()
        set_spacing(p, before=0, after=4, line=1.0)
        if role:
            add_run(p, role, 9.5, st["accent"], True)
        if location:
            add_run(p, ("  ｜  " if role else "") + location, 9.0, st["role_detail"])

    for b in exp.get("bullets", []):
        bullet(doc, b, st, default_highlights, after=3.2)


def skills_block(doc: Document, skill: dict, st: dict) -> None:
    skill = normalize_item(skill)
    p = doc.add_paragraph()
    set_spacing(p, before=2, after=3, line=1.35)
    label = skill["label"].strip()
    if label:
        add_run(p, label + "：", 10.0, st["accent"], True)
    add_run(p, skill["text"], 10.0, st["text"])


def education_block(doc: Document, edu: dict, st: dict) -> None:
    p = doc.add_paragraph()
    set_spacing(p, before=1, after=0, line=1.05)
    add_right_tab(p, 18.0)
    add_run(p, str(edu.get("school", "")), 10.0, "172B3A", True)
    detail = str(edu.get("detail", "")).strip()
    if detail:
        add_run(p, "  ｜  " + detail, 9.5, st["edu_detail"])
    add_run(p, "\t", 9, st["date"])
    add_run(p, str(edu.get("date", "")), 9, st["date"])


def add_sample_notice(doc: Document, notice: str, st: dict) -> None:
    section = doc.sections[0]
    section.footer_distance = Cm(0.6)
    p = section.footer.paragraphs[0]
    p.alignment = 2  # right
    add_run(p, notice, 8, "8A98A6")


def build(data: dict, style_key: str, output: Path) -> None:
    data = validate_data(data)
    st = STYLES[style_key]
    variant = style_key.upper()
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(st["top_margin"])
    section.bottom_margin = Cm(1.35)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_ASCII
    normal.font.size = Pt(10)
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_EAST)

    if variant == "A":
        header_a(doc, data, st)
    else:
        header_b(doc, data, st)

    summary_box(doc, data, st, variant)

    default_highlights = data.get("highlights", [])
    if data.get("advantages"):
        section_header(doc, "核心优势", st, variant)
        for item in data["advantages"]:
            bullet(doc, item, st, default_highlights, after=3.0)

    if data.get("experience"):
        section_header(doc, "工作经历", st, variant)
        for exp in data["experience"]:
            experience_block(doc, exp, st, default_highlights)

    if data.get("skills"):
        section_header(doc, "专业技能", st, variant)
        for skill in data["skills"]:
            skills_block(doc, skill, st)

    if data.get("education"):
        section_header(doc, "教育背景", st, variant)
        for edu in data["education"]:
            education_block(doc, edu, st)

    notice = str(data.get("sample_notice", "")).strip()
    if notice:
        add_sample_notice(doc, notice, st)

    doc.core_properties.title = f"{data['personal']['name']} - {data['personal']['target_role']} - {st['name']}"
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))


def main() -> int:
    parser = argparse.ArgumentParser(description="Build one-page Chinese resume DOCX")
    parser.add_argument("--input", required=True, help="Path to resume_data.json")
    parser.add_argument("--output", required=True, help="Output .docx path")
    parser.add_argument("--style", required=True, choices=["A", "B", "a", "b"],
                        help="A=墨蓝稳投版, B=青灰轻设计版")
    args = parser.parse_args()
    data = json.loads(Path(args.input).read_text(encoding="utf-8-sig"))
    build(data, args.style.upper(), Path(args.output))
    print(f"built: {args.output} ({STYLES[args.style.upper()]['name']})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
