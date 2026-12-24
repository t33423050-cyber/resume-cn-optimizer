#!/usr/bin/env python3
"""Preflight check for resume_data.json before DOCX generation."""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

DATE_RE = re.compile(r"^\d{4}\.\d{2}\s+–\s+\d{4}\.\d{2}$")
SAMPLE_HINT = ("示例", "虚拟", "样例")


def text_of(item) -> str:
    return item if isinstance(item, str) else str(item.get("text", ""))


def label_of(item) -> str:
    return "" if isinstance(item, str) else str(item.get("label", ""))


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True)
    parser.add_argument("--style", default="A", choices=["A", "B", "a", "b"])
    args = parser.parse_args()

    data = json.loads(Path(args.input).read_text(encoding="utf-8-sig"))
    errors: list[str] = []
    warnings: list[str] = []

    personal = data.get("personal") or {}
    for key in ("name", "target_role", "phone", "email"):
        if not str(personal.get(key, "")).strip():
            errors.append(f"personal.{key} 为空")
    if not str((data.get("summary") or {}).get("text", "")).strip():
        errors.append("summary.text 为空")

    exp = data.get("experience") or []
    edu = data.get("education") or []
    adv = data.get("advantages") or []
    skills = data.get("skills") or []
    if not exp and not edu:
        errors.append("experience 和 education 至少填一个")

    summary_text = str((data.get("summary") or {}).get("text", ""))
    if len(summary_text) > 130:
        warnings.append(f"摘要 {len(summary_text)} 字，建议控制在 130 字以内")
    if len(adv) < 2 or len(adv) > 3:
        warnings.append(f"核心优势 {len(adv)} 条，建议 2–3 条")
    if len(skills) < 2 or len(skills) > 4:
        warnings.append(f"专业技能 {len(skills)} 行，建议 2–4 行")
    if len(edu) < 1 or len(edu) > 2:
        warnings.append(f"教育背景 {len(edu)} 条，建议 1–2 条")

    total_chars = len(summary_text) + sum(len(text_of(x)) for x in adv) + sum(len(text_of(x)) for x in skills)
    for i, e in enumerate(exp, 1):
        bullets = e.get("bullets") or []
        if len(bullets) < 3 or len(bullets) > 5:
            warnings.append(f"第 {i} 段经历 {len(bullets)} 条，建议 3–5 条")
        date = str(e.get("date", "")).strip()
        if not DATE_RE.match(date):
            warnings.append(f"第 {i} 段经历日期格式建议为 YYYY.MM – YYYY.MM：{date!r}")
        labels = []
        for j, b in enumerate(bullets, 1):
            body = text_of(b).strip()
            label = label_of(b).strip()
            if not label:
                warnings.append(f"第 {i} 段第 {j} 条缺少前导词 label")
            if len(body) > 75:
                warnings.append(f"第 {i} 段第 {j} 条 {len(body)} 字，建议拆短到 75 字以内")
            if label:
                labels.append(label)
            total_chars += len(label) + len(body)
        if len(labels) != len(set(labels)):
            warnings.append(f"第 {i} 段存在重复前导词：{labels}")
        total_chars += len(str(e.get("company", ""))) + len(str(e.get("role", "")))

    for i, e in enumerate(edu, 1):
        date = str(e.get("date", "")).strip()
        if date and not DATE_RE.match(date):
            warnings.append(f"第 {i} 条教育日期格式建议为 YYYY.MM – YYYY.MM：{date!r}")
        total_chars += len(str(e.get("school", ""))) + len(str(e.get("detail", "")))

    if total_chars > 1150:
        warnings.append(f"正文约 {total_chars} 字，可能超过一页；生成后必须用 export_and_check.ps1 验证")

    # Sample compliance: virtual names/companies must carry sample notice.
    joined = json.dumps(data, ensure_ascii=False)
    notice = str(data.get("sample_notice", "")).strip()
    has_sample_hint = any(h in joined for h in SAMPLE_HINT)
    if has_sample_hint and not notice:
        errors.append("包含示例/虚拟信息但没有 sample_notice；公开宣传样张必须加‘虚拟样张’页脚")
    if notice and ("虚拟" not in notice and "样张" not in notice):
        warnings.append("sample_notice 建议包含“虚拟样张”字样")

    # Highlight existence
    highlights = list(data.get("highlights") or []) + list((data.get("summary") or {}).get("highlights") or [])
    for h in highlights:
        if h and h not in joined:
            warnings.append(f"highlight 未在正文出现：{h!r}")

    result = {"ok": not errors, "errors": errors, "warnings": warnings}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
