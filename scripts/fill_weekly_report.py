#!/usr/bin/env python3
"""Fill the bundled weekly report Word template from polished Markdown notes."""

from __future__ import annotations

import argparse
import datetime as dt
import re
from pathlib import Path

from docx import Document


SECTION_ALIASES = {
    "important_work": [
        "重要工作简介",
        "本周计划完成情况",
        "本周工作",
        "本周完成情况",
        "工作进展",
        "本周重点工作",
    ],
    "difficulties": [
        "困难与建议",
        "问题风险",
        "风险与问题",
        "困难",
        "建议",
        "阻塞",
    ],
    "next_week_plan": [
        "下周工作计划",
        "下周计划",
        "下周安排",
        "后续计划",
    ],
}


def default_template_path() -> Path:
    return Path(__file__).resolve().parents[1] / "assets" / "weekly-report-template.docx"


def read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8-sig").strip()


def normalize_heading(line: str) -> str | None:
    line = line.strip()
    line = re.sub(r"^#{1,6}\s*", "", line)
    line = re.sub(r"^[一二三四五六七八九十0-9]+[\.．、]\s*", "", line)
    line = line.strip(" ：:")
    for key, aliases in SECTION_ALIASES.items():
        if line in aliases:
            return key
    return None


def parse_sections(text: str) -> tuple[str | None, dict[str, str]]:
    title: str | None = None
    sections = {"important_work": "", "difficulties": "", "next_week_plan": ""}
    current: str | None = None
    fallback: list[str] = []

    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        stripped = line.strip()
        if not stripped:
            if current:
                sections[current] += "\n"
            elif fallback:
                fallback.append("")
            continue

        if title is None and stripped.startswith("# "):
            title = stripped[2:].strip()
            continue

        heading = normalize_heading(stripped)
        if heading:
            current = heading
            continue

        if current:
            sections[current] += line + "\n"
        else:
            fallback.append(line)

    if not any(value.strip() for value in sections.values()) and fallback:
        sections["important_work"] = "\n".join(fallback).strip()

    return title, {key: tidy_body(value) for key, value in sections.items()}


def tidy_body(value: str) -> str:
    lines = [line.rstrip() for line in value.strip().splitlines()]
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines).strip()


def set_cell_text(cell, text: str) -> None:
    cell.text = text.strip() if text and text.strip() else "无"


def fill_report(template: Path, output: Path, source_text: str, title: str | None) -> None:
    parsed_title, sections = parse_sections(source_text)
    title = title or parsed_title or f" {dt.date.today().isoformat()}"

    document = Document(str(template))
    if not document.tables:
        raise ValueError("Template does not contain a table to fill.")

    table = document.tables[0]
    if len(table.rows) < 5 or len(table.columns) < 2:
        raise ValueError("Template table shape is not recognized.")

    weekly_and_difficulty = (
        "一．本周计划完成情况\n"
        f"{sections['important_work'] or '无'}\n\n"
        "二．困难与建议\n"
        f"{sections['difficulties'] or '无'}"
    )

    set_cell_text(table.cell(0, 1), title)
    set_cell_text(table.cell(1, 0), weekly_and_difficulty)
    # The template uses label rows followed by full-width blank rows for details.
    set_cell_text(table.cell(3, 0), sections["important_work"])
    set_cell_text(table.cell(5, 0), sections["next_week_plan"])

    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output))


def main() -> None:
    parser = argparse.ArgumentParser(description="Fill a weekly report DOCX template.")
    parser.add_argument("--input", required=True, type=Path, help="UTF-8 Markdown/text input.")
    parser.add_argument("--output", type=Path, help="Output DOCX path.")
    parser.add_argument("--template", type=Path, default=default_template_path(), help="Template DOCX path.")
    parser.add_argument("--title", help="Optional report title or week label.")
    parser.add_argument("--keep-input", action="store_true", help="Keep the input Markdown/text file after saving.")
    args = parser.parse_args()

    output = args.output
    if output is None:
        output = Path(r"C:\Users\ROGGOR\Desktop\0001\001\周报") / f"周报_{dt.date.today().isoformat()}.docx"

    fill_report(args.template, output, read_text(args.input), args.title)
    if not args.keep_input:
        args.input.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
