---
name: weekly-report-docx
description: Create polished Chinese weekly report DOCX files from rough weekly work notes using the user's fixed Word template. Use when the user asks to write, polish, format, or generate a weekly report, work summary, weekly status update, 工作汇报, 周报, 本周工作, 下周计划, or a DOCX based on the saved report template.
---

# Weekly Report DOCX

## Workflow

1. Collect the user's rough notes for the current week if they are not already provided.
2. Preserve factual accuracy. Do not invent dates, metrics, people, projects, blockers, or results.
3. Polish the notes into concise Chinese workplace writing. Read `references/style-guide.md` before final wording.
4. Organize the result into these sections:
   - `important_work`: important completed work and progress this week
   - `difficulties`: difficulties, risks, and suggestions; use `无` only if the user clearly has none or does not mention any
   - `next_week_plan`: next week's planned work
5. Save the polished content as a UTF-8 Markdown/text file, then call `scripts/fill_weekly_report.py`.
6. Save generated reports under `C:\Users\ROGGOR\Desktop\0001\001\周报` unless the user specifies another location.
7. Name the final DOCX clearly, usually `周报_YYYY-MM-DD.docx` or a user-specified name.
8. Treat the Markdown/text file as a temporary intermediate file. The script deletes it after the DOCX is generated unless `--keep-input` is passed.
9. Briefly tell the user where the DOCX was created and mention any assumptions made.

## Template

Use `assets/weekly-report-template.docx` as the source template. Do not modify the bundled template in place.

The current template is a Word table with these intended fill areas:

- table row 0, column 1: report title or week label
- table row 1, column 0: weekly completion and difficulties/suggestions
- table row 3, column 0: important work summary
- table row 5, column 0: next week work plan

If the template changes, inspect it with `python-docx` before filling.

## Input Format For The Script

Prefer this Markdown structure:

```markdown
# 工作简报 - 2026-05-17

## 重要工作简介
- ...

## 困难与建议
- ...

## 下周工作计划
- ...
```

The script also accepts aliases such as `本周计划完成情况`, `本周工作`, `问题风险`, and `下周计划`.

## Script

Run:

```bash
python scripts/fill_weekly_report.py --input polished_weekly_report.md
```

By default, the script writes to `C:\Users\ROGGOR\Desktop\0001\001\周报\周报_YYYY-MM-DD.docx` and deletes the input Markdown after a successful save. Optionally pass `--output`, `--title`, `--template`, or `--keep-input`.

The script expects `python-docx`. If unavailable in the active Python, use the Codex bundled Python runtime when available.
