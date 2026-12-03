#!/usr/bin/env python3
"""
Assembles the final 30-day marketing calendar files from structured row data.

Why this exists: the skill's job is to research and *decide* the content
(keywords, hooks, creative ideas) — not to hand-format tables. This script
takes that decided content as plain JSON and guarantees the output is
structurally complete and consistently formatted, so a required field never
silently goes missing or gets mis-aligned in a hand-built table.

Usage:
    python build_calendar.py social_rows.json blog_rows.json --out-dir ./out

Each input JSON file is a list of row objects. Every row MUST have all of
these keys (use the string "needs input" for a value that is a genuine open
question for the user — never omit the key, and never invent a value):

    day            - integer 1-30, or a "YYYY-MM-DD" date string
    platform       - e.g. "Instagram", "LinkedIn", "Blog"
    target_country - e.g. "United States", "United Kingdom"
    posting_time   - e.g. "Tue 9:00 AM local time (recommended default)"
    keyword        - the target keyword/topic this entry is built around
    hook           - the opening line / headline / hook
    description    - caption (social) or meta-style summary (blog)
    creative_idea  - concrete creative/content brief

Outputs, written to --out-dir:
    marketing-calendar.xlsx   (the main deliverable — two formatted sheets,
                               opens cleanly in Excel/Google Sheets/LibreOffice)
    social-calendar.csv       (plain-text copy — portable, diffs cleanly in Git)
    blog-calendar.csv
    calendar.md               (both tables, human-readable, for quick review)

Exits non-zero with a clear message if a row is missing a required field —
better to fail loudly here than publish a calendar with a silently blank
column.
"""
import argparse
import csv
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

REQUIRED_FIELDS = [
    "day",
    "platform",
    "target_country",
    "posting_time",
    "keyword",
    "hook",
    "description",
    "creative_idea",
]

COLUMN_LABELS = {
    "day": "Date / Day #",
    "platform": "Platform",
    "target_country": "Target country",
    "posting_time": "Best posting time",
    "keyword": "Target keyword / topic",
    "hook": "Hook",
    "description": "Description",
    "creative_idea": "Creative / content idea",
}


def load_rows(path: Path, label: str):
    if not path.exists():
        print(f"error: {label} file not found: {path}", file=sys.stderr)
        sys.exit(1)
    with open(path, "r", encoding="utf-8") as f:
        try:
            rows = json.load(f)
        except json.JSONDecodeError as e:
            print(f"error: {label} is not valid JSON: {e}", file=sys.stderr)
            sys.exit(1)
    if not isinstance(rows, list) or not rows:
        print(f"error: {label} must be a non-empty JSON list of row objects", file=sys.stderr)
        sys.exit(1)
    for i, row in enumerate(rows):
        missing = [k for k in REQUIRED_FIELDS if k not in row or row[k] in (None, "")]
        if missing:
            print(
                f"error: {label} row {i + 1} is missing required field(s): {', '.join(missing)}\n"
                f"  Every row needs all of: {', '.join(REQUIRED_FIELDS)}.\n"
                f"  Use the literal string \"needs input\" for a genuine open question — never omit the key.",
                file=sys.stderr,
            )
            sys.exit(1)
    return rows


def write_csv(rows, out_path: Path):
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=REQUIRED_FIELDS)
        writer.writerow({k: COLUMN_LABELS[k] for k in REQUIRED_FIELDS})
        for row in rows:
            writer.writerow({k: row[k] for k in REQUIRED_FIELDS})


def write_xlsx(social_rows, blog_rows, out_path: Path):
    """Writes one workbook with a Social Calendar sheet and a Blog Calendar
    sheet — plain data only (no formulas), so no recalculation step is
    needed. Formatting: bold header row, Arial throughout, sensible column
    widths, wrapped text, and a frozen header row so long calendars stay
    readable while scrolling."""
    wb = Workbook()
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    body_font = Font(name="Arial", size=10)
    wrap = Alignment(vertical="top", wrap_text=True)

    # Column widths tuned per field — short fields stay narrow, long ones
    # (hook/description/creative_idea) get room to actually read.
    col_widths = {
        "day": 12,
        "platform": 12,
        "target_country": 16,
        "posting_time": 26,
        "keyword": 24,
        "hook": 30,
        "description": 36,
        "creative_idea": 40,
    }

    def write_sheet(ws, rows, title):
        ws.title = title
        header = [COLUMN_LABELS[k] for k in REQUIRED_FIELDS]
        ws.append(header)
        for col_idx, key in enumerate(REQUIRED_FIELDS, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(key, 20)
        for row in rows:
            ws.append([row[k] for k in REQUIRED_FIELDS])
        for r in range(2, ws.max_row + 1):
            for c in range(1, len(REQUIRED_FIELDS) + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = body_font
                cell.alignment = wrap
        ws.freeze_panes = "A2"

    ws1 = wb.active
    write_sheet(ws1, social_rows, "Social Calendar")
    ws2 = wb.create_sheet()
    write_sheet(ws2, blog_rows, "Blog Calendar")

    wb.save(out_path)


def write_markdown_table(rows, title):
    lines = [f"## {title}", ""]
    header = [COLUMN_LABELS[k] for k in REQUIRED_FIELDS]
    lines.append("| " + " | ".join(header) + " |")
    lines.append("|" + "|".join(["---"] * len(header)) + "|")
    for row in rows:
        cells = [str(row[k]).replace("\n", " ").replace("|", "/") for k in REQUIRED_FIELDS]
        lines.append("| " + " | ".join(cells) + " |")
    lines.append("")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("social_json", type=Path, help="Path to social calendar rows (JSON list)")
    parser.add_argument("blog_json", type=Path, help="Path to blog calendar rows (JSON list)")
    parser.add_argument("--out-dir", type=Path, default=Path("."), help="Directory to write output files into")
    args = parser.parse_args()

    args.out_dir.mkdir(parents=True, exist_ok=True)

    social_rows = load_rows(args.social_json, "social calendar")
    blog_rows = load_rows(args.blog_json, "blog calendar")

    write_xlsx(social_rows, blog_rows, args.out_dir / "marketing-calendar.xlsx")
    write_csv(social_rows, args.out_dir / "social-calendar.csv")
    write_csv(blog_rows, args.out_dir / "blog-calendar.csv")

    md = "# 30-Day Marketing Calendar\n\n"
    md += write_markdown_table(social_rows, "Social media calendar")
    md += "\n"
    md += write_markdown_table(blog_rows, "Blog calendar")
    (args.out_dir / "calendar.md").write_text(md, encoding="utf-8")

    print(f"Wrote {len(social_rows)} social rows and {len(blog_rows)} blog rows to {args.out_dir}/")
    print("  - marketing-calendar.xlsx  (main deliverable)")
    print("  - social-calendar.csv")
    print("  - blog-calendar.csv")
    print("  - calendar.md")


if __name__ == "__main__":
    main()
