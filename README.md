# marketing-calendar-builder

A [Claude Skill](https://docs.claude.com) that turns a business's own account/site details into a researched, ready-to-use 30-day content calendar — social media and blog, together — with no invented keywords, stats, or testimonials.

## What it does

Given a business's basic details (what it sells, who it targets, which platforms it uses), this skill:

1. Gathers the real inputs first — business details, target country, audience, cadence, brand voice, and any real data the user already has (a Search Console export, past post performance, a competitor list).
2. Researches that business's actual market — industry trends, competitor content, and the real questions/keywords its audience searches for.
3. Groups what it finds into keyword themes.
4. Builds a 30-day calendar — a **social media calendar** and a **blog calendar** — with, for every entry: date, platform, target country, best posting time, target keyword/topic, hook, description, and a concrete creative/content brief.
5. Assembles the result as a formatted Excel workbook (`marketing-calendar.xlsx`, two sheets) plus plain CSV/Markdown copies, and discloses which parts are grounded in the business's own data versus general research versus a recommended default.

## Why

Most "AI content calendar" output is either generic filler unrelated to the actual business, or a wall of text that's hard to actually use. This skill insists on real research per business and ships the result as an actual spreadsheet people can open, scan, and hand to a content team — not another block of prose.

## Install

**Claude Code**

```bash
git clone https://github.com/mobeenshahid-cloud/marketing-calendar-builder.git ~/.claude/skills/marketing-calendar-builder
```

Restart Claude Code. The skill loads when you ask for a content calendar.

**Claude apps**

Download this repository as a ZIP and upload the `marketing-calendar-builder` folder in Claude's Skills settings.

## Files

```
marketing-calendar-builder/
├── SKILL.md                    # The skill instructions
├── scripts/
│   └── build_calendar.py       # Builds and validates the .xlsx, CSV and Markdown files
├── README.md
└── LICENSE
```

## Using it

Ask Claude something like:

> "Build us a 30-day content calendar for [business] — we're on [platforms], targeting [country], and posting [cadence]."

Claude will ask for anything it's missing (business details, country, cadence) before researching and building the calendar.

## Requirements

- `openpyxl` (for the bundled `scripts/build_calendar.py`, which assembles and validates the final `.xlsx`/CSV/Markdown output — installed automatically in most Claude environments; `pip install openpyxl` otherwise)

## Output format

- `marketing-calendar.xlsx` — the main deliverable: a two-sheet workbook ("Social Calendar", "Blog Calendar") with a bold header row, readable column widths, wrapped text, and a frozen header row.
- `social-calendar.csv` / `blog-calendar.csv` — plain-text copies of the same data, useful for diffing in Git or piping into other tools.
- `calendar.md` — both tables as Markdown, for a quick read without opening a spreadsheet.

## License

MIT — see [LICENSE](LICENSE).
