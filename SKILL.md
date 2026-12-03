---
name: "marketing-calendar-builder"
description: "Builds a 30-day social media + blog content calendar from a business's own account/site details — market research, keyword discovery, and a day-by-day plan with country, timing, keywords, hook, description and creative ideas."
---

# Marketing Calendar Builder

Turns a business's own details into a ready-to-use 30-day content calendar covering both social media and blog posting — researched, not guessed.

## What this skill does

1. Takes the business's own account/site details as input (shared directly by the user, or read from attached files/notes).
2. Researches that business's market: industry, audience, competitors, and what's currently working in that space.
3. Finds real target queries/keywords the content should be built around.
4. Produces a 30-day calendar — one plan for social media, one for blog posts — with every field a content team needs to execute without further research.

## Step 1 — Gather the real inputs first

Never invent any of the following. If the user hasn't supplied them, ask before building the calendar:

- Business name, website URL, and the social platforms to plan for (e.g. Instagram, LinkedIn, Facebook, X, TikTok)
- What the business sells or does, in its own words
- Target country or countries (content, timing and even tone can differ a lot by market)
- Target audience (who actually buys or reads — role, demographic, or niche)
- Brand voice/tone if the user has one (formal, casual, technical, playful)
- Posting cadence they want (e.g. 1 social post/day + 2 blog posts/week) — if not given, propose a sensible default and say so
- Anything they already have: existing keyword lists, a Search Console/analytics export, a list of competitors, past high-performing posts

If account details are uploaded as files (a GSC export, a social insights export, a CSV of past posts), read them directly — this is real signal and should drive the calendar, not just flavor it.

## Step 2 — Market research

Research the business's actual market before planning anything:

- The industry's current trends and seasonal angles for the next 30 days specifically (an upcoming holiday, a seasonal buying pattern, an industry event)
- What competitors or category leaders are currently posting about and ranking for
- The audience's real pain points and the questions they're actually asking (forums, review sites, "people also ask"-style questions, the business's own past comments/DMs if shared)

State findings plainly and note what's verified vs. general industry knowledge. Never present an invented statistic, trend, or "competitors are doing X" claim as fact without a real source.

## Step 3 — Keyword and query discovery

- If the user shared real search/analytics data, mine it first: queries with real impressions/positions are the strongest foundation for the calendar's topics.
- Otherwise, use web research to find the actual phrases and questions the target audience searches for in the target country/language — not guessed keywords.
- Group discovered keywords/queries into 4–8 themes. Each theme becomes the backbone for several calendar entries (a theme is rarely just one post).

## Step 4 — Build the 30-day calendar

Produce two linked calendars for the 30-day period: a **social media calendar** (one row per scheduled post) and a **blog calendar** (one row per scheduled post, at the cadence agreed in Step 1).

Each row carries exactly these fields — never leave one blank; write "needs input" rather than inventing a value:

| Field | What goes here |
|---|---|
| Date / Day # | Day 1–30, or a calendar date if the user gave a start date |
| Platform | Which social channel, or "Blog" |
| Target country | Which market this post/entry targets |
| Best posting time | A sensible time for that platform + country, based on general platform best-practice — labeled as a recommendation, not a measured optimum, unless the user's own analytics say otherwise |
| Target keyword / topic | The specific keyword or query this entry is built around, from Step 3 |
| Hook | The opening line, headline, or hook the post/caption leads with |
| Description | A short caption (social) or meta-style summary (blog) of what the post says |
| Creative / content idea | What the image, short video, carousel, or blog outline should actually show or cover — concrete enough to brief a designer or writer from |

Spread the discovered keyword themes across the 30 days so the calendar doesn't repeat the same topic back-to-back, and sequence blog posts to build on each other where a theme supports it (e.g. a broad post early, a narrower follow-up later in the month).

## Step 5 — Assemble the output files

The calendar's main deliverable is a formatted **.xlsx workbook** — people who run this skill need to actually open and read a 30+ row calendar, and a bare CSV or a wall of markdown tables is not readable at that size. The script also writes plain CSV copies alongside it (useful for diffing in Git or piping elsewhere), but the `.xlsx` is what to hand back to the user as the deliverable.

1. Write the decided rows as two plain JSON files (a list of row objects), one for the social calendar and one for the blog calendar. Each row object uses exactly these keys: `day`, `platform`, `target_country`, `posting_time`, `keyword`, `hook`, `description`, `creative_idea`.
2. Run the bundled script to assemble and validate the final files:
   ```
   python scripts/build_calendar.py social_rows.json blog_rows.json --out-dir <output-dir>
   ```
   This writes `marketing-calendar.xlsx` (one workbook, two sheets — "Social Calendar" and "Blog Calendar" — bold header row, readable column widths, wrapped text), plus `social-calendar.csv`, `blog-calendar.csv`, and `calendar.md` as plain-text copies, to `<output-dir>`. It fails loudly (naming the exact row and missing field) if any row is incomplete — don't hand-build the final tables yourself; let the script catch what a manual pass could silently miss.
3. Hand the `.xlsx` file back to the user as the deliverable. If the current session offers an even nicer native output (a Doc/Sheet artifact type, a connected Google Sheet, or similar) and the user would prefer that, it's fine to *also* deliver the calendar that way — but still run the script first so the `.xlsx`/CSVs exist as the dependable, portable copy underneath.

Then, alongside the files:

- Call out explicitly: which entries are grounded in the user's own data (real queries, real analytics) versus general market research versus a recommended default (like posting times with no analytics to confirm them).
- Invite the user to confirm business specifics (country, cadence, tone) before treating the calendar as final, especially on a first run.

## Guardrails

- Never invent search volumes, follower counts, engagement rates, competitor names/content, client names, or testimonials. If a number isn't from a source the user provided or a page actually looked up, don't put a number there.
- Never assume the target country or audience — get it from the user or the shared account details.
- Keep this skill's instructions business-agnostic: it should work for any business's account details handed to it, not just one company's.