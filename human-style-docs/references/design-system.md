# Design system

How top strategy firms, Big 4 deal advisory teams and sell-side research desks build their documents, turned into rules you apply with the user's brand. Take the structure and discipline, never a firm's logo, colors, fonts or wording. `scripts/doc_kit.py` implements these rules for Word files; use it unless the environment offers something better.

## Page
- A4 by default; US Letter when the reader is in the U.S.
- Margins: 18-22 mm left and right for dense documents (narrative, brief, overview, note, offer, meeting, decision, working); 22-25 mm for argument, formal, findings and showcase reports. `doc_kit` sets them per archetype.
- One text column, except the brief archetype (main column about 64-68 percent, a facts column about a third).
- Header and footer carry orientation, not decoration: document name, chapter, page number. Nothing else.

## Type scale
Sizes in points. The body font comes from `brand.md` (Arial by default). The serif sets titles and headings in three archetypes: argument, findings and showcase.

| Role | Size | Style |
|---|---|---|
| Cover title | 36-48 | Bold; serif in argument, findings and showcase |
| Title on page 1 (no cover) | 22 | Heading font |
| Chapter or H1 | 15 | Bold |
| H2 | 11.5 | Bold |
| H3 or run-in label | 10 | Bold |
| Body | 10 in dense documents, 10.5 in reports | Regular, line spacing about 1.25 |
| Exhibit label ("Exhibit 4") | 8 | Bold, text shade of the document color |
| Exhibit title | 11 | Bold |
| Exhibit subtitle | 8.5 | Regular, secondary color |
| Table text | 8.5-9 | Regular |
| Source and notes | 7.5 | Regular, secondary color |
| Big number in a stat block | 24-28 | Bold, document color |

Spacing: 6 pt after a body paragraph, 14 pt before and 4 pt after an H1. Headings always keep with the next paragraph. No paragraph indents.

## Color
- Near-black text and greys carry the reading; color marks things. Each document has one color, taken from the brand palette by its family (see `references/catalog.md`): 1 money and investors, 2 marketing and sales, 3 offers and requests, 4 operations and people, 5 strategy and board, 6 product and research. In a package every document gets its own color.
- Every color has two shades (`DocColor` in `doc_kit`):
  - bright: bars, fills, rules, the highlighted table column header, squares and stripes;
  - ink: headings in color, exhibit labels, big numbers in text, run-in labels. Ink reads at 4.5:1 on white or better.
  - Yellows and other light colors never carry text. Their ink is the text color, and they appear only as bars, rules and fills.
- Where color goes: the number before a chapter title, a short bar or rule under the title, section squares, exhibit labels, big numbers, the highlight box (tint with a bright bar), the recommended column, chart marks. Where it does not: body text, table body, footnotes.
- No large filled blocks and no dark bands by default. Covers are typographic: white page, large title, one thick rule or bar in the bright shade. A brand whose own materials use a dark cover, grid tables or dark headers sets them in its profile ("Brand elements"), and then they are right for that brand.
- No traffic-light red and green. Status is written in words (on track, behind, ahead).

## Numbers in tables
- Units go in the header or the subtitle ("$ thousands", "FY ending 31 December"), never repeated in every cell.
- Period labels: FY24A for actual, FY26F for forecast, FY25B for budget. Forecast columns sit on a light grey fill, with a "Forecast" label spanning them. This is the one place a vertical hairline is allowed: between the last actual and the first forecast column.
- Right-align numbers, with the same decimals in a column. Percentages one decimal, multiples one decimal with "x".
- Negatives in parentheses, zero as a dash, "n.m." (not meaningful) for a growth rate off a negative or tiny base.
- Totals bold with a thin rule above. Header row bold with a 1 pt dark rule below. Light grey hairlines between rows, or none for short tables. No vertical lines otherwise, no zebra stripes.
- First column left-aligned and bold for line items that matter; sub-items indented.

## Exhibits
Every chart and every table that carries an argument is an exhibit. Anatomy, top to bottom:
1. Label: "Exhibit 4" in most documents, "Table 4" or "Figure 2" in formal reports. Small, bold, in the ink shade of the document color.
2. Title: the conclusion as a full sentence ("Clinics that use reminders cancel 40 percent less often"). If the title still works with the data covered, it is a good title.
3. Subtitle: what is shown, unit, period, scenario ("Cancellation rate by clinic group, percent, 2025").
4. The chart or table, full column width.
5. "Source: ..." line, then "Notes:" numbered from 1 for each exhibit if needed.

Number exhibits in order of appearance and refer to them in the text ("Exhibit 4 shows...").

## Charts
- Choose the chart from the question:
  - trend over time: line, or columns for few periods;
  - comparison at one point in time: horizontal bars, sorted;
  - part of a whole: a stacked bar (a pie only for two or three parts);
  - bridge from one value to another: waterfall;
  - plan against actual, this year against last: grouped columns;
  - answers on a scale or a mix by group: stacked horizontal bars;
  - workstreams over time: Gantt;
  - range of values (valuation methods, scenarios): floating range bars, the "football field";
  - relationship: scatter.
- If one page needs two chart jobs, make two exhibits.
- Bars and columns start at zero. Charts meant to be compared share one scale.
- Label data directly on bars and at the ends of lines; drop the legend when labels fit. Round sensibly; two decimals are almost never needed.
- No chart title inside the image, no border, no 3D, no gradients, no shadows. Gridlines off or very light; an axis line only at the baseline.
- Two chart modes, set in the brand profile:
  - colorful (default): one series in the document color; next to a highlighted bar the other bars take the soft shade; several series take the palette in order, starting with the document color; answers on a scale take shades of the document color from dark to light.
  - focused: greys for context and the document color for the subject only, the strict consulting style.
  The same thing keeps the same color across the whole document. At most one short callout (an arrow or bracket with a few words) per chart.
- Forecast periods in a lighter shade behind a dotted divider, labelled "Forecast".
- Timelines and roadmaps as a Gantt chart: one bar per workstream, colored by group, a dotted line for today.
- Chart text in the body font, 8 pt, axis labels in the secondary color.
- Full column width with a height of about 55-60 percent of the width, or two half-width charts side by side when they share a scale.

## Tables or charts
Use a table when the reader needs exact values or will look items up. Use a chart when the shape is the message: a trend, a ranking, a gap. Never show the same numbers as both on one page.

## Blocks
- **Stat block**: three or four big numbers in a row in the document color, each with a short bold label and a one-line grey note, separated by thin vertical rules.
- **Key findings table** (formal reports): Finding | Impact (with a number) | What it means for the decision.
- **Highlight box**: tint fill with a bright bar on the left. At most one per page, for the single point the reader must not miss.
- **Callout**: a note in the document color or a warning in the palette's warm color, with a small uppercase run-in label ("Important"). For working documents and procedures.
- **Facts column** (brief archetype): label-value rows on the tint of the document color.
- **Header grid** (working archetype): owner, status, version, updated, reviewers in one row under a bright rule; the status sits on the tint.
- **Steps**: big step numbers in the document color, a bold step title, one or two sentences, bullets for details.
- **Checklist**: empty squares for open items, filled for done.
- **Code box**: commands in a monospace font on a light grey fill, exactly as typed.

## Page furniture
- Contents with page numbers for anything over about six pages. Chapters numbered 01, 02 in narrative and argument documents; 1, 1.1, 1.1.1 in formal reports and working documents.
- Running footer in chaptered documents: "Company | Document | 02 Market" on the left, page number on the right.
- Defined terms in parentheses at first use ("Dentaflow sp. z o.o. (the Company)"); a glossary appendix when there are more than about ten.
- Notes and sources at the end, numbered in order of first appearance, with full URLs.
- Appendices numbered "Appendix 1 - Comparable companies".
