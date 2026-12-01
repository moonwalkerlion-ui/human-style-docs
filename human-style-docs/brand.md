# Brand profile

The default profile. On first use the skill runs a short setup (`references/brand-setup.md`) and saves your own profile; you can also edit this file directly. Leave a line as it is to keep the default.

## Identity
- Company name: not set
- Logo file: none. To use a logo, put the file in this folder and write its name here.
- Logo position: content pages (or: covers only, none)
- Field: not set. Write what you mostly do (finance, consulting, marketing, sales, product and engineering, HR, operations, research); the skill then suggests the document types of that field first and sets the tone.

## Type
- Body text: Arial, 10.5 pt in plans and overviews, 11 pt in reports
- Headings: Arial Black
- Serif for argument reports, findings and showcases: Georgia

## Color
- Text: #1A1A1A; secondary text and notes: #595959
- Preset: Bright business (or: Editorial, Warm modern, own brand colors)
- Palette, colors 1-6: #2563EB, #F0544F, #F5A524, #12A26E, #7C5CFC, #0EA5E9
- Main color: #2563EB
- Document colors: by family. Each family of documents takes one palette color: 1 money and investors, 2 marketing and sales, 3 offers and requests, 4 operations and people, 5 strategy and board, 6 product and research. Write "single" to give every document the main color.
- Charts: colorful (or: focused, greys with one highlight)

Every color has two shades, worked out by `scripts/doc_kit.py`: the bright shade for bars, fills and rules, and a darker shade for headings and numbers that reads at 4.5:1 on white. Yellows and other light colors never carry text: their text shade is the text color.

## House switches
- Dashes: hyphens only (default). Write "dashes allowed" here if your style guide uses them; the checker then runs with `--allow-dash`.
- Percent in running text: the word "percent" (default). Write "% in text" here to allow the sign; the checker then runs with `--allow-percent`.
- Financial model inputs: black like everything else (default). Write "blue inputs" here for the banking convention of blue input cells.
- Money: "$2.4 million" in text, "$2.4M" in tables and charts.
- Tone: plain and direct (or: formal, bank-style; warm, founder's voice; technical and terse)
- Default language: English.

## Brand elements
The defaults keep pages white and quiet. A brand that uses dark covers, grid tables or dark headers sets them here; documents and polished files then follow.
- Cover: white (or: dark with brand image)
- Cover image: none. A key visual without text, put in this folder; text goes on top of it and stays editable.
- Brand dark color: #1A1A1A
- Tables: open (or: grid)
- Table header: plain (or: grey, dark, tint)
- Heading rules: auto, by archetype (or: accent, dark, none)
- Model headers: grey (or: dark, accent)
- Model sheet tabs: plain (or: brand color)
- Model links to other sheets: keep (or: black, green)

## My document types
- none yet

Types the user defines (see `references/catalog.md`, "Types that are not in the catalog") are saved here, one line each: `- Name | archetype | family | reader and what they do | sections in order`.

## Another brand for one job
If the user gives a brand guide, a logo or a website for a job, take fonts and colors from it for that job only and keep every other rule of the skill. Take the main color from the logo's strongest color; body text stays near-black.
