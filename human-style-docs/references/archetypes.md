# Archetypes

An archetype is how the pages are built: the first page, the headings, the section markers and how numbers are shown. Twelve archetypes cover every document type in `references/catalog.md`. The type decides the content; the archetype decides the page; the family decides the color. Every archetype follows `references/design-system.md` and the brand profile in `brand.md`. Slide decks are not covered by this skill.

In `scripts/doc_kit.py`: `Doc(brand, look="<archetype>", color="<family>")`. Older look names still work (plan, strategy, advisory, research, teaser, case, memo, update, proposal, im, insight, board, business).

## Archetype matrix
Every archetype differs from every other on at least three of the four points. Use the matrix to check a package and to place a new document type.

| Archetype | First page | Headings | Section marker | Numbers shown as |
|---|---|---|---|---|
| Narrative | Title, lead, stat block, contents | Colored number + title over a bright rule | Chapters 01, 02 | Stat blocks, A/F tables, column charts |
| Argument | Serif cover with the answer and a short bar | Serif titles | Chapter page with a big number | Numbered exhibits, one per point |
| Formal | Plain cover with a thick rule | 1, 1.1, 1.1.1 | Decimal numbers | Tables N with notes, Low/High ranges, football field |
| Brief | Two columns with a tinted facts column | Small uppercase labels | Labels | Facts column, stacked big numbers, one small table |
| Overview | Title over a short bar, KPI grid | Square + rule labels | Square labels | KPI grid, highlighted column, Gantt or grouped columns |
| Note | Header block or a label, title, lead | Colored H2 or numbered paragraphs | Run-in bold labels | Metric lines, one small table |
| Offer | The offer as the title, price box | Short sentence titles | Square labels | Price box, included and not included |
| Showcase | Typographic cover: name, rule, key facts | Serif titles beside a big soft number | Section opener on a new page | Highlights with big numbers, company at a glance |
| Findings | One huge statistic carries the cover | Serif titles | Chapter opener with a statistic | Findings grid, sorted bars, stacked scale bars |
| Meeting | Agenda table | Tinted item bands | Item 1, 2 with For decision or For information | KPI table against plan, actions log |
| Decision | Decision grid on the tint, bright rule on top | Plain bold, colored H2 | None | Options table with the recommended column highlighted |
| Working | Label, title, header grid | Numbered H1 over a bright rule | 1, 2, 3 | Requirement tables, steps, checklists, callouts, code boxes |

## Packages: every document looks different
When the user asks for several documents about one project, deal or event, they must not look like copies of each other.
1. Give each document its catalog archetype. Where two documents share an archetype, use different variants (below) and change at least two visual points: title font, section marker, where the facts sit, how numbers are shown.
2. Give each document its own color: `package_colors(brand, [families in order])` moves a document whose family color is taken to the next free palette color.
3. Writing devices differ too: the plan reads as a narrative with key takeaways, the argument report reasons through exhibits, the formal report states its opinion first and proves it section by section, the brief puts the call and the numbers on page 1, the overview works through KPIs, the note opens with the point, the offer opens with the price, the working document opens with who owns it and what state it is in.
4. Before delivery, put the first pages side by side with `contact_sheet()`. If any two look alike at a glance, change one.

Documents in a package share the brand profile and the facts, nothing more.

## Narrative
For plans of any kind: business, marketing, content, annual, go-to-market, market entry.
- No cover. Page 1: title in the heading font at 22 pt, a short bar in the bright shade, a two or three sentence lead, a stat block with three or four headline numbers, then Contents.
- Chapters numbered 01, 02. Each H1 shows its number in the document color before the title, with a bright rule underneath.
- "Key takeaways" right after Contents.
- Running footer: "Company | Business plan | 02 Market" left, page number right.
- Numbers as stat blocks, tables with A and F columns, and column charts under exhibit titles.

## Argument
Reports that argue to one answer: strategy, market study, analytical report, white paper.
- Cover: company name small at top left, a short thick bar, a serif title at 36-40 pt over two or three lines, then the answer in one serif sentence. Date and "Prepared for" at the foot. No images.
- Page 2, "Summary": the governing thought in one bold sentence, then three or four arguments, each with two or three bullets of evidence (answer first, then reasons, then proof).
- Contents on its own page past about six pages. Each chapter opens on a new page with a big chapter number, the title and a one-sentence conclusion.
- Every number lives in an exhibit: label, full-sentence title, subtitle, chart or table, source.
- Ends with "Recommendations and next steps": action, owner, date.
- Wide margins, serif titles, sans body, plenty of white space.

## Formal
Opinions and rules: valuation, due diligence, audit or independent review, policy, tender response, architecture overview.
- Cover: report title, company name, "Prepared for" line, date and a thick rule in the bright shade. No images.
- Decimal structure, conclusion first:
  1. Introduction: what was asked, by whom, and which decision the report supports.
  2. Summary of findings (or of valuation): the conclusion in the first paragraph; values as a Low and High range; a key findings table.
  3. Basis of preparation: the information used, the work done and what was not done, stated as facts.
  4 onward: one section per analysis. Appendices: glossary, comparables, discount rate, detailed tables.
- Headings 1, 1.1, 1.1.1; body as prose; defined terms in parentheses at first use.
- Tables titled "Table N: the finding", then "Source:" and numbered "Notes:".
- Valuation: methods table (Low, High, Midpoint) and a football field, each method in its own palette color, the selected range on the tint.
- Due diligence: EBITDA bridge (table and waterfall), net debt and debt-like items, normalised working capital, key findings with impact and recommendation.
- Policy variant: Purpose, Who it applies to, The rules (numbered), Exceptions and who approves them, Owner and review date.
- A legal notice from the user or counsel goes once, unchanged, at the back.

## Brief
One or two pages in two columns, with a tinted facts column. Three variants:
- **Research note**: main column (about 68 percent) with the company and a one-line descriptor, the call as the headline in the document color, then three to five paragraphs with bold lead-ins. Facts column on the right: valuation, key data, round, author and date. A full-width summary financial table at the foot of page 1. Dense: body 9.5 pt.
- **Teaser and other anonymous or outward one-pagers**: a masthead (small colored label, big title, one line of description, a thick bright rule), then a main column with small uppercase labels (The business, Why it wins, Growth plan, The opportunity) and a side column of four or five big numbers in the document color. A small financial table and a next-steps line at the foot. Nothing that identifies a company that must stay anonymous.
- **Profile** (case study, job description, competitor profile, account brief, campaign brief): the headline states the result or the role; a row of three result numbers or a masthead; the facts column on the left (case study) or right (job description) with label-value rows; the main column with small uppercase labels. One quote only if supplied and approved.

## Overview
One-pagers and status reports: company overview, sales one-pager, project status, monthly report, roadmap.
- No cover, usually no Contents. Title in the heading font, a short bright bar, one or two lead sentences.
- Section labels: a small square in the bright shade, the label, a bright rule underneath.
- KPI grid: three or four big figures in the document color with a label and a small grey note.
- Comparison tables highlight one column: bright header cell, tint column.
- Status reports: a Gantt of workstreams with a line for today, a workstream table (owner, due date, status in words, note), and one warning callout for the main risk.

## Note
Short texts to one reader or a list: memo, decision memo, investor update, release notes, press release, announcement, letter.
- **Memo**: To, From, Date, Subject at the top over a bright rule. The first paragraph is the decision and the number it rests on. Numbered paragraphs with bold run-in labels. At most one small table. Ends with "Next steps": who does what by when.
- **Update** (investor, team, client, release notes): title with the period, a line on who it is for, then a metric table with the change since last time, and sections in a fixed order. Investor update: Numbers, What went well, What did not, What we need, Next month; "What did not" is never empty. Release notes: New, Improved, Fixed, each item one or two plain sentences of what changed for the user.
- **Release** (press release): a small colored label with the release date, the news as the title with a number, a lead, a dateline run-in ("Warsaw, 3 February 2027."), the facts, one quote only if supplied, then "About the company" and "Media contact" in grey.
- H2 headings in the document color. No cover, no Contents.

## Offer
Anything that asks the reader to say yes on stated terms: proposal, statement of work, partnership or sponsorship offer, offer letter, grant application.
- No cover. The title is the offer in one sentence: what, for whom, by when, at what price.
- Page 1 answers three questions before anything else: what the reader gets, what it costs, when it starts. The price sits in the highlight box and says whether tax is included; it is never "on request".
- Then: the reader's problem in their numbers if known; how it works in three to five numbered steps; results at similar clients; what is and is not included; terms and how long the offer stands; the next step with a date.
- "Who we are" comes last, in three or four lines with numbers.
- Offer letter variant: sender line, addressee and date, the offer as the title, a short personal paragraph, pay and start in the highlight box, a table of terms, reply-by date, signature.

## Showcase
Long documents that present a company to outsiders: information memorandum, annual report, media kit, product brochure.
- Cover: the document kind as a small colored label, the name at 44-48 pt in the serif, a line of description, a thick bright rule, up to four key facts in the document color, the date and contact lines at the foot and a confidentiality label if needed. White page, no filled block.
- Page 2, "Key highlights": five to seven rows, each a big number in the document color with a bold claim and one or two sentences of support.
- "At a glance": key-value grid and a summary financial table with A and F columns.
- Each section opens on a new page with a large soft number beside a serif title, a lead sentence and a bright rule.
- Information memorandum sections: Executive summary, Investment highlights, Market, Business, Management, Historical financials, Business plan, Transaction (process, timetable, contacts), Appendices. Running header "Project | Information memorandum" and "Strictly private and confidential".

## Findings
Reports built on data the author collected: survey report, insight or thought-leadership report, UX research, employee survey, campaign results with research.
- Cover carried by one statistic at about 96 pt in the document color, its sentence under it, then a serif title, a subtitle with the base and the date.
- "Key findings": four to six findings as big numbers with one sentence each.
- Chapters open on a new page with a small number, a big serif title and the chapter's headline statistic. Running footer "Report | 02 Chapter".
- Charts: sorted horizontal bars of answers in percent of respondents with the base in the subtitle; stacked bars in shades of the document color for answers on a scale.
- Quotes from interviews with name and role only when supplied and approved.
- Ends with "Methodology": who, how many, when, how weighted.

## Meeting
Packs read before a meeting: board pack, steering committee pack, quarterly business review, all-hands pre-read.
- Page 1: meeting name, date and place, then the agenda table: item, title, presenter, minutes, For decision or For information.
- Each item opens with a tinted item band with a bright bar: "Item 3 | Czech market entry | For decision".
- A decision item starts with a highlight box: "The board is asked to approve...", then the paper in memo style.
- KPI table against plan: metric, plan, actual, variance, status in words. A grouped column chart of plan and actual where a trend matters.
- Ends with the actions log: action, owner, due date, status.

## Decision
Documents that ask for money, people or a choice inside the organisation: business case, budget or headcount request, vendor selection, build or buy, options paper, promotion case.
- Page 1 opens with a small label for the kind of request, a title that states the request, and the decision grid: Decision requested, Investment or cost, Return or payback, Recommended option or start date. Tint fill, bright rule on top.
- Then: the problem and the cost of doing nothing; options, always including "do nothing"; the options table with cost, benefit, return and main risk, the recommended column highlighted; the analysis; risks and how each is handled; the plan; the recommendation.
- Plain bold headings, H2 in the document color, no cover, no section numbers.

## Working
Documents people work from: product requirements, technical design, RFC, postmortem, project charter, runbook, standard operating procedure, onboarding guide, integration guide, brand guidelines.
- Page 1: a small colored label with the document kind, the title, a lead sentence on what it is for, and the header grid: owner, status, version, updated, reviewers or audience. The status sits on the tint.
- **Spec variant** (PRD, design doc, RFC, charter, postmortem): numbered H1 over a bright rule. PRD: Problem (with numbers), Goals and non-goals, Users and scenarios, Requirements table (ID, requirement, priority, done when), Design notes, Metrics, Release plan (Gantt), Open questions as statements with an owner and a date. Postmortem: Summary, Impact (numbers), Timeline table, Root causes, What went well, Actions table (action, owner, due). Never blame a person.
- **Playbook variant** (runbook, SOP, onboarding, guide): "Use this when..." in one line, numbered steps with big numbers, commands in code boxes exactly as typed, warnings as callouts, a checklist at the end, an escalation table (after, who, how).
- Every step starts with a verb. One action per step.
