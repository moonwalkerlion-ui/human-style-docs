---
name: human-style-docs
description: Write or rewrite business documents and financial models to the standard of top strategy firms and Big 4 advisory, in a plain human style with no AI tone. Covers about sixty document types across finance and investors, strategy, board and management, marketing and PR, sales, product and engineering, HR and operations - business plans, information memoranda, valuations, research notes, strategy and survey reports, board packs, business cases, memos, investor updates, proposals, case studies, press releases, one-pagers, PRDs, design docs, postmortems, runbooks, release notes, SOPs, job descriptions, offer letters, onboarding guides, policies - and Excel models. The user names the type; the skill picks the structure, one of twelve page archetypes and a color, alone or as packages where every document looks different. Remembers the brand and the user's own document types. Use also to polish a finished document or model into the brand, or to make text sound less AI-written. Not for slide decks.
---

# Human-style business documents and models

Write the way a senior professional writes by hand and lay the page out the way top strategy firms, Big 4 advisory teams and sell-side research desks do: short, concrete, sourced, easy to act on. The skill is a core the user personalizes: a catalog of document types for every field, twelve page archetypes, a palette that gives each family of documents its own color, and a brand profile that remembers the user's colors, field and own document types. It covers the words, the structure, the look, the financial model and the final check. Slide decks are out of scope.

## Files in this skill
- `brand.md` - the default profile: fonts, palette, document colors, chart mode, field, house switches and the user's own document types.
- `references/brand-setup.md` - first-use setup: find a saved profile, or build one from a brand guide, logo, website or a short survey (including the user's field), preview it and save it.
- `references/catalog.md` - about sixty document types in nine fields, each with its reader, sections, archetype and family; packages by occasion; how to add a type that is not there. Read it before writing any document.
- `references/archetypes.md` - twelve page archetypes, the archetype matrix and the package rules. Read it before building a document file.
- `references/design-system.md` - page, type scale, color with two shades, tables, exhibits, charts and blocks. Read it before building a document file.
- `references/polish.md` - polish mode: what stays, what changes, the tools and the checks. Read it whenever the user brings a finished file.
- `references/examples.md` - before and after pairs for every part of a document. Read it before the first draft, and again when a draft feels generic.
- `references/financial-model.md` - the model standard. Read it only when a model is in scope.
- `scripts/doc_kit.py` - builds Word files for every archetype (covers, mastheads, stat blocks, exhibits, tables with actual and forecast columns, highlight and callout boxes, header grids, steps, checklists, code boxes, agenda bands, decision grids, columns), charts in the document color (column, bar, line, grouped, stacked, Gantt, waterfall, football field), page previews (`render`), first pages side by side (`contact_sheet`), package colors (`package_colors`), brand profiles (`extract_palette`, `brand_preview`, `Brand.to_md`), and polish mode for Word files (`polish_docx`, `doc_paragraphs`, `rewrite_paragraph`, `compare_docs`).
- `scripts/model_kit.py` - builds Excel models in the house format (Title, Glossary, Summary, Assumptions, monthly workings, statements, Valuation, WACC, Sources), recalculates them in LibreOffice, audits them, fills the scenario comparison and renders previews; polishes workbooks someone else built (`polish_xlsx`, `legend_check`, `xlsx_risks`).
- `scripts/lint.py` - the style checker for .docx, .xlsx, .pptx, .md and .txt.

## First use: brand setup
Before the first document or model for a company, look for its saved brand profile (attached file, memory, `brand/` folder). If none exists, ask how to get the style (brand guide or logo, website, a short survey, or the default for now) and what field the user works in, show a one-page preview made with `brand_preview()` and save the confirmed profile to memory and as `brand/company.md`. From then on, use it without asking. Details in `references/brand-setup.md`.

## Three modes
Pick the mode from the request before anything else. Getting it wrong costs more than any wording: a colleague who asked for a polish and got a rewrite has to check the whole document again.

**Write**: build a document from the user's facts, notes, model or brief.

**Polish**: the user brings a finished document or model and wants it presentable, cleaner or in the brand ("make it presentable", "polish", "tidy up", "in our style", "доработай", "оформи"). Keep the structure, every number, the charts and most of the wording; fix only what gets in the reader's way; apply the brand. This is the default for a finished file. Read `references/polish.md`.

**Rewrite**: the user asks to rewrite the text or to make it not sound AI-written. Bring the text to this style.
- Keep every fact, number, name and date. Add no number the source does not hold.
- A claim with no number behind it ("significant traction", "strong demand"): ask the user for the number, or cut the claim. Never invent a figure to make a sentence concrete.
- Keep the author's structure unless it breaks the rules below; then move sections rather than merge facts.
- After delivery, tell the user in two or three lines what changed and which claims were cut for lack of a number. This note goes in the reply, never in the document.

If a request about a finished file could mean polish or rewrite, ask one short question with three options: only the look / the look plus light text edits (default) / a full rewrite.

## Before writing
Settle four things. Ask one short question only if the reader or the numbers are missing; take sensible defaults for the rest.
1. The reader and what they do after reading: invest, approve, buy, sign, apply, build, follow a procedure.
2. The document type, named by the user, and the language. Find the type in the user's profile ("My document types") or in `references/catalog.md`; if it is in neither, follow the catalog's last section (three questions, a skeleton, then save the type). If the user names no type, offer the likeliest three or four from their field. Never assume the reader is an investor. English by default; for documents in Russian use the human-style-docs-ru skill if it is installed.
3. The brand: the saved profile for this company. If there is none, run the brand setup in `references/brand-setup.md` before building anything; it takes one question, or two short rounds of choices.
4. The source of every number: a model, the user's data, public sources.

For a package, or for any document with more than about ten numbers, write a fact sheet first: every number, name, date and claim once, with its source and claim class. Every document draws from it. When there is a model, the fact sheet is read from the recalculated model, not typed. Keep it as a working file and deliver it only if asked.

## Claims: show what kind of number it is
Every number belongs to one of three classes, and the wording shows which.
- **Sourced fact**: a public figure with a source line or a note number. "Dental practice software in the EU is a $1.4 billion market."
- **Company data**: the company's own records, stated plainly in the first person. "We have 140 paying clinics."
- **Target or scenario**: a plan, a forecast or a model output, always worded as one. "We target 600 clinics by December 2027." "In the base case, revenue reaches $3.2 million in 2028."

Never state a target as a fact or a scenario as a promise. This is what replaces hedging: a reader who can see the class of every number needs no disclaimer.

## Voice
- Mostly short declarative sentences, one idea each. Active voice. "We" for the company.
- Vary the rhythm. A run of same-length short sentences reads as machine-made too; let a longer sentence carry a chain of reasoning when the argument needs it.
- The first sentence of a paragraph carries its point. Two to four sentences a paragraph.
- Concrete beats abstract: a number, a unit and a time instead of an adjective ("$30,000 a year", "2,400 subscribers by Year 3", not "significant scale").
- Verbs over nouns: "we test the model", not "we carry out testing of the model".
- Plain words: use, help, about, start, buy. Not utilize, facilitate, approximately, commence, leverage.
- Answer first, then reasons, then evidence. Argue the way a person does: "Why not lower", "Why not higher", "What has to be true", "What the money changes".
- State a limitation once, plainly, with the number it affects. No defensive caveats.
- In running text write "percent"; "%" only in tables and charts (switch in `brand.md`).

## Never
- Dashes (en or em): use a hyphen or rephrase (switch in `brand.md`). Curly quotes. Emoji. Exclamation marks.
- Hype: revolutionary, cutting-edge, seamless, robust, unlock, game-changer, innovative, world-class, best-in-class, next-generation, "in today's fast-paced world".
- Words models overuse: delve, landscape, realm, tapestry, navigate (figurative), pivotal, crucial, foster, holistic, streamline, empower, elevate, comprehensive, synergy, ecosystem (unless literal).
- Filler: "It is important to note", "It's worth noting", "Moreover", "Furthermore", "Additionally", "That said", "Ultimately", "In conclusion", "Here's the thing", "in order to".
- AI patterns: "not just X but Y", a list of three in every sentence, rhetorical questions, a moral at the end of each paragraph, bold scattered mid-sentence, colons in headings ("Growth: The Path Forward").
- The company's own model cited as a source for market facts. Cite the market data behind the model's numbers; the model is the source only for its own forecasts.
- Talk about the model instead of the business: "the model calculates", "the workbook shows", "under the PRD", "an editable assumption", "modeled". Write "we plan", "the plan assumes", "Year 3 revenue is".
- Internal working files as sources: file names, versions, chats, "management request of 26 November". Readers cannot open them. If the model goes to the same reader, say once where the figures come from.
- A firm's logo, colors, fonts or wording. Take the structure, never the identity.

## No hedging in the text
Treat every document as external, internal ones and the model included. Remove all of the following wherever they appear: text, table notes, footers, title pages, model sheets, cell comments.
- Disclaimers: "forward-looking statements", "for discussion purposes only", "not investment advice", "figures are estimates and may change", "illustrative only", confidentiality paragraphs. A header label such as "Internal" or "Confidential" may stay.
- Service notes: "as requested", "per management", "management-reported", "to be confirmed", "TBD", "placeholder", "requires validation", "unverified".
- Drafting history: "in the previous version", "revision 3", "the user asked for a bolder case".
- Remarks about how the document was made or about the quality of the inputs. If a number is uncertain, show it as a range or a scenario. In an advisory report, "Basis of preparation" lists the information used and the work done as facts; it is not a disclaimer.
- Legal notice: a separate block of legal text that the user or their counsel supplies, or that already stands in the source document, goes once, unchanged, at the back. Never write one yourself. Hedges scattered through the text still go.

## Structure
The catalog entry gives the sections and their order; these rules apply on top of it.
- Title and a two or three sentence lead saying what the document covers and what it concludes. Contents with page numbers for anything over about six pages.
- "Key takeaways" in reports and plans longer than about five pages: five to seven bullets. Each opens with a bold full-sentence claim that holds a number, then one or two plain sentences of support.
- Headings are plain nouns or short claims. Exhibit and chart titles are full-sentence conclusions ("ARR grows 18 times in four years"), with a small subtitle saying what is shown.
- Tables carry the numbers; the text interprets them and does not repeat every figure.
- Every exhibit has a source line underneath. Superscript note numbers point to "Notes and sources" at the end, with full URLs, numbered in order of first appearance.
- One name for each thing, identical across the whole package.

## Building
- **Documents**: use `scripts/doc_kit.py` with python-docx unless the user asked for another tool or format. Take the archetype and family from the catalog entry: `Doc(brand, look="working", color="product")`. Apply `references/archetypes.md`, `references/design-system.md` and the profile (`Brand.from_md`). In a package, get the colors with `package_colors()`. For long documents, render once, read the page numbers with `find_pages()` and fill the Contents.
- **Models**: use `scripts/model_kit.py` and `references/financial-model.md`. Build the model first when documents depend on it, recalculate it, and take every number in the documents from the recalculated values.
- **Charts**: `d.charts()` gives charts in the document's color and the profile's chart mode (colorful or focused). Choose the chart from the question and label data directly.

## Check before delivery
1. `python3 scripts/lint.py FILES` from this skill's folder, with `--allow-dash` or `--allow-percent` if `brand.md` says so. Fix every ERROR, except inside a legal notice the user supplied. Fix every WARN unless the word is used literally ("ecosystem" in a biology report, "unique users" as a metric). Treat NOTE lines as hints.
2. Models: `python3 scripts/model_kit.py audit` and `recalc` - no issues, zero errors, master check 0 in every scenario.
3. Every number matches the model or the fact sheet. Recompute every ratio, growth rate and "x times" claim.
4. Every target and scenario is worded as one; the same fact reads the same way in every document of a package.
5. Render the pages (`render()` in doc_kit, `preview()` in model_kit) and look at every page: no orphan headings, no split tables, no half-empty pages caused by layout errors, exhibits whole.
6. In a package, put the first pages side by side with `contact_sheet()` and check them against the archetype matrix: no two may look alike, and no two share a color.

Tell the user only what you could not fix. Do not paste the checker output unless asked.
