# Polish mode

For a finished document or model that the user wants presentable, cleaner or "in our style". The author's work stays; the skill removes what gets in the reader's way and puts the file into the brand. This is the most common request from colleagues, and the easiest to get wrong by rewriting.

## When it applies
- The user brings a finished file and says: make it presentable, polish, tidy up, finalize, in our brand, in our style, improve the look, "доработай", "оформи", "причеши".
- Default for any finished file that comes without "rewrite" or "write from scratch".
- If the request could mean either, ask one short question with three options: only the look / the look plus light text edits (default) / a full rewrite.

## What stays
- The structure: sections, their order and their headings.
- Every number, date, name and claim. The rounding of each number stays as the author wrote it.
- Every table and chart. Charts that are already in the brand colors stay as the same images.
- The author's wording wherever it is plain. Expect 40 to 70 percent of paragraphs untouched; most edits change one sentence in a paragraph.
- The length, give or take a tenth; a cover adds a page.

Do not merge or reorder sections, compress text by rewriting it, add stat blocks, new charts, new sections or new numbers.

## What changes in the text
Edit at sentence level, only these:
1. **Talk about the model or the files becomes talk about the business.** "The model assumes one call per message" becomes "We assume one call per message" or "The plan assumes...". "Under the PRD, the service period starts..." becomes "The service period starts...". The checker flags these as "talks about the model, not the business".
2. **Internal working files are not sources for a reader.** Remove file names, versions, chat or meeting references ("project discussion", "v6-Start", "PRD.md"), and "Source: financial model" under every exhibit. If the model goes to the same reader, say once in the introduction that the figures come from it. External sources stay, with their lines and notes.
3. **Defensive notes become plain statements or go.** "This is an editable assumption, not a measured customer mix" becomes "The first paid cohorts will confirm the actual mix."
4. **Lists of what is missing become next steps with owners.** "Product must reconcile the allowance with the PRD" becomes "Product will confirm the allowance."
5. **Internal jargon gets the reader's word.** "Preserved ambition" becomes "valuation target"; "conditional management path" becomes "Mid case".
6. Everything in the Never list of SKILL.md and every ERROR from the checker.

## What changes in the look
From the brand profile, "Brand elements" (`brand.md`):
- a cover in front if the document has none and the profile sets one: white and typographic, or dark with the brand image behind real, editable text;
- fonts, the color of heading rules, the table style and the table header fill;
- in models: header fills, the input fill tint, sheet tab colors, a title band on the first sheet, chart colors, and input and link font colors as the profile says.

## How: Word
```python
from doc_kit import Brand, polish_docx, doc_paragraphs, rewrite_paragraph, delete_paragraph, compare_docs, render
brand = Brand.from_md("brand/company.md")
out, report = polish_docx("plan.docx", "plan-polished.docx", brand,
                          cover=dict(title="Company\nBusiness plan", label="Company Inc.",
                                     subtitle="One line on what it is", footer="Internal | November 2026"))
import docx
d = docx.Document(out)
for i, where, style, text, p in doc_paragraphs(d):
    ...  # read, then rewrite_paragraph(p, "New **lead-in.** text") or delete_paragraph(p)
d.save(out)
print(compare_docs("plan.docx", out))   # missing numbers must be empty; kept_share usually 0.4-0.7
```
`rewrite_paragraph` keeps the paragraph's font, size and color; `**bold**` gives a bold lead-in. Then run the checker on the original and the result, render the pages and look at them.

## How: Excel
```python
from model_kit import xlsx_risks, polish_xlsx, recalc, audit
print(xlsx_risks("model.xlsx"))         # pivots, macros, external links: tell the user before resaving
out, report = polish_xlsx("model.xlsx", "model-polished.xlsx", brand)
print(report)                            # includes legend and near-empty sheet findings
print(recalc(out))                       # zero errors; the formula count does not change
```
- The legend check compares any "blue numbers are inputs" line with the fonts actually used. If they disagree after polishing, fix the legend text.
- Near-empty sheets with no formulas and no links to them (placeholders like "Excluded from this plan") are listed. Remove them when the document puts them out of scope, and say so in the report.

## Checks before delivery
1. `compare_docs`: no number of the source is missing. A kept share below 0.3 means you rewrote instead of polishing: go back.
2. Models: the same number of formulas, `recalc` with zero errors, the audit no worse than before.
3. The checker on both versions: errors gone, "talks about the model" and "internal file" warnings gone.
4. Render and look at every page: the cover, headers on the right pages, page numbers, tables whole.

## Report to the user
Three to five lines: what changed in the look, which kinds of text edits were made and how many paragraphs they touched, what was found and not changed (a legend that disagrees with the fonts, placeholder sheets, a claim with no number), and that every number is kept.
