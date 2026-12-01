# Brand setup

Run this once per company, before its first document or model. Afterwards the saved profile is used without asking. The setup records three things: how documents look (colors, fonts, logo), what the user works on (their field), and any document types of their own.

## 1. Look for a saved profile first
In this order, stop at the first hit:
1. A brand file or brand guide attached in this conversation.
2. A saved brand profile in Claude's memory for this company ("Brand profile: Company").
3. A profile file in the working folder or project: `brand/company-name.md`, `brand.md` or `.brand.md`.
4. The skill's own `brand.md`, if its company name is set.

If the request names a company and one profile matches it, use that one. If several brands are saved and the request does not say which, ask one short question with the brand names as options. If nothing is found, run the setup below. If the user says to skip it, use the defaults in `brand.md` (the Bright business palette) and mention once that the style can be set up later.

## 2. Ask how to get the style
One question, with choices if the environment has a multiple-choice tool, otherwise as one short message with lettered options:
- I'll attach a brand guide or logo
- I'll give the website
- Suggest a style with a few questions
- Use the default style for now

Ask for the company name and the field in the same message if they are not known: "What do you mostly write documents for?" with options finance and investors / strategy or consulting / marketing and PR / sales / product and engineering / HR / operations / research. The field decides which catalog types the skill suggests first and the default tone (finance: dry, numbers first; marketing and sales: livelier, shorter sentences; product and engineering: technical and terse; HR and operations: plain and friendly).

## 3a. From a brand guide or logo
- Brand guide (PDF or images): read the hex codes, the fonts and any rules on logo use. Text stays near-black.
- Logo: run `extract_palette(logo)` from `scripts/doc_kit.py` and show the colors it finds.
- Three or more brand colors: `brand.derive(palette=[...])`. Color 1 is the main color; documents take colors by family.
- One or two brand colors: `brand.derive(accent=...)`. Every document uses the main color; charts add tints and greys. Offer once to add a ready palette around it for documents of different families.
- A light brand color (yellow, lime, pale blue) is fine as the main color: `doc_kit` keeps it for bars, fills and rules, and uses the text color for headings and numbers.
- Record the brand elements the guide or the user's own files show: a dark cover with a key visual, grid tables, dark table headers, heading rules in the brand color, dark model headers and colored sheet tabs. The skill's defaults stay white and quiet; dark elements come only from the brand.
- Ask for the cover key visual as an image without text. A cover saved as one picture with the title baked in cannot be edited or searched; the skill puts real text over the visual.
- Keep the logo file next to the saved profile and record its name. Custom brand fonts that will not exist on the reader's computer are replaced in Word files by the closest safe font (Arial, Calibri or Georgia). Say so once.

## 3b. From a website
Fetch the home page. Look for `theme-color`, CSS custom properties (`--primary`, `--brand`, `--accent`), the most used non-grey colors and the `font-family` of headings and body text. Then continue as in 3a. If the page cannot be read, ask for the logo instead.

## 3c. Short survey
Two rounds of multiple-choice questions at most, four questions per round. The user can always type their own answer.

Round 1:
- **Field** (if not known yet): as in step 2.
- **Colors**: Bright business, cobalt, coral, amber, emerald, violet, sky (default) / Editorial, ultramarine, red-orange, saffron, green, magenta, teal / Warm modern, terracotta, ochre, blue, raspberry, sea green, olive / my own colors (hex codes or a logo) / one color for every document.
- **Fonts**: Arial throughout (neutral) / Calibri (soft, Microsoft) / Georgia headings with Arial text (editorial) / Times New Roman (formal, legal).
- **Tone**: plain and direct (default) / formal, bank-style / warm, founder's voice / technical and terse.

Round 2:
- **Charts**: colorful, in the palette (default) / focused, greys with one highlight.
- **Language**: English / Russian / both.
- **Logo**: on every content page / on covers only / no logo.
- **Cover and tables**: white cover, open tables (default) / dark cover with a brand image, grid tables / dark cover, tables with dark headers.

Dashes and the percent sign keep their defaults (hyphens, the word "percent") unless the user raises them. Ask about financial model inputs (black, pale fill or blue font) only when the field is finance or the user asks for a model; the default is black.

`brand.use_preset("bright" | "editorial" | "warm")` sets a ready palette; `brand.doc_colors = "single"` gives every document the main color; `brand.charts = "focused"` switches the chart mode.

## 4. Show it before saving
Run `brand_preview(brand, "brand-preview.png", lang=...)` and show the image: the six family colors with their names, a title, a stat block, a table, a chart and a highlight box in the new style. Ask once: save it / change the colors / change the fonts.

## 5. Save it so it is used next time
- **Memory**: if the environment has memory, save a short profile under "Brand profile: Company": company name, field, palette or main color, document colors by family or single, chart mode, fonts, tone, language, switches and the logo file name.
- **File**: write the profile with `brand.to_md("brand/company-name.md")` (in Russian: `lang="ru"`) into the working folder or project, next to the logo. In Claude Code this is the project folder; in a chat, send the file to the user to keep and attach next time.
- Document types the user defines later are added to the same profile under "My document types" (`references/catalog.md`, last section) and to memory under "Document types: Company".
- Tell the user in one line where the profile lives and that they can change it by asking ("make charts focused", "use one color for everything", "add our weekly report as a type").

## Several brands
Keep one profile per company (`brand/atom.md`, `brand/xpodium.md`). Documents for one company never mix in another's colors. In a package for one company, all documents share its profile and still differ in archetype and color.

## Other people's brands
If the user asks for documents "in the style of" a consulting firm or another company they do not represent, take the structure and the discipline (that is what this skill already does) and use their own or the default profile. Never copy another organisation's logo, colors or fonts.
