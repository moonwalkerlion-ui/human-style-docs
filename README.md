# Human-style docs

Two agent skills for writing, rewriting, and formatting business documents in Word and building financial models in Excel. Each package includes a configurable brand profile, document layouts and guidance, and Python tools for building and checking files.

| Language | Skill | Brand profile |
| --- | --- | --- |
| English | [human-style-docs](human-style-docs/SKILL.md) | [brand.md](human-style-docs/brand.md) |
| Русский | [human-style-docs-ru](human-style-docs-ru/SKILL.md) | [brand.md](human-style-docs-ru/brand.md) |

## Use a skill

Download the repository and keep the selected skill folder intact. Import that folder as a skill in your agent, or give your agent access to the folder and point it to `SKILL.md`. The `references/` and `scripts/` folders contain the supporting material.

For local script use, install Python and the dependencies you need. Word and Excel output use `python-docx` and `openpyxl`. Charts and image previews use `matplotlib` and `Pillow`. LibreOffice provides document rendering and workbook recalculation.
