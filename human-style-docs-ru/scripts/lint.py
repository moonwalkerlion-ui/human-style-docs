#!/usr/bin/env python3
"""Plain-style checker for business documents (human-style-docs).

Usage:
    python3 lint.py [--lang auto|en|ru] [--allow-dash] [--allow-percent] FILE [FILE ...]

Reads .docx, .xlsx, .pptx, .md and .txt. Prints ERROR, WARN and NOTE lines per file.
Exit code 1 if any ERROR was found, 0 otherwise.
Needs python-docx, openpyxl and python-pptx only for the matching file types.
"""
import argparse
import pathlib
import re
import statistics
import sys

DASH = r"[\u2012\u2013\u2014\u2015]"

COMMON_ERRORS = {
    "curly quote": r"[\u201C\u201D\u2018\u2019\u201E\u201F]",
    "emoji": r"[\U0001F300-\U0001FAFF\u2600-\u27BF]",
    "unfilled template": r"\[(?:company|client|name|insert|your|date|tbd|todo|placeholder|logo|"
    r"компания|клиент|название|имя|вставить|дата|логотип)[^\]]{0,40}\]|\{\{[^}]*\}\}|lorem ipsum|\bTODO\b"
    r"|\$\s?X+\b|\bX{2,}(?:[.,]X+)?\s?%|\bX{2,}\s(?:million|billion|thousand|млн|млрд|тыс|руб|долл)",
}

EN = {
    "ERROR": {
        "disclaimer or service note": r"forward-looking statement|for discussion purposes|not investment advice"
        r"|estimates and may change|subject to verification|illustrative only|no representation or warranty"
        r"|as requested|at management's request|management-reported|per management|assumption pending"
        r"|to be confirmed|\bTBD\b|\bTBC\b|placeholder|requires validation|unverified|previous version|\brevision \d"
        r"|risks and uncertainties|differ materially",
    },
    "WARN": {
        "hype or AI word": r"\b(?:revolutionary|cutting-edge|seamless\w*|robust|unlock\w*|game-chang\w*|innovative"
        r"|world-class|best-in-class|next-generation|state-of-the-art|disruptive|delve\w*|landscape|realm|tapestry"
        r"|pivotal|crucial|foster\w*|holistic|streamline\w*|empower\w*|elevate\w*|comprehensive|synergy|ecosystem"
        r"|leverag\w*|utiliz\w*|facilitat\w*|commence\w*|approximately)\b",
        "AI filler": r"it is important to note|it's worth noting|\bmoreover\b|\bfurthermore\b|\badditionally\b"
        r"|\bthat said\b|\bultimately\b|\bin conclusion\b|here's the thing|in today's|\bplays? a (?:key|crucial|vital) role"
        r"|it should be noted|\baims to\b|\ban overview of\b|key considerations|remain confident|proactive\w*|headwinds",
        "target worded as fact": r"\bwe will (?:reach|achieve|generate|hit|grow|become|capture|deliver|double|triple)\b",
        "wordy": r"\bin order to\b|due to the fact that|at this point in time|\bin terms of\b|with regard to"
        r"|on a daily basis|\ba number of\b",
        "not just X but Y": r"\bnot (?:just|only|merely)\b[^.;]{0,80}\bbut\b",
        "talks about the model, not the business": r"\bthe (?:financial )?model (?:calculates|keeps|uses|assumes"
        r"|shows|budgets|splits|separates|treats|records|retains|exposes|includes|excludes|generates|applies"
        r"|allocates|estimates|projects|forecasts)\b|\bthe workbook\b|\b(?:under|per|according to) the (?:PRD|BRD"
        r"|model|workbook|presentation|deck|spreadsheet)\b|\bthe (?:participant |investor |source )?presentation "
        r"(?:identifies|names|states|shows|allocates|says|lists)\b|\beditable (?:assumption|input|path)s?\b"
        r"|\bsource (?:model|workbook|file)\b|\bmodell?ed\b",
        "internal file or version in text": r"\b[\w-]+\.(?:xlsx|xlsm|xls|docx|pptx|pdf|md|csv|json)\b"
        r"|\b[vV]\d+(?:\.\d+)?[-_][A-Za-z]\w*",
    },
}

RU = {
    "ERROR": {
        "дисклеймер или служебная пометка": r"не является (?:индивидуальной )?инвестиционной рекомендаци"
        r"|носит (?:ознакомительный|информационный|справочный) характер|не является публичной офертой"
        r"|по запросу (?:руководства|клиента|заказчика)|по данным руководства|требует уточнения|\bуточняется\b"
        r"|\bTBD\b|\bTBC\b|заглушка|в предыдущей версии|рисков и неопредел\w*|могут существенно отличаться",
    },
    "WARN": {
        "канцелярит": r"осуществл\w*|\bявля\w*|\bданн(?:ый|ая|ое|ом|ого|ой|ую)\b|\bв рамках\b|\bв целях\b"
        r"|\bс целью\b|на сегодняшний день|на данный момент|в настоящее время|в связи с тем|посредством|имеет место"
        r"|вышеуказанн\w*|вышеупомянут\w*|ключев\w*|уникальн\w*|инновацион\w*|комплексн\w*|эффективн\w*"
        r"|синерги\w*|экосистем\w*",
        "штамп": r"динамично развивающ\w*|команд\w* профессионалов|индивидуальн\w* подход\w*|высококвалифицированн\w*"
        r"|лидер\w* рынка|широк\w* спектр\w*|выгодн\w* услови\w*|в кратчайшие сроки|многолетн\w* опыт\w*"
        r"|на новый уровень|открыва\w* (?:\w+ ){0,3}возможност\w*|играет (?:важную|ключевую) роль",
        "GPT-оборот": r"давайте разбер\w*|важно отметить|стоит отметить|следует отметить|следует подчеркнуть"
        r"|следует учитывать|не стоит забывать|в современном мире|\bв эпоху\b|погрузимся|\bв заключение\b"
        r"|таким образом|более того|кроме того|помимо этого|\bв целом\b|\bпо сути\b|ряд вызовов"
        r"|\bвызов(?:ы|ов|ами)\b|проактивн\w*|сохраняем уверенность|настоящ(?:ий|ая|ее) (?:документ|записка|план|отч\w*)",
        "цель как факт": r"\b(?:мы )?(?:выйдем на|достигнем|заработаем|займём|удвоим|утроим)\b",
        "не только..., но и": r"\bне только\b[^.;]{0,80}\bно и\b|\bне просто\b[^.;]{0,60}\bа\b",
        "речь о модели, а не о бизнесе": r"\bмодел[ьи] (?:считает|рассчитывает|предполагает|показывает"
        r"|закладывает|учитывает|использует|исходит|распределяет|разделяет)\b|\bв модели (?:заложен\w*"
        r"|предусмотрен\w*|учтен\w*|учтён\w*|принят\w*)|\bсогласно (?:ТЗ|PRD|BRD|модели|презентации|файлу)\b"
        r"|\bв презентации (?:указан\w*|сказано|приведен\w*|приведён\w*)|\bредактируем\w* (?:допущени\w*"
        r"|параметр\w*|ввод\w*)|\bисходн\w* (?:модел\w*|файл\w*)\b",
        "внутренний файл или версия в тексте": r"\b[\w-]+\.(?:xlsx|xlsm|xls|docx|pptx|pdf|md|csv|json)\b"
        r"|\b[vV]\d+(?:\.\d+)?[-_][A-Za-z]\w*",
    },
}

PERCENT = r"\d\s?%"
NOMINAL = {"en": r"\b\w{4,}(?:tion|sion)s?\b", "ru": r"\b\w+(?:ени|ани|аци)(?:е|я|ю|ем|ям|и|й)\b"}
TRIAD = {"en": r"\b[\w$-]+(?: [\w-]+)?, [\w-]+(?: [\w-]+)?,? (?:and|or) [\w-]+",
         "ru": r"\b[\w-]+(?: [\w-]+)?, [\w-]+(?: [\w-]+)? (?:и|или) [\w-]+"}
VAGUE = {"en": r"\b(?:massive|huge|enormous|tremendous|rapid(?:ly)?|significant(?:ly)?|substantial(?:ly)?|strong"
               r"|healthy|considerable|impressive|industry benchmarks|industry standards|best practices"
               r"|well-positioned|poised)\b",
         "ru": r"огромн\w*|стремительн\w*|значительн\w*|существенн\w*|высок(?:ий|ого|ие|их) (?:спрос|рост|темп)\w*"
               r"|впечатляющ\w*|отраслев\w* ориентир\w*|лучш\w* практик\w*"}
EXHIBIT_TOPIC = r"^(?:figure|exhibit|chart|table|рисунок|иллюстрация|таблица|график|диаграмма)\s+\d+[.:]?\s+(?:\S+\s*){1,4}$"
LONG_SENTENCE = {"en": 35, "ru": 30}
SENT_SPLIT = r"(?<=[.!?\u00B9\u00B2\u00B3\u2070-\u2079])\s+(?=[A-ZА-ЯЁ0-9\"\u00AB(])"


# ---------- reading files ----------

def bold_mid(runs):
    """True if a bold run with text follows a non-bold run with text (bold scattered mid-sentence)."""
    seen_plain = False
    for text, bold in runs:
        if not text.strip() or re.match(r"^[\s\d.)\u25A0\u2022\u25AA-]*$", text):
            continue
        if bold and seen_plain:
            return True
        if not bold:
            seen_plain = True
    return False


def md_runs(text):
    parts = text.split("**")
    return [(p, i % 2 == 1) for i, p in enumerate(parts)]


def read_items(path):
    """Yield dicts: where, text, kind (body|heading|table|deck|meta), runs (optional)."""
    ext = path.suffix.lower()
    if ext == ".docx":
        from docx import Document
        d = Document(path)
        for i, p in enumerate(d.paragraphs, 1):
            style = (p.style.name if p.style is not None else "") or ""
            runs = [(r.text, bool(r.bold or (r.style is not None and r.style.font.bold))) for r in p.runs]
            texty = [r for r in runs if r[0].strip()]
            all_bold = bool(texty) and all(b for _, b in texty)
            is_heading = style.startswith(("Heading", "Title", "Заголовок")) or (
                all_bold and len(p.text) < 100 and not p.text.rstrip().endswith("."))
            yield {"where": f"para {i}", "text": p.text, "kind": "heading" if is_heading else "body", "runs": runs}
        for t, tbl in enumerate(d.tables, 1):
            seen = set()
            for r, row in enumerate(tbl.rows, 1):
                for c, cell in enumerate(row.cells, 1):
                    if cell._tc not in seen:
                        seen.add(cell._tc)
                        yield {"where": f"table {t} r{r}c{c}", "text": cell.text, "kind": "table"}
        for s in d.sections:
            for part in (s.header, s.footer):
                for p in part.paragraphs:
                    yield {"where": "header/footer", "text": p.text, "kind": "meta"}
    elif ext == ".xlsx":
        from openpyxl import load_workbook
        for ws in load_workbook(path).worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and not c.value.startswith("="):
                        yield {"where": f"{ws.title}!{c.coordinate}", "text": c.value, "kind": "table"}
                    if c.comment:
                        yield {"where": f"{ws.title}!{c.coordinate} comment", "text": c.comment.text, "kind": "meta"}
    elif ext == ".pptx":
        from pptx import Presentation
        for n, s in enumerate(Presentation(path).slides, 1):
            title = s.shapes.title
            for sh in s.shapes:
                if sh.has_text_frame:
                    kind = "heading" if title is not None and sh.shape_id == title.shape_id else "deck"
                    yield {"where": f"slide {n}", "text": sh.text_frame.text, "kind": kind}
                if getattr(sh, "has_table", False) and sh.has_table:
                    for row in sh.table.rows:
                        for cell in row.cells:
                            yield {"where": f"slide {n} table", "text": cell.text, "kind": "table"}
            if s.has_notes_slide:
                yield {"where": f"slide {n} notes", "text": s.notes_slide.notes_text_frame.text, "kind": "meta"}
    else:
        lines = path.read_text(encoding="utf-8").splitlines()
        in_code = in_front = False
        for i, line in enumerate(lines, 1):
            if i == 1 and line.strip() == "---":
                in_front = True
                continue
            if in_front:
                in_front = line.strip() != "---"
                continue
            if line.lstrip().startswith("```"):
                in_code = not in_code
                continue
            if in_code:
                continue
            stripped = line.lstrip()
            if stripped.startswith("|"):
                kind = "table"
            elif stripped.startswith("#"):
                kind = "heading"
            else:
                kind = "body"
            text = re.sub(r"^\s*(?:[-*+]|\d+[.)])\s+", "", line) if kind == "body" else line
            yield {"where": f"line {i}", "text": text, "kind": kind, "runs": md_runs(text)}


# ---------- checks ----------

def lang_of(text, forced):
    if forced != "auto":
        return forced
    cyr = len(re.findall(r"[а-яё]", text, re.IGNORECASE))
    lat = len(re.findall(r"[a-z]", text, re.IGNORECASE))
    return "ru" if cyr > lat else "en"


def snippet(text, start, end):
    a, b = max(0, start - 30), min(len(text), end + 30)
    return ("..." if a else "") + text[a:b].replace("\n", " ") + ("..." if b < len(text) else "")


def sentences(text):
    return [s for s in re.split(SENT_SPLIT, text.strip()) if len(s.split()) >= 3]


def lint(path, args):
    found = []  # (level, name, where, detail)
    body_sentences = {"en": [], "ru": []}

    def hit(level, name, where, detail):
        found.append((level, name, where, detail))

    for item in read_items(path):
        text, where, kind = item["text"], item["where"], item["kind"]
        if not text.strip():
            continue
        lang = lang_of(text, args.lang)
        rules = EN if lang == "en" else RU

        checks = [("ERROR", k, v) for k, v in COMMON_ERRORS.items()]
        if not args.allow_dash:
            checks.append(("ERROR", "dash (use a hyphen)", DASH))
        checks += [("ERROR", k, v) for k, v in rules["ERROR"].items()]
        checks += [("WARN", k, v) for k, v in rules["WARN"].items()]
        if lang == "en" and kind == "body" and not args.allow_percent:
            checks.append(("WARN", "% in running text (write percent)", PERCENT))
        for level, name, pattern in checks:
            for m in re.finditer(pattern, text, re.IGNORECASE):
                hit(level, name, where, snippet(text, m.start(), m.end()))

        if kind == "heading" and ":" in text.strip().rstrip(":"):
            hit("WARN", "colon in heading", where, text.strip()[:80])
        if kind in ("body", "heading") and item.get("runs") and bold_mid(item["runs"]):
            hit("WARN", "bold mid-sentence", where, text.strip()[:80])
        if kind in ("body", "heading", "deck"):
            for s in sentences(text) or [text]:
                if re.search(VAGUE[lang], s, re.IGNORECASE) and not re.search(r"\d", s):
                    hit("WARN", "vague claim with no number", where, s.strip()[:80])
            if re.match(EXHIBIT_TOPIC, text.strip(), re.IGNORECASE):
                hit("WARN", "exhibit title names a topic, state the conclusion", where, text.strip()[:80])
        if kind != "body":
            continue

        sents = sentences(text)
        body_sentences[lang] += sents
        if len(sents) > 5:
            hit("WARN", "paragraph over 5 sentences", where, f"{len(sents)} sentences")
        for s in sents:
            n = len(s.split())
            if n > LONG_SENTENCE[lang]:
                hit("WARN", f"sentence over {LONG_SENTENCE[lang]} words", where, f"{n} words: {s[:60]}...")
            if s.rstrip().endswith("?"):
                hit("WARN", "rhetorical question", where, s[:80])
            if s.rstrip().endswith("!"):
                hit("WARN", "exclamation mark", where, s[:80])
            if len(re.findall(NOMINAL[lang], s, re.IGNORECASE)) >= 3:
                hit("WARN", "noun chain (use verbs)", where, s[:80])
        openers = [s.split()[0].lower().strip("\"\u00AB(") for s in sents]
        for j in range(len(openers) - 2):
            if openers[j] == openers[j + 1] == openers[j + 2]:
                hit("WARN", "3 sentences in a row start the same", where, f"'{openers[j]}'")
                break

    notes = []
    for lang, sents in body_sentences.items():
        if len(sents) < 8:
            continue
        lengths = [len(s.split()) for s in sents]
        mean, sd = statistics.mean(lengths), statistics.pstdev(lengths)
        flag = " - very even, vary sentence length" if sd < 0.35 * mean else ""
        notes.append(f"rhythm ({lang}): {len(sents)} sentences, mean {mean:.1f} words, sd {sd:.1f}{flag}")
        triads = sum(bool(re.search(TRIAD[lang], s)) for s in sents)
        if triads >= 4 and triads / len(sents) >= 0.25:
            notes.append(f"lists of three in {triads} of {len(sents)} sentences - break the pattern")
    return found, notes


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+")
    ap.add_argument("--lang", choices=["auto", "en", "ru"], default="auto")
    ap.add_argument("--allow-dash", action="store_true", help="do not flag en and em dashes")
    ap.add_argument("--allow-percent", action="store_true", help="do not flag %% in English running text")
    args = ap.parse_args()

    total_errors = 0
    for f in args.files:
        found, notes = lint(pathlib.Path(f), args)
        errors = sum(1 for x in found if x[0] == "ERROR")
        total_errors += errors
        print(f"{f}  ({errors} errors, {len(found) - errors} warnings)")
        for level, name, where, detail in sorted(found, key=lambda x: x[0] != "ERROR"):
            print(f"  {level:<5} {name}  [{where}]  {detail}")
        for n in notes:
            print(f"  NOTE  {n}")
    print(f"total: {total_errors} errors")
    sys.exit(1 if total_errors else 0)


if __name__ == "__main__":
    main()
