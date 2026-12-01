"""doc_kit - build Word documents to the human-style-docs design system.

Usage (from a script next to this file, or add this folder to sys.path):

    from doc_kit import Brand, Doc, fmt, render
    brand = Brand.from_md("../brand.md")            # fonts, palette and switches from the brand profile
    d = Doc(brand, look="formal", color="money")     # archetype and document color (family, 1-6 or hex)
    d.cover_advisory("Valuation of Dentaflow", "Dentaflow sp. z o.o.", "Prepared for the Board", "November 2026")
    d.h1("Summary of valuation", number="2")
    d.p("We value the Company at **$48 to $56 million**.")
    png = d.charts().range_bars([("DCF", 44, 58), ("Trading multiples", 46, 60)], selected=(48, 56), unit="$")
    d.exhibit("Figure 1", "All three methods overlap at $48-56 million", "Equity value by method, $ million",
              image=png, source="Company model; S&P Capital IQ")
    d.save("report.docx")
    render("report.docx", "out", pages=2)            # PDF and PNG previews via LibreOffice

Archetypes: narrative, argument, formal, brief, overview, note, offer, showcase, findings, meeting, decision,
working. Families and their palette colors: money 1, market 2, offer 3, ops 4, strategy 5, product 6.
package_colors() gives every document in a package its own color.

Needs python-docx and matplotlib. render() needs LibreOffice (soffice) and pdftoppm.
"""
import os
import re
import subprocess
import tempfile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Mm, RGBColor, Emu

# ---------------------------------------------------------------- brand

PRESETS = {
    # name: (English label, Russian label, colors 1-6; color 1 is the main color)
    "bright": ("Bright business", "Яркий деловой",
               ["#2563EB", "#F0544F", "#F5A524", "#12A26E", "#7C5CFC", "#0EA5E9"]),
    "editorial": ("Editorial", "Журнальный",
                  ["#3D3BF3", "#FF5A36", "#FFC23D", "#1FAF7A", "#A23CB0", "#0A8F9E"]),
    "warm": ("Warm modern", "Тёплый современный",
             ["#E2582E", "#EFA90F", "#1C6DD0", "#C2185B", "#009C9C", "#6A9A2E"]),
}

# Document families. Each family takes one palette color, so a reader learns that blue is money and coral is the
# market. In a package two documents never share a color: package_colors() moves the second one along.
FAMILIES = ["money", "market", "offer", "ops", "strategy", "product"]
FAMILY_LABELS = {
    "en": ["Money and investors", "Marketing and sales", "Offers and requests", "Operations and people",
           "Strategy and board", "Product and research"],
    "ru": ["Деньги и инвесторы", "Маркетинг и продажи", "Предложения и запросы", "Операции и люди",
           "Стратегия и совет", "Продукт и исследования"],
}


def _lum(hexstr):
    h = hexstr.lstrip("#")
    out = []
    for i in (0, 2, 4):
        x = int(h[i:i + 2], 16) / 255
        out.append(x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4)
    return 0.2126 * out[0] + 0.7152 * out[1] + 0.0722 * out[2]


def contrast(c1, c2="#FFFFFF"):
    """WCAG contrast ratio of two hex colors. Text needs 4.5, large text and chart marks 3."""
    a, b = _lum(c1), _lum(c2)
    return (max(a, b) + 0.05) / (min(a, b) + 0.05)


def _darken_to(hexstr, target, bg="#FFFFFF"):
    """Mix a color with black in small steps until it reaches the contrast target on bg. Mixing keeps the hue and
    lowers the saturation a little, so coral turns brick rather than pure red."""
    share = 1.0
    out = hexstr.upper()
    while contrast(out, bg) < target and share > 0.3:
        share -= 0.02
        out = _mix(hexstr, "#000000", share)
    return out


class DocColor:
    """The two shades of one document color.
    bright: bars, fills, rules, squares. ink: headings, numbers and labels in text (4.5:1 on white or better;
    yellows and other light colors give the text color instead, they never carry text). tint: light fill behind
    text. soft: lighter bars and big background numbers. big: large figures (bright when it reads at 3:1).
    on: text color on a bright fill. line: chart lines (3:1 or better)."""

    def __init__(self, hexstr, text="#1A1A1A"):
        c = hexstr.upper()
        k = contrast(c)
        self.bright = c
        self.ink = c if k >= 4.5 else (text if k < 2.2 else _darken_to(c, 4.6))
        self.tint = _mix(c, "#FFFFFF", 0.12)
        self.soft = _mix(c, "#FFFFFF", 0.45)
        self.big = c if k >= 3.0 else self.ink
        self.on = "#FFFFFF" if k >= 4.5 else text
        self.line = c if k >= 2.6 else _darken_to(c, 3.0)

    def __repr__(self):
        return f"DocColor(bright={self.bright}, ink={self.ink})"


def _saturated(hexstr):
    import colorsys
    h = hexstr.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    _, light, sat = colorsys.rgb_to_hls(r, g, b)
    return sat > 0.2 and 0.12 < light < 0.9


class Brand:
    def __init__(self, font="Arial", heading_font="Arial Black", serif="Georgia", text="#1A1A1A",
                 secondary="#595959", accent=None, light_accent=None, rule_dark="#1A1A1A",
                 rule_light="#E3E3E3", palette=None, company="", fill="#F2F2F2", preset="bright"):
        self.font, self.heading_font, self.serif = font, heading_font, serif
        self.text, self.secondary = text, secondary
        self.rule_dark, self.rule_light, self.fill, self.company = rule_dark, rule_light, fill, company
        self.preset = preset if palette is None else "own"
        self.palette = list(palette or PRESETS.get(preset, PRESETS["bright"])[2])
        self.accent = accent or self.palette[0]
        self.light_accent = light_accent or _mix(self.accent, "#FFFFFF", 0.12)
        self.logo, self.logo_position, self.tone, self.language = None, "content pages", "plain and direct", "English"
        self.dashes, self.percent, self.model_inputs = "hyphens only", "word", "black"
        self.doc_colors, self.charts, self.field = "by family", "colorful", ""
        self.custom_types = []
        # Brand elements. The defaults keep pages white and quiet; a brand that uses dark covers, grid tables or
        # dark table headers switches them on in its profile.
        self.cover, self.cover_image, self.dark = "white", None, "#1A1A1A"
        self.table_style, self.table_header, self.heading_rule = "open", "plain", "auto"
        self.model_header, self.model_tab, self.model_links = "grey", "plain", "keep"

    # -- colors
    def use_preset(self, name):
        """Switch to a ready palette: bright, editorial or warm."""
        self.preset = name
        self.palette = list(PRESETS[name][2])
        self.accent = self.palette[0]
        self.light_accent = _mix(self.accent, "#FFFFFF", 0.12)
        self.doc_colors = "by family"
        return self

    def derive(self, accent=None, palette=None):
        """Set the brand's own colors. With a palette of three or more colors, color 1 is the main color and
        documents take colors by family. With one brand color, every document uses it and charts add tints and
        greys around it."""
        if palette and len(palette) >= 3:
            self.palette = [c.upper() for c in palette]
            self.accent = (accent or self.palette[0]).upper()
            self.doc_colors = "by family"
        else:
            self.accent = (accent or (palette or [self.accent])[0]).upper()
            second = palette[1].upper() if palette and len(palette) > 1 else _mix(self.accent, "#000000", 0.55)
            self.palette = [self.accent, second, "#8C8C8C", _mix(self.accent, "#FFFFFF", 0.5), "#C9C9C9"]
            self.doc_colors = "single"
        self.preset = "own"
        self.light_accent = _mix(self.accent, "#FFFFFF", 0.12)
        return self

    def colors(self):
        """The palette colors a document can take (greys and near-white left out)."""
        out = [c for c in self.palette if _saturated(c)]
        return out or [self.accent]

    def warm(self, avoid=None):
        """The palette color closest to red-orange, other than avoid: used for warnings."""
        import colorsys
        best, dist = None, 999
        for c in self.colors():
            if avoid and c.upper() == avoid.upper():
                continue
            h = c.lstrip("#")
            hue = colorsys.rgb_to_hls(*(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)))[0] * 360
            d = min(abs(hue - 12), 360 - abs(hue - 12))
            if d < dist:
                best, dist = c, d
        return best or self.text

    def doc_color(self, which=None):
        """DocColor for a document. which: None (main color), a family name ('money', 'market', 'offer', 'ops',
        'strategy', 'product'), a number 1-6, or a hex string."""
        if isinstance(which, str) and which.startswith("#"):
            return DocColor(which, self.text)
        if which is None or self.doc_colors.startswith(("single", "один")):
            return DocColor(self.accent, self.text)
        idx = FAMILIES.index(which) if isinstance(which, str) else int(which) - 1
        cols = self.colors()
        return DocColor(cols[idx % len(cols)], self.text)

    def to_md(self, path, lang="en"):
        """Write the profile in brand.md format, so it can be saved and read back with Brand.from_md()."""
        pal = ", ".join(self.palette)
        preset = PRESETS[self.preset][1 if lang == "ru" else 0] if self.preset in PRESETS else (
            "свои цвета бренда" if lang == "ru" else "own brand colors")
        types = "\n".join(self.custom_types) or ("- пока нет" if lang == "ru" else "- none yet")
        ru_th = {"plain": "без заливки", "grey": "серая", "dark": "тёмная", "tint": "светлая в цвете документа"}[
            self.table_header]
        ru_hr = {"auto": "по архетипу", "accent": "цвет бренда", "dark": "тёмные", "none": "нет"}[self.heading_rule]
        ru_mh = {"grey": "серые", "dark": "тёмные", "accent": "цвет бренда"}[self.model_header]
        ru_ml = {"keep": "как в файле", "black": "чёрные", "green": "зелёные"}[self.model_links]
        if lang == "ru":
            t = f"""# Профиль бренда

## Компания
- Название: {self.company or "не задано"}
- Логотип: {self.logo or "нет"}
- Положение логотипа: {self.logo_position}
- Сфера работы: {self.field or "не задана"}

## Шрифты
- Основной текст: {self.font}, 10,5 пт в планах и обзорах, 11 пт в отчётах
- Заголовки: {self.heading_font}
- Шрифт с засечками для аналитики, исследований и витрин: {self.serif}

## Цвета
- Текст: {self.text}; второстепенный текст и примечания: {self.secondary}
- Набор: {preset}
- Палитра, цвета 1-6: {pal}
- Основной цвет: {self.accent}
- Цвета документов: {"по семействам" if self.doc_colors.startswith("by") else "один цвет для всех"}
- Графики: {"цветные" if self.charts.startswith(("colo", "цвет")) else "один акцент"}

## Переключатели
- Тире: {self.dashes}
- Цифры в финансовой модели: {self.model_inputs}
- Тон: {self.tone}
- Язык по умолчанию: {self.language}

## Фирменные элементы
- Обложка: {"тёмная с картинкой бренда" if self.cover == "dark" else "белая"}
- Картинка для обложки: {self.cover_image or "нет"}
- Тёмный цвет бренда: {self.dark}
- Таблицы: {"сетка" if self.table_style == "grid" else "открытые"}
- Шапка таблиц: {ru_th}
- Линии под заголовками: {ru_hr}
- Шапки в модели: {ru_mh}
- Ярлыки листов модели: {"цвет бренда" if self.model_tab == "accent" else "без цвета"}
- Ссылки на другие листы в модели: {ru_ml}

## Мои типы документов
{types}
"""
        else:
            t = f"""# Brand profile

## Identity
- Company name: {self.company or "not set"}
- Logo file: {self.logo or "none"}
- Logo position: {self.logo_position}
- Field: {self.field or "not set"}

## Type
- Body text: {self.font}, 10.5 pt in plans and overviews, 11 pt in reports
- Headings: {self.heading_font}
- Serif for argument reports, findings and showcases: {self.serif}

## Color
- Text: {self.text}; secondary text and notes: {self.secondary}
- Preset: {preset}
- Palette, colors 1-6: {pal}
- Main color: {self.accent}
- Document colors: {"by family" if self.doc_colors.startswith("by") else "single"}
- Charts: {"colorful" if self.charts.startswith(("colo", "цвет")) else "focused"}

## House switches
- Dashes: {self.dashes}
- Percent in running text: {self.percent}
- Financial model inputs: {self.model_inputs}
- Tone: {self.tone}
- Default language: {self.language}

## Brand elements
- Cover: {"dark with brand image" if self.cover == "dark" else "white"}
- Cover image: {self.cover_image or "none"}
- Brand dark color: {self.dark}
- Tables: {self.table_style}
- Table header: {self.table_header}
- Heading rules: {self.heading_rule}
- Model headers: {self.model_header}
- Model sheet tabs: {"brand color" if self.model_tab == "accent" else "plain"}
- Model links to other sheets: {self.model_links}

## My document types
{types}
"""
        open(path, "w", encoding="utf-8").write(t)
        return path

    @classmethod
    def from_md(cls, path):
        """Read brand.md (English or Russian labels). Missing values keep the defaults."""
        b = cls()
        if not path or not os.path.exists(path):
            return b
        t = open(path, encoding="utf-8").read()

        def grab(labels, pattern):
            for lab in labels:
                m = re.search(r"^- (?:%s)[^:]*:\s*%s" % (lab, pattern), t, re.M | re.I)
                if m:
                    return m.group(1).strip()
            return None

        hexp = r"(#[0-9A-Fa-f]{6})"
        b.font = grab(["Body text", "Основной текст"], r"([A-Za-z][A-Za-z ]+?)(?:,|$)") or b.font
        b.heading_font = grab(["Headings", "Заголовки"], r"([A-Za-z][A-Za-z ]+?)(?:,|$)") or b.heading_font
        b.serif = grab(["Serif", "Шрифт с засечками"], r"([A-Za-z][A-Za-z ]+?)(?:,|$)") or b.serif
        b.text = grab(["Text", "Текст"], hexp) or b.text
        m = re.search(r"(?:secondary text[^:]*|второстепенный текст[^:]*):\s*(#[0-9A-Fa-f]{6})", t, re.I)
        if m:
            b.secondary = m.group(1)
        pal = re.search(r"^- (?:Palette|Chart palette|Палитра)[^:]*:\s*(.+)$", t, re.M | re.I)
        if pal:
            cols = re.findall(r"#[0-9A-Fa-f]{6}", pal.group(1))
            if cols:
                b.palette = [c.upper() for c in cols]
        preset = (grab(["Preset", "Набор"], r"(.+)$") or "").split("(")[0].strip().rstrip(".")
        for key, (en, ru, cols) in PRESETS.items():
            if preset.lower() in (en.lower(), ru.lower(), key):
                b.preset = key
                if not pal:
                    b.palette = list(cols)
                break
        else:
            if pal:
                b.preset = "own"
        accent = grab(["Main color", "Accent", "Основной цвет", "Акцент"], hexp)
        b.accent = (accent or b.palette[0]).upper()
        b.light_accent = grab(["Light accent", "Светлый акцент"], hexp) or _mix(b.accent, "#FFFFFF", 0.12)
        name = grab(["Company name", "Название"], r"(.+)$")
        if name and name.lower() not in ("not set", "не задано"):
            b.company = name
        logo = grab(["Logo file", "Логотип"], r"(\S.*)$")
        if logo and logo.split(".")[-1].lower() in ("png", "jpg", "jpeg", "svg", "emf"):
            b.logo = os.path.join(os.path.dirname(path), logo.split()[0]) if not os.path.isabs(logo) else logo
        for attr, labels in (("logo_position", ["Logo position", "Положение логотипа"]), ("tone", ["Tone", "Тон"]),
                             ("dashes", ["Dashes", "Тире"]), ("percent", ["Percent", "Проценты"]),
                             ("model_inputs", ["Financial model inputs", "Цифры в финансовой модели"]),
                             ("language", ["Default language", "Язык по умолчанию"]),
                             ("field", ["Field", "Сфера работы"])):
            v = grab(labels, r"(.+)$")
            if v:
                setattr(b, attr, v.split(". ")[0].strip().rstrip("."))
        if b.field.lower() in ("not set", "не задана"):
            b.field = ""
        dc = (grab(["Document colors", "Цвета документов"], r"(.+)$") or "").lower()
        if dc.startswith(("single", "один")):
            b.doc_colors = "single"
        ch = (grab(["Charts", "Графики"], r"(.+)$") or "").lower()
        if ch.startswith(("focus", "один")):
            b.charts = "focused"
        def pick(labels, options, default):
            v = (grab(labels, r"(.+)$") or "").lower()
            for key, words in options.items():
                if any(v.startswith(w) for w in words):
                    return key
            return default

        b.cover = pick([r"Cover(?!\s*image)", r"Обложка"], {"dark": ("dark", "тёмн", "темн")}, "white")
        img = grab(["Cover image", "Картинка для обложки"], r"(\S.*)$") or ""
        m_img = re.match(r"\s*(\S+\.(?:png|jpe?g))\b", img, re.I)
        if m_img:
            img = m_img.group(1)
            b.cover_image = img if os.path.isabs(img) else os.path.join(os.path.dirname(path), img)
        b.dark = grab(["Brand dark color", "Тёмный цвет бренда"], hexp) or b.dark
        b.table_style = pick([r"Tables", r"Таблицы"], {"grid": ("grid", "сетк")}, "open")
        b.table_header = pick(["Table header", "Шапка таблиц"], {"grey": ("grey", "gray", "сер"),
                              "dark": ("dark", "тёмн", "темн"), "tint": ("tint", "светл")}, "plain")
        b.heading_rule = pick(["Heading rules", "Линии под заголовками"], {"accent": ("accent", "brand", "цвет"),
                              "dark": ("dark", "тёмн", "темн"), "none": ("none", "нет")}, "auto")
        b.model_header = pick(["Model headers", "Шапки в модели"], {"dark": ("dark", "тёмн", "темн"),
                              "accent": ("accent", "brand", "цвет")}, "grey")
        b.model_tab = pick(["Model sheet tabs", "Ярлыки листов модели"], {"accent": ("accent", "brand", "цвет")},
                           "plain")
        b.model_links = pick(["Model links", "Ссылки на другие листы"], {"black": ("black", "чёрн", "черн"),
                              "green": ("green", "зелён", "зелен")}, "keep")
        sec = re.search(r"^## (?:My document types|Мои типы документов)\s*\n(.*?)(?=^## |\Z)", t, re.M | re.S)
        if sec:
            b.custom_types = [ln for ln in sec.group(1).strip().splitlines()
                              if ln.startswith("- ") and ln.strip("- ").lower() not in ("none yet", "пока нет")]
        return b


def package_colors(brand, families):
    """Colors for the documents of one package, in order. families: family names or numbers. A family already
    taken moves the document to the next free palette color, so no two documents share a color while the
    palette lasts. Returns hex strings for Doc(color=...)."""
    cols = brand.colors()
    used, out = [], []
    for f in families:
        idx = FAMILIES.index(f) if isinstance(f, str) and not f.startswith("#") else (int(f) - 1 if not isinstance(f, str) else None)
        if idx is None:
            c = f.upper()
        else:
            c = cols[idx % len(cols)]
            step = 0
            while c in used and step < len(cols):
                idx += 1
                step += 1
                c = cols[idx % len(cols)]
        used.append(c)
        out.append(c)
    return out


def _mix(c1, c2, share1):
    """Mix two hex colors; share1 is the share of c1."""
    a = [int(c1.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(c2.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(x * share1 + y * (1 - share1)):02X}" for x, y in zip(a, b))


def extract_palette(image_path, n=5):
    """Dominant brand colors of a logo or brand image, most prominent first, greys and near-white dropped.
    Returns hex strings; the first is a good accent candidate."""
    from PIL import Image
    import colorsys
    im = Image.open(image_path).convert("RGBA")
    bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
    im = Image.alpha_composite(bg, im).convert("RGB")
    im.thumbnail((300, 300))
    q = im.quantize(colors=12, method=Image.Quantize.MEDIANCUT)
    pal = q.getpalette()
    counts = sorted(q.getcolors(), reverse=True)
    out = []
    for count, idx in counts:
        r, g, bl = pal[idx * 3: idx * 3 + 3]
        h, l, sat = colorsys.rgb_to_hls(r / 255, g / 255, bl / 255)
        if l > 0.93 or (sat < 0.18 and l > 0.25):
            continue
        hx = f"#{r:02X}{g:02X}{bl:02X}"
        if all(sum(abs(int(hx[i:i + 2], 16) - int(o[i:i + 2], 16)) for i in (1, 3, 5)) > 60 for o in out):
            out.append(hx)
        if len(out) >= n:
            break
    return out


def brand_preview(brand, out_png, lang="en", company=None):
    """One page showing how documents will look in this brand: the document colors by family, a title, a stat
    block, a table with a forecast and a highlighted column, a chart and a highlight box. Returns the PNG path.
    Use it to confirm a new brand profile before saving it."""
    ru = lang == "ru"
    d = Doc(brand, look="overview", lang=lang)
    name = company or brand.company or ("Компания" if ru else "Company")
    d.header_footer(header_left=name, footer_left=name)
    d.title(f"{name}: {'так будут выглядеть документы' if ru else 'how documents will look'}", size=18)
    d.accent_bar(22, 2.2, after=6)
    d.lead("Шрифты, цвета и элементы из профиля бренда. Цифры условные." if ru else
           "Fonts, colors and building blocks from the brand profile. Figures are placeholders.")
    if brand.doc_colors.startswith("by"):
        d.section_label("Цвет документа по семейству" if ru else "Document color by family")
        cols = brand.colors()
        labels = FAMILY_LABELS["ru" if ru else "en"]
        n = min(len(cols), 6)
        t = d._table(2, n)
        cell_margins(t, top=50, bottom=40, left=90, right=90)
        for i in range(n):
            sw, lab = t.rows[0].cells[i], t.rows[1].cells[i]
            dc = DocColor(cols[i], brand.text)
            cell_fill(sw, dc.bright)
            d._cell_text(sw, "Aa", size=12, bold=True, color=dc.on)
            d._cell_text(lab, labels[i], size=7.5, color=dc.ink, valign="top", bold=True)
            for c in (sw, lab):
                cell_borders(c, left=(36, "#FFFFFF") if i else None, right=(36, "#FFFFFF") if i < n - 1 else None)
        t.rows[0].height = Mm(10)
        d.spacer(8)
    d.stat_block([("140", "Клиентов" if ru else "Customers", "+300%"), ("$1.9m" if not ru else "190 млн",
                  "Выручка 2028" if ru else "Revenue 2028", ""), ("6 мес." if ru else "6 mo.",
                  "Окупаемость" if ru else "Payback", "")])
    d.section_label("Таблица" if ru else "Table")
    years = ["2024Ф", "2025Ф", "2026П", "2027П"] if ru else ["FY24A", "FY25A", "FY26F", "FY27F"]
    d.table([""] + years, [["Выручка" if ru else "Revenue", "23", "94", "353", "950"],
                           ["EBITDA", "(364)", "(650)", "(1,175)" if not ru else "(1 175)", "(1,340)" if not ru else "(1 340)"]],
            forecast_from=3, totals=(1,), bold_first=True, highlight_col=4)
    png = d.charts().column(years, [23, 94, 353, 950], forecast_from=2, h_ratio=0.3)
    d.exhibit("Иллюстрация 1" if ru else "Exhibit 1", "Заголовок графика - это вывод" if ru else
              "A chart title states the conclusion", "Подзаголовок: что показано" if ru else "Subtitle: what is shown",
              image=png, source="Источник данных" if ru else "Data source")
    d.highlight("Один выделенный блок на страницу." if ru else "One highlight box per page, for the point that matters.")
    tmpdir = tempfile.mkdtemp(prefix="brand_")
    path = d.save(os.path.join(tmpdir, "brand-preview.docx"))
    _, pngs = render(path, tmpdir, pages=1, dpi=90)
    import shutil
    shutil.copy(pngs[0], out_png)
    return out_png


def _rgb(hexstr):
    h = hexstr.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


# ---------------------------------------------------------------- numbers

LABELS = {
    "en": {"actual": "Actual", "forecast": "Forecast", "source": "Source", "contents": "Contents",
           "takeaways": "Key takeaways", "to": "To", "from": "From", "date": "Date", "subject": "Subject",
           "memo": "Memo", "selected": "Selected range", "notes": "Notes", "note": "Note",
           "warning": "Important", "step": "Step"},
    "ru": {"actual": "Факт", "forecast": "Прогноз", "source": "Источник", "contents": "Содержание",
           "takeaways": "Главное", "to": "Кому", "from": "От кого", "date": "Дата", "subject": "Тема",
           "memo": "Служебная записка", "selected": "Выбранный диапазон", "notes": "Примечания",
           "note": "Примечание", "warning": "Важно", "step": "Шаг"},
}
NBSP = "\u00a0"


def _num(v, dec=0, lang="en"):
    s = f"{v:,.{dec}f}"
    if lang == "ru":
        s = s.replace(",", NBSP).replace(".", ",")
    return s



def fmt(v, kind="num", dec=0, unit="", lang="en"):
    """Format a number the house way: negatives in parentheses, zero as a dash.
    kind: num | pct (v as fraction, 1 decimal) | mult (0.0x) | money (prefix unit, e.g. '$').
    lang='ru' gives 12 500, 2,4 and 12,5%."""
    if v is None or v == "":
        return ""
    if isinstance(v, str):
        return v
    if kind == "pct":
        if abs(v) < 0.0005:
            return "-"
        s = _num(abs(v) * 100, max(dec, 1), lang) + "%"
    elif kind == "mult":
        s = _num(abs(v), 1, lang) + "x"
    else:
        if round(abs(v), dec) == 0:
            return "-"
        s = _num(abs(v), dec, lang)
        if kind == "money":
            s = unit + s
    return f"({s})" if v < 0 else s


# ---------------------------------------------------------------- low-level XML helpers

_PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
              "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
              "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
              "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
              "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
              "sectPr", "pPrChange"]
_RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
              "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w",
              "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
              "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]
_TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
               "textDirection", "tcFitText", "vAlign", "hideMark"]
_TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
                "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]


def _child(parent, tag, order):
    """Get or create child w:tag of parent, inserted in schema order."""
    el = parent.find(qn("w:" + tag))
    if el is not None:
        return el
    el = OxmlElement("w:" + tag)
    later = order[order.index(tag) + 1:]
    for sib in parent:
        if sib.tag.split("}")[-1] in later:
            sib.addprevious(el)
            return el
    parent.append(el)
    return el


def _border_el(parent, edge, sz, color, val="single"):
    e = parent.find(qn("w:" + edge))
    if e is None:
        e = OxmlElement("w:" + edge)
        parent.append(e)
    e.set(qn("w:val"), val if sz else "nil")
    if sz:
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), color.lstrip("#"))


def cell_borders(cell, **edges):
    """edges: top/bottom/left/right = (size in eighths of a point, '#hex') or None to clear."""
    tcPr = cell._tc.get_or_add_tcPr()
    b = _child(tcPr, "tcBorders", _TCPR_ORDER)
    for edge in ("top", "left", "bottom", "right"):
        if edge in edges:
            v = edges[edge]
            _border_el(b, edge, v[0] if v else 0, v[1] if v else "#000000")


def cell_fill(cell, hexstr):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = _child(tcPr, "shd", _TCPR_ORDER)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexstr.lstrip("#"))


def cell_margins(table, top=40, bottom=40, left=70, right=70):
    tblPr = table._tbl.tblPr
    mar = _child(tblPr, "tblCellMar", _TBLPR_ORDER)
    for edge, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = mar.find(qn("w:" + edge))
        if e is None:
            e = OxmlElement("w:" + edge)
            mar.append(e)
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")


def para_border(p, edge="bottom", sz=4, color="#1A1A1A", space=2):
    pPr = p._p.get_or_add_pPr()
    b = _child(pPr, "pBdr", _PPR_ORDER)
    _border_el(b, edge, sz, color)
    b.find(qn("w:" + edge)).set(qn("w:space"), str(space))


def para_fill(p, hexstr):
    pPr = p._p.get_or_add_pPr()
    shd = _child(pPr, "shd", _PPR_ORDER)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexstr.lstrip("#"))


def _clean_fonts(rpr, name):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for att in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(att)) is not None:
            del rf.attrib[qn(att)]
    for att in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(att), name)


def _style_run(run, font=None, size=None, bold=None, italic=None, color=None):
    if font:
        _clean_fonts(run._r.get_or_add_rPr(), font)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color:
        run.font.color.rgb = _rgb(color)


def _tracking(run, twentieths):
    """Letter spacing for small uppercase labels, in twentieths of a point."""
    rpr = run._r.get_or_add_rPr()
    sp = _child(rpr, "spacing", _RPR_ORDER)
    sp.set(qn("w:val"), str(twentieths))


def _field(paragraph, instr):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)
    return fld


# ---------------------------------------------------------------- document

ARCHETYPES = {
    # archetype: (margin_lr_mm, body_pt, dense)
    "narrative": (20, 10, True),     # plans: title page with numbers, chapters 01, 02
    "argument": (25, 10.5, False),   # reports that argue to one answer through exhibits; serif
    "formal": (25, 10.5, False),     # opinions, policies, valuations: decimal sections, tables with notes
    "brief": (18, 9.5, True),        # one or two pages in two columns with a facts column
    "overview": (20, 10, True),      # one-pagers and status reports: KPI grid, square labels
    "note": (22, 10.5, True),        # memos, updates, letters, releases
    "offer": (20, 10, True),         # proposals and offers: the offer is the title, price box
    "showcase": (24, 10.5, False),   # information memorandum, annual report, media kit; serif
    "findings": (22, 10.5, False),   # survey and research reports carried by statistics; serif
    "meeting": (20, 10, True),       # board and steering packs: agenda, item bands
    "decision": (22, 10, True),      # business cases and requests: decision grid, options table
    "working": (20, 10, True),       # specs, PRDs, runbooks, SOPs, guides: header grid, steps, callouts
}
# Older look names keep working.
ALIASES = {"plan": "narrative", "strategy": "argument", "advisory": "formal", "research": "brief",
           "teaser": "brief", "case": "brief", "overview": "overview", "memo": "note", "update": "note",
           "proposal": "offer", "im": "showcase", "insight": "findings", "board": "meeting",
           "business": "decision"}
LOOKS = ARCHETYPES
SERIF_HEADINGS = {"argument", "findings", "showcase"}


class Doc:
    def __init__(self, brand=None, look="narrative", page="A4", lang="en", color=None):
        """look: an archetype name (see ARCHETYPES) or an older look name. color: the document's color as a family
        name ('money', 'market', 'offer', 'ops', 'strategy', 'product'), a number 1-6 or a hex string; by default
        the brand's main color. Text uses the dark shade of the color, fills and bars the bright one."""
        import copy
        base = brand or Brand()
        self.brand = base
        self.c = base.doc_color(color)
        self.b = copy.copy(base)
        self.b.accent, self.b.light_accent = self.c.ink, self.c.tint
        self.look = ALIASES.get(look, look)
        self.variant = look
        self.lang = lang
        self.tx = LABELS[lang]
        mlr, self.body_pt, self.dense = ARCHETYPES.get(self.look, ARCHETYPES["narrative"])
        self.serif_headings = self.look in SERIF_HEADINGS
        self.doc = Document()
        s = self.doc.sections[0]
        if page == "Letter":
            s.page_width, s.page_height = Mm(215.9), Mm(279.4)
        else:
            s.page_width, s.page_height = Mm(210), Mm(297)
        s.left_margin = s.right_margin = Mm(mlr)
        s.top_margin, s.bottom_margin = Mm(20), Mm(18)
        s.header_distance, s.footer_distance = Mm(9), Mm(9)
        self.width = s.page_width - s.left_margin - s.right_margin
        self._exhibit_no = 0
        self._setup_styles()

    def charts(self, **kw):
        """Charts in this document's color and the brand's chart mode."""
        return Charts(self.brand, lang=self.lang, color=self.c.bright, **kw)

    # -- styles
    def _setup_styles(self):
        st = self.doc.styles
        normal = st["Normal"]
        _clean_fonts(normal.element.get_or_add_rPr(), self.b.font)
        normal.font.size = Pt(self.body_pt)
        normal.font.color.rgb = _rgb(self.b.text)
        pf = normal.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(6), 1.2
        heading_font = self.b.serif if self.serif_headings else self.b.font
        sizes = (("Heading 1", 17 if self.serif_headings else 15, 16, 5),
                 ("Heading 2", 12.5 if self.serif_headings else 11.5, 10, 3), ("Heading 3", 10, 8, 2))
        for name, size, before, after in sizes:
            h = st[name]
            rpr = h.element.get_or_add_rPr()
            _clean_fonts(rpr, heading_font if name != "Heading 3" else self.b.font)
            for tag in ("w:color",):
                for e in rpr.findall(qn(tag)):
                    rpr.remove(e)
            h.font.size = Pt(size)
            h.font.bold = True
            h.font.italic = False
            colored = name == "Heading 2" and self.look in ("note", "offer", "decision", "working", "meeting")
            h.font.color.rgb = _rgb(self.c.ink if colored else self.b.text)
            h.paragraph_format.space_before = Pt(before)
            h.paragraph_format.space_after = Pt(after)
            h.paragraph_format.keep_with_next = True
        names = [s.name for s in st]
        for name in ("List Bullet", "List Number"):
            if name in names:
                st[name].paragraph_format.space_after = Pt(3)
        for name in ("Header", "Footer"):
            if name in names:
                pPr = st[name].element.pPr
                if pPr is not None:
                    for tabs in pPr.findall(qn("w:tabs")):
                        pPr.remove(tabs)

    # -- inline text with **bold**
    def _runs(self, p, text, size=None, color=None, font=None, bold_all=False):
        parts = re.split(r"(\*\*[^*]+\*\*)", text)
        for part in parts:
            if not part:
                continue
            bold = bold_all or (part.startswith("**") and part.endswith("**"))
            r = p.add_run(part[2:-2] if part.startswith("**") and part.endswith("**") else part)
            _style_run(r, font=font, size=size, bold=bold or None, color=color)
        return p

    def _para(self, text="", size=None, color=None, align=None, after=None, before=None, bold=False, font=None,
              style=None, keep=False, where=None):
        if where is not None:
            p = where.paragraphs[0] if (len(where.paragraphs) == 1 and not where.paragraphs[0].text
                                        and not where.paragraphs[0].runs) else where.add_paragraph(style=style)
        else:
            p = self.doc.add_paragraph(style=style)
        if text:
            self._runs(p, text, size=size, color=color, font=font, bold_all=bold)
        if align == "right":
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif align == "center":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        if keep:
            p.paragraph_format.keep_with_next = True
        return p

    # -- text blocks
    def title(self, text, size=22, before=0):
        """Page-1 title. Russian titles use the body font in bold: many heavy display fonts lack Cyrillic."""
        if self.serif_headings:
            p = self._para(text, size=size + 2, font=self.b.serif, bold=True, after=8, before=before)
        elif self.lang == "en":
            p = self._para(text, size=size, font=self.b.heading_font, after=8, before=before)
        else:
            p = self._para(text, size=size, font=self.b.font, bold=True, after=8, before=before)
        p.paragraph_format.line_spacing = 1.05
        return p

    def lead(self, text):
        return self._para(text, size=self.body_pt + 1.5, color=self.b.secondary, after=10)

    def h1(self, text, number=None, rule=True, page_break=False):
        p = self.doc.add_paragraph(style="Heading 1")
        if page_break:
            p.paragraph_format.page_break_before = True
        if number:
            r = p.add_run(f"{number}  ")
            _style_run(r, color=self.b.accent)
        p.add_run(text)
        mode = self.brand.heading_rule
        if rule and mode == "accent":
            para_border(p, "bottom", 10, self.c.bright, 3)
        elif rule and mode == "dark":
            para_border(p, "bottom", 6, self.brand.dark, 3)
        elif rule and mode == "none":
            pass
        elif rule and self.look in ("narrative", "working"):
            para_border(p, "bottom", 10, self.c.bright, 3)
        elif rule and self.look not in ("formal", "argument", "findings", "showcase"):
            para_border(p, "bottom", 4, self.b.rule_dark, 3)
        return p

    def h2(self, text, number=None):
        p = self.doc.add_paragraph(style="Heading 2")
        p.add_run(f"{number}  {text}" if number else text)
        return p

    def h3(self, text):
        p = self.doc.add_paragraph(style="Heading 3")
        p.add_run(text)
        return p

    def section_label(self, text):
        """Overview look: small accent square, label, dark rule under it."""
        p = self.doc.add_paragraph()
        r = p.add_run("\u25A0  ")
        _style_run(r, size=9, color=self.c.bright)
        r = p.add_run(text)
        _style_run(r, size=11, bold=True)
        para_border(p, "bottom", 8, self.c.bright, 2)
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(12), Pt(6)
        p.paragraph_format.keep_with_next = True
        return p

    def p(self, text, **kw):
        return self._para(text, **kw)

    def bullets(self, items, numbered=False):
        style = "List Number" if numbered else "List Bullet"
        for it in items:
            p = self.doc.add_paragraph(style=style)
            self._runs(p, it)
            p.paragraph_format.space_after = Pt(3)

    def takeaways(self, items, heading=True):
        """items: [(bold claim with a number, support)]"""
        if heading:
            self.h2(self.tx["takeaways"] if heading is True else heading)
        for claim, support in items:
            p = self.doc.add_paragraph(style="List Bullet")
            self._runs(p, f"**{claim}** {support}")
            p.paragraph_format.space_after = Pt(4)

    def numbered(self, items, start=1):
        """Memo paragraphs: '1.' hanging, optional **Label.** run-in."""
        for i, it in enumerate(items, start):
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Mm(7)
            p.paragraph_format.first_line_indent = Mm(-7)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(7))
            self._runs(p, f"{i}.\t{it}")

    def page_break(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def spacer(self, pt=6):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run()
        _style_run(r, size=pt / 2)
        return p

    # -- tables
    def _table(self, rows, cols, widths=None):
        t = self.doc.add_table(rows=rows, cols=cols)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        tblPr = t._tbl.tblPr
        lay = _child(tblPr, "tblLayout", _TBLPR_ORDER)
        lay.set(qn("w:type"), "fixed")
        if widths is None:
            widths = [1 / cols] * cols
        total = sum(widths)
        emus = [int(self.width * w / total) for w in widths]
        for row in t.rows:
            for cell, w in zip(row.cells, emus):
                cell.width = Emu(w)
        for i, col in enumerate(t.columns):
            col.width = Emu(emus[i])
        cell_margins(t)
        return t

    def _cell_text(self, cell, text, size=8.5, bold=False, align="left", color=None, font=None, valign="bottom"):
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        self._runs(p, str(text), size=size, color=color, font=font, bold_all=bold)
        p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "right": WD_ALIGN_PARAGRAPH.RIGHT,
                       "center": WD_ALIGN_PARAGRAPH.CENTER}[align]
        cell.vertical_alignment = (WD_CELL_VERTICAL_ALIGNMENT.TOP if valign == "top"
                                   else WD_CELL_VERTICAL_ALIGNMENT.BOTTOM)
        return p

    @staticmethod
    def _is_num(s):
        s = str(s).strip()
        return bool(re.match(r"^[(\-]?[$\u20AC\u00A3]?[\d][\d.,\s]*(?:%|x|k|m|bn|m\.)?\)?$", s)) or s in ("-", "n.m.", "\u043d/\u043f", "")

    def table(self, header, rows, widths=None, forecast_from=None, totals=(), subtotals=(), indent=(),
              highlight_col=None, bold_first=False, size=8.5, group_labels=True, row_rules=True, aligns=None,
              keep_together=True):
        """header: list of column labels. rows: list of lists of strings (use fmt()).
        forecast_from: index of the first forecast column (shaded, hairline before it).
        totals / subtotals: row indexes. indent: row indexes to indent. highlight_col: column index.
        aligns: list of 'left'/'right' per column; by default numeric columns go right, text columns left."""
        ncols = len(header)
        if aligns is None:
            aligns = ["left"] + ["right" if all(self._is_num(r[c]) for r in rows) else "left"
                                 for c in range(1, ncols)]
        extra = 1 if (forecast_from and group_labels) else 0
        t = self._table(len(rows) + 1 + extra, ncols, widths or [2.6] + [1] * (ncols - 1))
        if extra:
            top = t.rows[0].cells
            for c in range(ncols):
                cell_borders(top[c], top=None, bottom=None, left=None, right=None)
            if forecast_from > 1:
                a = top[1].merge(top[forecast_from - 1])
                self._cell_text(a, self.tx["actual"], size=size - 1, color=self.b.secondary, align="right")
            f = top[forecast_from].merge(top[ncols - 1])
            self._cell_text(f, self.tx["forecast"], size=size - 1, color=self.b.secondary, align="right")
            cell_fill(f, self.b.fill)
        hdr = t.rows[extra].cells
        for c, lab in enumerate(header):
            self._cell_text(hdr[c], lab, size=size, bold=True, align=aligns[c])
            cell_borders(hdr[c], bottom=(8, self.b.rule_dark))
        for r_i, row in enumerate(rows):
            cells = t.rows[r_i + 1 + extra].cells
            is_total = r_i in totals
            is_sub = r_i in subtotals
            for c, val in enumerate(row):
                txt = ("    " + str(val)) if (c == 0 and r_i in indent) else val
                bold = is_total or (c == 0 and bold_first and r_i not in indent)
                self._cell_text(cells[c], txt, size=size, bold=bold, align=aligns[c],
                                valign="top" if "left" in aligns[1:] else "bottom")
                if is_total or is_sub:
                    cell_borders(cells[c], top=(4, self.b.rule_dark))
                elif row_rules and r_i < len(rows) - 1:
                    cell_borders(cells[c], bottom=(2, self.b.rule_light))
        if forecast_from:
            for row in t.rows[extra:]:
                for c in range(forecast_from, ncols):
                    cell_fill(row.cells[c], self.b.fill)
                cell_borders(row.cells[forecast_from], left=(2, "#A6A6A6"))
        if highlight_col is not None:
            for i, row in enumerate(t.rows[extra:]):
                cell = row.cells[highlight_col]
                if i == 0:
                    cell_fill(cell, self.c.bright)
                    for r in cell.paragraphs[0].runs:
                        r.font.color.rgb = _rgb(self.c.on)
                else:
                    cell_fill(cell, self.b.light_accent)
        last = t.rows[-1].cells
        for c in range(ncols):
            cell_borders(last[c], bottom=(4, self.b.rule_dark) if self.look == "formal" else None)
        if self.brand.table_style != "open" or self.brand.table_header != "plain":
            style_table(t, self.brand, self.c, header_row=extra, skip_cols=(highlight_col,))
        for i, row in enumerate(t.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            if keep_together and len(t.rows) <= 30 and i < len(t.rows) - 1:
                for cell in row.cells:
                    for q in cell.paragraphs:
                        q.paragraph_format.keep_with_next = True
        self.spacer(4)
        return t

    # -- exhibits
    def exhibit(self, label, title, subtitle=None, table=None, image=None, source=None, notes=None,
                image_width=1.0):
        """label like 'Exhibit 3' or 'Table 2'. table: dict of kwargs for self.table. image: PNG path.
        Image exhibits sit in an unsplittable frame so title, chart and source never part across pages."""
        if image:
            frame = self._table(1, 1)
            cell_margins(frame, 0, 0, 0, 0)
            frame.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            where = frame.rows[0].cells[0]
        else:
            where = None
        self._para(label, size=8, bold=True, color=self.c.ink, after=1, before=8, keep=True, where=where)
        self._para(title, size=11, bold=True, after=1, keep=True, where=where)
        if subtitle:
            self._para(subtitle, size=8.5, color=self.b.secondary, after=4, keep=True, where=where)
        if image:
            pi = where.add_paragraph()
            pi.paragraph_format.space_after = Pt(2)
            pi.add_run().add_picture(image, width=int(self.width * image_width))
        if table:
            self.table(**table)
        if source:
            self._para(f"{self.tx['source']}: {source}", size=7.5, color=self.b.secondary, after=2 if notes else 10, where=where)
        if notes:
            for i, n in enumerate(notes, 1):
                self._para(f"{i}. {n}", size=7.5, color=self.b.secondary, after=1, where=where)
        if image or notes:
            self.spacer(6)

    # -- blocks
    def stat_block(self, stats, value_size=24, value_color=None):
        """stats: [(value, label, note)] - 3 or 4 items in a row, thin vertical dividers."""
        t = self._table(1, len(stats))
        for i, (val, lab, note) in enumerate(stats):
            cell = t.rows[0].cells[i]
            p = cell.paragraphs[0]
            self._runs(p, val, size=value_size, bold_all=True, color=value_color or self.c.big)
            p.paragraph_format.space_after = Pt(0)
            p2 = cell.add_paragraph()
            self._runs(p2, lab, size=9, bold_all=True)
            p2.paragraph_format.space_after = Pt(0)
            if note:
                p3 = cell.add_paragraph()
                self._runs(p3, note, size=8, color=self.b.secondary)
                p3.paragraph_format.space_after = Pt(0)
            if i > 0:
                cell_borders(cell, left=(4, "#BFBFBF"))
        cell_margins(t, top=60, bottom=60, left=140, right=140)
        self.spacer(8)
        return t

    def highlight(self, text, title=None):
        t = self._table(1, 1)
        cell = t.rows[0].cells[0]
        cell_fill(cell, self.c.tint)
        cell_borders(cell, left=(24, self.c.bright))
        p = cell.paragraphs[0]
        if title:
            self._runs(p, title, size=self.body_pt, bold_all=True)
            p = cell.add_paragraph()
        self._runs(p, text, size=self.body_pt)
        for q in cell.paragraphs:
            q.paragraph_format.space_after = Pt(2)
        cell_margins(t, top=90, bottom=90, left=180, right=140)
        self.spacer(8)
        return t

    def accent_bar(self, width_mm=22, height_mm=2.2, color=None, after=6):
        t = self.doc.add_table(rows=1, cols=1)
        t.autofit = False
        cell = t.rows[0].cells[0]
        cell.width = Mm(width_mm)
        t.columns[0].width = Mm(width_mm)
        row = t.rows[0]
        row.height = Mm(height_mm)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        cell_fill(cell, color or self.c.bright)
        cell.paragraphs[0].paragraph_format.space_after = Pt(0)
        _style_run(cell.paragraphs[0].add_run(), size=1)
        cell_margins(t, 0, 0, 0, 0)
        self.spacer(after)
        return t

    def key_values(self, pairs, cell=None, size=8.5, rules=True, width=None, split=None):
        """Label-value rows, into a table cell (sidebar) or the body. width in EMU (defaults to the text width).
        Edge margins are zero so labels line up with the text above and values end inside the container."""
        container = cell if cell is not None else self.doc
        width = int(width or self.width)
        t = container.add_table(rows=len(pairs), cols=2)
        t.autofit = False
        lay = _child(t._tbl.tblPr, "tblLayout", _TBLPR_ORDER)
        lay.set(qn("w:type"), "fixed")
        tw = _child(t._tbl.tblPr, "tblW", _TBLPR_ORDER)
        tw.set(qn("w:w"), str(int(width / 635)))
        tw.set(qn("w:type"), "dxa")
        ind = _child(t._tbl.tblPr, "tblInd", _TBLPR_ORDER)
        ind.set(qn("w:w"), "0")
        ind.set(qn("w:type"), "dxa")
        if split is None:
            lab = max(len(str(k)) for k, _ in pairs)
            val = max(len(str(v)) for _, v in pairs) * 1.12
            split = min(0.62, max(0.34, lab / (lab + val)))
        widths = [int(width * split), width - int(width * split)]
        for i, col in enumerate(t.columns):
            col.width = Emu(widths[i])
        for i, (k, v) in enumerate(pairs):
            a, b = t.rows[i].cells
            a.width, b.width = Emu(widths[0]), Emu(widths[1])
            self._cell_text(a, k, size=size, color=self.b.secondary)
            self._cell_text(b, v, size=size, bold=True, align="right")
            if rules and i < len(pairs) - 1:
                cell_borders(a, bottom=(2, "#D9D9D9"))
                cell_borders(b, bottom=(2, "#D9D9D9"))
        cell_margins(t, top=30, bottom=30, left=0, right=0)
        for row in t.rows:
            tcPr = row.cells[1]._tc.get_or_add_tcPr()
            mar = _child(tcPr, "tcMar", _TCPR_ORDER)
            e = OxmlElement("w:left")
            e.set(qn("w:w"), "60")
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        return t

    def memo_header(self, to, from_, date, subject, title=None):
        self.title(title or self.tx["memo"], size=20)
        tx = self.tx
        for lab, val in ((tx["to"], to), (tx["from"], from_), (tx["date"], date), (tx["subject"], subject)):
            p = self.doc.add_paragraph()
            p.paragraph_format.tab_stops.add_tab_stop(Mm(22))
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(f"{lab}\t")
            _style_run(r, bold=True, color=self.b.secondary, size=self.body_pt - 0.5)
            r = p.add_run(val)
            _style_run(r, bold=(lab == tx["subject"]))
        p = self.doc.add_paragraph()
        para_border(p, "bottom", 12, self.c.bright, 1)
        p.paragraph_format.space_after = Pt(10)

    def contents(self, entries, heading=None):
        heading = heading or self.tx["contents"]
        """entries: [(number, title, page)] - static. Use find_pages() on a first render to fill pages."""
        self.h2(heading) if not self.serif_headings else self._para(heading, size=15, bold=True, font=self.b.serif,
                                                                     after=10)
        for num, title, page in entries:
            p = self.doc.add_paragraph()
            p.paragraph_format.tab_stops.add_tab_stop(Mm(10))
            p.paragraph_format.tab_stops.add_tab_stop(self.width, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(f"{num}\t")
            _style_run(r, color=self.b.accent, bold=True)
            p.add_run(f"{title}\t{page}")

    # -- covers and first pages
    def cover_strategy(self, company, title, answer, date, prepared_for=""):
        s = self.doc.sections[0]
        s.different_first_page_header_footer = True
        self._para(company.upper(), size=9, bold=True, color=self.b.secondary, after=40)
        self.accent_bar(28, 3, after=14)
        self._para(title, size=38, bold=True, font=self.b.serif, after=18).paragraph_format.line_spacing = 1.0
        self._para(answer, size=14, font=self.b.serif, color=self.b.secondary, after=200)
        p = self._para(date, size=10, bold=True, after=2)
        if prepared_for:
            self._para(prepared_for, size=9, color=self.b.secondary)
        self.page_break()

    def cover_advisory(self, title, company, prepared_for, date):
        s = self.doc.sections[0]
        s.different_first_page_header_footer = True
        self._para(company, size=10, bold=True, color=self.b.secondary, after=150)
        p = self._para(title, size=28, bold=True, after=8)
        p.paragraph_format.line_spacing = 1.05
        p = self.doc.add_paragraph()
        para_border(p, "bottom", 18, self.c.bright, 1)
        p.paragraph_format.space_after = Pt(14)
        self._para(prepared_for, size=11, after=2)
        self._para(date, size=11, color=self.b.secondary, after=0)
        self.page_break()

    def research_first_page(self, company, descriptor, headline, paragraphs, sidebar, author_line=""):
        """paragraphs: ['**Lead-in.** text', ...]; sidebar: [(section title, [(label, value), ...])]."""
        t = self._table(1, 2, [68, 32])
        main, side = t.rows[0].cells
        cell_fill(side, self.c.tint)
        cell_margins(t, top=60, bottom=60, left=140, right=140)
        side_inner = int(self.width * 32 / 100) - (140 + 140) * 635
        p = main.paragraphs[0]
        self._runs(p, company, size=18, bold_all=True, font=self.b.font)
        p.paragraph_format.space_after = Pt(0)
        q = main.add_paragraph()
        self._runs(q, descriptor, size=9, color=self.b.secondary)
        q.paragraph_format.space_after = Pt(8)
        para_border(q, "bottom", 4, self.b.rule_dark, 4)
        q = main.add_paragraph()
        self._runs(q, headline, size=14, bold_all=True, color=self.b.accent)
        q.paragraph_format.space_after = Pt(8)
        q.paragraph_format.line_spacing = 1.1
        for para in paragraphs:
            q = main.add_paragraph()
            self._runs(q, para, size=self.body_pt)
            q.paragraph_format.space_after = Pt(5)
        first = True
        for sec_title, pairs in sidebar:
            q = side.paragraphs[0] if first else side.add_paragraph()
            first = False
            self._runs(q, sec_title, size=8.5, bold_all=True, color=self.b.accent)
            q.paragraph_format.space_before = Pt(4)
            q.paragraph_format.space_after = Pt(2)
            self.key_values(pairs, cell=side, size=8, width=side_inner)
        if author_line:
            q = side.add_paragraph()
            q.paragraph_format.space_before = Pt(8)
            self._runs(q, author_line, size=7.5, color=self.b.secondary)
        self.spacer(6)

    # -- layout containers
    def columns(self, widths=(68, 32), fills=(None, None), margins=(0, 140)):
        """A borderless two-or-more-column frame. Returns the cells; fill them with `with d.into(cell):`."""
        t = self._table(1, len(widths), list(widths))
        cell_margins(t, top=0, bottom=0, left=margins[0], right=margins[1])
        for c, f in zip(t.rows[0].cells, fills):
            if f:
                cell_fill(c, f)
        self._col_widths = [int(self.width * w / sum(widths)) for w in widths]
        self.spacer(4)
        return t.rows[0].cells

    def into(self, cell, width=None):
        """Context manager: everything written inside goes into `cell` (charts, tables, text, blocks)."""
        doc = self
        if width is None:
            cells = list(cell._tc.getparent())
            idx = [c for c in cells if c.tag == qn("w:tc")].index(cell._tc)
            width = getattr(self, "_col_widths", [self.width])[idx] - 2 * 140 * 635

        class _Proxy:
            def __init__(self, real):
                self.real, self.used = real, False

            def add_paragraph(self, text="", style=None):
                if not self.used and len(cell.paragraphs) == 1 and not cell.paragraphs[0].text:
                    self.used = True
                    p = cell.paragraphs[0]
                    if style:
                        p.style = style
                    if text:
                        p.add_run(text)
                    return p
                self.used = True
                return cell.add_paragraph(text, style)

            def add_table(self, rows, cols):
                self.used = True
                return cell.add_table(rows, cols)

            def __getattr__(self, name):
                return getattr(self.real, name)

        class _Ctx:
            def __enter__(self_):
                self_.saved = (doc.doc, doc.width)
                doc.doc, doc.width = _Proxy(doc.doc), int(width)
                return doc

            def __exit__(self_, *a):
                doc.doc, doc.width = self_.saved
        return _Ctx()

    # -- blocks for the newer looks
    def cover_brand(self, title, subtitle="", label=None, footer=None, accent_words=None):
        """Brand cover on its own page. With cover 'dark' in the brand profile: a full-page image or the brand's
        dark color behind white text, the first words of the title in the brand color (accent_words: how many;
        by default the first line). With cover 'white': a typographic white cover. title may hold a line break."""
        _build_cover(self.doc, self.brand, self.c, title, subtitle, label, footer, self.lang, accent_words)
        self.doc.sections[0].different_first_page_header_footer = True
        self.page_break()

    def masthead(self, title, subtitle="", label=None, size=30):
        """Typographic top of a one-page document (teaser, brief): small colored label, big title, a line of
        description and a thick rule in the bright color. No filled block."""
        if label:
            p = self._para("", after=4)
            r = p.add_run(label.upper())
            _style_run(r, size=8.5, bold=True, color=self.c.ink)
            _tracking(r, 30)
        font = self.b.serif if self.serif_headings else (self.b.heading_font if self.lang == "en" else self.b.font)
        p = self._para(title, size=size, bold=font != self.b.heading_font, font=font, after=4)
        p.paragraph_format.line_spacing = 1.0
        if subtitle:
            self._para(subtitle, size=12, color=self.b.secondary, after=6)
        p = self._para("", after=12)
        para_border(p, "bottom", 36, self.c.bright, 1)
        return p

    def cover_showcase(self, project, descriptor, lines, label=None, kind=None, facts=None):
        """Cover of an information memorandum, annual report or media kit: document kind as a small colored
        label, the name large in the serif, a line of description, a thick bright rule, up to four key facts,
        then date and contact lines and a confidentiality label at the foot. White page, no filled block."""
        self.doc.sections[0].different_first_page_header_footer = True
        self.spacer(48)
        if kind:
            p = self._para("", after=10)
            r = p.add_run(kind.upper())
            _style_run(r, size=9, bold=True, color=self.c.ink)
            _tracking(r, 40)
        p = self._para(project, size=48, bold=True, font=self.b.serif, after=6)
        p.paragraph_format.line_spacing = 0.95
        self._para(descriptor, size=15, color=self.b.secondary, after=14).paragraph_format.line_spacing = 1.15
        p = self._para("", after=18)
        para_border(p, "bottom", 48, self.c.bright, 1)
        if facts:
            t = self._table(1, len(facts))
            cell_margins(t, top=0, bottom=0, left=0, right=200)
            for cell, (val, lab) in zip(t.rows[0].cells, facts):
                self._para(val, size=22, bold=True, color=self.c.big, after=0, where=cell)
                self._para(lab, size=8.5, color=self.b.secondary, after=0, where=cell)
            self.spacer(6)
        self._para("", after=150 if facts else 230)
        for ln in lines:
            self._para(ln, size=11, after=2)
        if label:
            self._para(label, size=8.5, bold=True, color=self.b.secondary, before=24)
        self.page_break()

    def cover_im(self, project, descriptor, lines, label=None, facts=None):
        """Information memorandum cover (see cover_showcase)."""
        kind = "Информационный меморандум" if self.lang == "ru" else "Information memorandum"
        return self.cover_showcase(project, descriptor, lines, label=label, kind=kind, facts=facts)

    # -- blocks for working documents: specs, guides, runbooks
    def meta_table(self, pairs):
        """Header grid of a working document: [(label, value)] such as owner, status, version, updated,
        reviewers. A bright rule on top; the status value sits on the tint."""
        t = self._table(1, len(pairs))
        cell_margins(t, top=70, bottom=70, left=100, right=100)
        for cell, (lab, val) in zip(t.rows[0].cells, pairs):
            cell_borders(cell, top=(24, self.c.bright), bottom=(4, self.b.rule_light))
            p = self._para("", after=1, where=cell)
            r = p.add_run(lab.upper())
            _style_run(r, size=7, bold=True, color=self.b.secondary)
            _tracking(r, 15)
            is_status = lab.lower() in ("status", "статус")
            self._para(val, size=9.5, bold=True, color=self.c.ink if is_status else None, after=0, where=cell)
            if is_status:
                cell_fill(cell, self.c.tint)
        self.spacer(10)
        return t

    def steps(self, items, start=1):
        """Numbered steps of a procedure: [(title, text)] or [(title, text, [bullets])]. Big step numbers in the
        document color, hairlines between steps, each step kept on one page."""
        t = self._table(len(items), 2, [11, 89])
        cell_margins(t, top=80, bottom=80, left=0, right=120)
        for i, it in enumerate(items):
            title, text = it[0], it[1]
            extra = it[2] if len(it) > 2 else []
            a, b = t.rows[i].cells
            self._cell_text(a, str(start + i), size=20, bold=True, color=self.c.big, valign="top")
            self._para(title, size=self.body_pt + 1, bold=True, after=2, where=b)
            if text:
                self._para(text, size=self.body_pt, after=2, where=b)
            for x in extra:
                q = self._para("", after=1, where=b)
                q.paragraph_format.left_indent = Mm(4)
                q.paragraph_format.first_line_indent = Mm(-4)
                r = q.add_run("\u2022\t")
                _style_run(r, color=self.c.ink)
                q.paragraph_format.tab_stops.add_tab_stop(Mm(4))
                self._runs(q, x, size=self.body_pt)
            b.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            if i < len(items) - 1:
                cell_borders(a, bottom=(2, self.b.rule_light))
                cell_borders(b, bottom=(2, self.b.rule_light))
            row = t.rows[i]._tr.get_or_add_trPr()
            row.append(OxmlElement("w:cantSplit"))
        self.spacer(8)
        return t

    def checklist(self, items, done=()):
        """Check items with empty squares; indexes in done get a filled square."""
        for i, it in enumerate(items):
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Mm(6)
            p.paragraph_format.first_line_indent = Mm(-6)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(6))
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(("\u25A0" if i in done else "\u25A1") + "\t")
            _style_run(r, size=self.body_pt + 1, color=self.c.ink)
            self._runs(p, it)

    def callout(self, text, kind="note", title=None):
        """A note or a warning box: tint fill, thick bar on the left, a small run-in label.
        kind 'note' uses the document color; 'warning' uses the brand's second color."""
        col = self.c
        if kind == "warning":
            col = DocColor(self.brand.warm(avoid=self.c.bright), self.b.text)
        t = self._table(1, 1)
        cell = t.rows[0].cells[0]
        cell_fill(cell, col.tint)
        cell_borders(cell, left=(36, col.bright))
        p = cell.paragraphs[0]
        r = p.add_run((title or self.tx["warning" if kind == "warning" else "note"]).upper() + "  ")
        _style_run(r, size=self.body_pt - 1.5, bold=True, color=col.ink)
        _tracking(r, 15)
        self._runs(p, text, size=self.body_pt)
        p.paragraph_format.space_after = Pt(0)
        cell_margins(t, top=90, bottom=90, left=180, right=140)
        self.spacer(8)
        return t

    def code(self, text, size=8.5, font="Consolas"):
        """Commands or code in a monospace box on a light fill. Lines are kept as written."""
        t = self._table(1, 1)
        cell = t.rows[0].cells[0]
        cell_fill(cell, "#F4F5F7")
        cell_margins(t, top=80, bottom=80, left=160, right=140)
        first = True
        for ln in text.strip("\n").split("\n"):
            p = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            r = p.add_run(ln if ln else " ")
            _style_run(r, font=font, size=size, color=self.b.text)
        self.spacer(8)
        return t

    def highlights(self, items, number_size=26):
        """Investment highlights: [(big number, bold claim, support)]. Number column in the accent color."""
        t = self._table(len(items), 2, [26, 74])
        cell_margins(t, top=90, bottom=90, left=0, right=140)
        for i, (num, claim, support) in enumerate(items):
            a, b = t.rows[i].cells
            self._cell_text(a, num, size=number_size, bold=True, color=self.c.big, valign="top")
            p = b.paragraphs[0]
            self._runs(p, f"**{claim}** {support}", size=self.body_pt)
            b.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            if i < len(items) - 1:
                cell_borders(a, bottom=(2, self.b.rule_light))
                cell_borders(b, bottom=(2, self.b.rule_light))
        self.spacer(8)
        return t

    def section_opener(self, number, title, lead=None, page_break=True):
        """IM section opener: a large light-accent number beside the section title."""
        if page_break:
            self.page_break()
        t = self._table(1, 2, [16, 84])
        cell_margins(t, top=0, bottom=0, left=0, right=120)
        a, b = t.rows[0].cells
        self._cell_text(a, number, size=54, bold=True, color=self.c.soft, valign="top",
                        font=self.b.serif if self.serif_headings else None)
        p = b.paragraphs[0]
        self._runs(p, title, size=21, bold_all=True, font=self.b.serif if self.serif_headings else None)
        b.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
        if lead:
            q = b.add_paragraph()
            self._runs(q, lead, size=self.body_pt + 1, color=self.b.secondary)
        para_border(self.spacer(2), "bottom", 10, self.c.bright, 1)
        self.spacer(6)

    def kpi_stack(self, stats, size=22):
        """Vertical stack of big numbers with labels (teaser side column)."""
        for val, lab in stats:
            self._para(val, size=size, bold=True, color=self.c.big, after=0)
            p = self._para(lab, size=8.5, color=self.b.secondary, after=8)
            para_border(p, "bottom", 2, "#BFBFBF", 4)

    def label(self, text, color=None):
        """Small uppercase run-in label above a text block (teaser, case study)."""
        return self._para(text.upper(), size=8, bold=True, color=color or self.b.accent, after=1, before=6, keep=True)

    def item_band(self, number, title, purpose):
        """Board pack: full-width light grey band 'Item 3 | Title | For decision'."""
        t = self._table(1, 3, [12, 64, 24])
        cell_margins(t, top=80, bottom=80, left=120, right=120)
        for c in t.rows[0].cells:
            cell_fill(c, self.c.tint)
        a, b, c = t.rows[0].cells
        cell_borders(a, left=(24, self.c.bright))
        self._cell_text(a, number, size=10, bold=True, color=self.b.accent)
        self._cell_text(b, title, size=12, bold=True)
        self._cell_text(c, purpose, size=9, bold=True, align="right", color=self.b.secondary)
        self.spacer(6)

    def decision_box(self, items):
        """Business case: a boxed grid of [(label, value)] at the top of page 1."""
        t = self._table(1, len(items))
        cell_margins(t, top=100, bottom=100, left=140, right=140)
        for i, (lab, val) in enumerate(items):
            c = t.rows[0].cells[i]
            cell_fill(c, self.c.tint)
            cell_borders(c, top=(24, self.c.bright))
            self._para(lab, size=8, bold=True, color=self.b.secondary, after=2, where=c)
            self._para(val, size=14, bold=True, after=0, where=c)
        self.spacer(10)
        return t

    def quote(self, text, who):
        """A client quote: larger text beside an accent bar, attribution below. No curly quotes."""
        t = self._table(1, 1)
        cell = t.rows[0].cells[0]
        cell_borders(cell, left=(24, self.c.bright))
        cell_margins(t, top=60, bottom=60, left=220, right=140)
        self._para(text, size=13, color=self.b.text, after=4, where=cell)
        self._para(who, size=8.5, bold=True, color=self.b.secondary, after=0, where=cell)
        self.spacer(8)

    def cover_insight(self, title, stat, stat_text, subtitle, date):
        """Insight report cover: the headline statistic carries the cover."""
        self.doc.sections[0].different_first_page_header_footer = True
        self._para(self.b.company.upper() if self.b.company else "", size=9, bold=True, color=self.b.secondary,
                   after=70)
        self._para(stat, size=96, bold=True, color=self.c.big, after=0).paragraph_format.line_spacing = 0.9
        self._para(stat_text, size=16, after=40)
        p = self._para(title, size=30, bold=True, after=8, font=self.b.serif)
        p.paragraph_format.line_spacing = 1.05
        self._para(subtitle, size=12, color=self.b.secondary, after=120)
        self._para(date, size=10, bold=True)
        self.page_break()

    def chapter_opener(self, number, title, stat=None, stat_text=None, footer=None):
        """Insight report chapter opener: small chapter number, big title, one statistic. With footer (the
        report title), the chapter starts a new section whose footer reads 'Report | 01 Chapter'."""
        if footer:
            sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
            sec.footer.is_linked_to_previous = False
            sec.different_first_page_header_footer = False
            for p in sec.footer.paragraphs:
                for r in list(p.runs):
                    r._r.getparent().remove(r._r)
                for f in p._p.findall(qn("w:fldSimple")):
                    p._p.remove(f)
            self.header_footer(footer_left=f"{footer} | {number} {title}")
        else:
            self.page_break()
        self._para(number, size=11, bold=True, color=self.c.ink, after=2)
        self._para(title, size=24, bold=True, after=14, font=self.b.serif if self.serif_headings else None)
        if stat:
            self._para(stat, size=48, bold=True, color=self.c.big, after=0)
            self._para(stat_text, size=12, color=self.b.secondary, after=14)

    # -- header and footer
    def header_footer(self, header_left="", header_right="", footer_left="", page_numbers=True, where="footer"):
        s = self.doc.sections[-1]
        right_tab = self.width

        def line(container, left, right, numbers):
            p = container.paragraphs[0]
            p.paragraph_format.tab_stops.add_tab_stop(right_tab, WD_TAB_ALIGNMENT.RIGHT)
            r = p.add_run(left)
            _style_run(r, size=7.5, color=self.b.secondary)
            if right or numbers:
                r = p.add_run("\t" + right + ("   " if (right and numbers) else ""))
                _style_run(r, size=7.5, color=self.b.secondary)
            if numbers:
                fld = _field(p, "PAGE")
                for rr in fld.findall(qn("w:r")):
                    rpr = OxmlElement("w:rPr")
                    sz = OxmlElement("w:sz")
                    sz.set(qn("w:val"), "15")
                    rpr.append(sz)
                    col = OxmlElement("w:color")
                    col.set(qn("w:val"), self.b.secondary.lstrip("#"))
                    rpr.append(col)
                    rr.insert(0, rpr)

        logo = self.b.logo if (self.b.logo and os.path.exists(self.b.logo)) else None
        logo_here = logo and not str(self.b.logo_position).lower().startswith(("cover", "none", "обложк", "нет"))
        if header_left or header_right or logo_here:
            line(s.header, header_left, header_right, page_numbers and where == "header")
            if logo_here:
                p = s.header.paragraphs[0]
                if not header_right:
                    p.add_run("\t")
                p.add_run("  ").add_picture(logo, height=Mm(6))
        line(s.footer, footer_left, "", page_numbers and where == "footer")

    def save(self, path):
        self.doc.save(path)
        return path


# ---------------------------------------------------------------- charts


# ---------------------------------------------------------------- brand elements shared by new and polished files

def style_table(t, brand, color=None, header_row=0, skip_cols=()):
    """Apply the brand's table elements to a python-docx table: grid borders and a header fill (grey, dark with
    white text, or the tint of the document color). Used by Doc.table() and by polish_docx()."""
    color = color or brand.doc_color()
    grid = brand.table_style == "grid"
    fill, font = {"grey": ("#EDEDED", brand.text), "dark": (brand.dark, "#FFFFFF"),
                  "tint": (color.tint, brand.text)}.get(brand.table_header, (None, None))
    line = "#BFBFBF"
    for r_i, row in enumerate(t.rows):
        for c_i, cell in enumerate(row.cells):
            if grid:
                cell_borders(cell, top=(4, line), bottom=(4, line), left=(4, line), right=(4, line))
            if r_i == header_row and fill and c_i not in skip_cols:
                cell_fill(cell, fill)
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.font.color.rgb = _rgb(font)
                        r.font.bold = True
    return t


def _anchor_picture(run, image_path, width, height):
    """Add a picture to run as a full-page background: anchored to the page corner, behind the text."""
    from docx.oxml import parse_xml
    run.add_picture(image_path, width=width, height=height)
    inline = run._r.xpath(".//wp:inline")[-1]
    extent = inline.find(qn("wp:extent"))
    docpr = inline.find(qn("wp:docPr"))
    graphic = inline.find(qn("a:graphic"))
    cnv = inline.find(qn("wp:cNvGraphicFramePr"))
    anchor = parse_xml(
        '<wp:anchor %s distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" '
        'locked="1" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV></wp:anchor>'
        % 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"')
    anchor.append(extent)
    anchor.append(parse_xml('<wp:effectExtent xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/'
                            'wordprocessingDrawing" l="0" t="0" r="0" b="0"/>'))
    anchor.append(parse_xml('<wp:wrapNone xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/'
                            'wordprocessingDrawing"/>'))
    anchor.append(docpr)
    anchor.append(cnv if cnv is not None else parse_xml(
        '<wp:cNvGraphicFramePr xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/>'))
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


def _cover_image(brand, page_w_mm, page_h_mm):
    """The cover background as a PNG or JPEG sized to the page: the brand's cover image cropped to fill, or a
    plain field of the brand's dark color."""
    from PIL import Image
    out = os.path.join(tempfile.mkdtemp(prefix="cover_"), "cover.jpg")
    ratio = page_w_mm / page_h_mm
    if brand.cover_image and os.path.exists(brand.cover_image):
        im = Image.open(brand.cover_image).convert("RGB")
        w, h = im.size
        if w / h > ratio:
            nw = int(h * ratio)
            im = im.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
        else:
            nh = int(w / ratio)
            im = im.crop((0, (h - nh) // 2, w, (h - nh) // 2 + nh))
    else:
        im = Image.new("RGB", (int(page_w_mm * 4), int(page_h_mm * 4)), brand.dark)
    im.save(out, quality=90)
    return out


def _build_cover(document, brand, color, title, subtitle="", label=None, footer=None, lang="en", accent_words=None):
    """Append a cover to document (python-docx Document). Returns the list of body elements added."""
    body = document.element.body
    n_before = len([el for el in body if el.tag != qn("w:sectPr")])
    sec = document.sections[-1]
    pw, ph = sec.page_width, sec.page_height
    dark = brand.cover == "dark"
    white_text = "#FFFFFF" if dark else brand.text
    head_font = brand.heading_font if lang == "en" else brand.font

    def para(text="", size=10, bold=False, col=None, font=None, before_pt=0, after_pt=0):
        p = document.add_paragraph()
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before_pt), Pt(after_pt)
        p.paragraph_format.line_spacing = 1.0
        if text:
            r = p.add_run(text)
            _style_run(r, font=font or brand.font, size=size, bold=bold, color=col)
        return p

    first = para(after_pt=0)
    if dark:
        _anchor_picture(first.add_run(), _cover_image(brand, pw.mm, ph.mm), pw, ph)
    if label:
        lp = para(label.upper(), size=10, bold=True, col=white_text, after_pt=4)
        _tracking(lp.runs[0], 20)
        rule = para(after_pt=0)
        r = rule.add_run(" " * 3)
        _style_run(r, size=4)
        para_border(rule, "bottom", 18, color.bright if not dark else brand.accent, 0)
        rule.paragraph_format.right_indent = sec.page_width - sec.left_margin - sec.right_margin - Mm(16)
    lines = title.split("\n")
    n_accent = accent_words if accent_words is not None else None
    for i, ln in enumerate(lines):
        p = para(before_pt=150 if i == 0 else 0, after_pt=2)
        if i == 0 and n_accent is None:
            r = p.add_run(ln)
            _style_run(r, font=head_font, size=40, bold=lang != "en",
                       color=brand.accent if dark else color.ink)
        else:
            words = ln.split(" ")
            k = n_accent if (i == 0 and n_accent) else 0
            if k:
                r = p.add_run(" ".join(words[:k]) + " ")
                _style_run(r, font=head_font, size=40, bold=lang != "en", color=brand.accent if dark else color.ink)
            r = p.add_run(" ".join(words[k:]))
            _style_run(r, font=head_font, size=40, bold=lang != "en", color=white_text)
    if subtitle:
        para(subtitle, size=14, col="#D0D0D0" if dark else brand.secondary, before_pt=10)
    if not dark:
        rp = para(before_pt=14)
        para_border(rp, "bottom", 36, color.bright, 1)
    if footer:
        para(footer, size=10, col="#BFBFBF" if dark else brand.secondary, before_pt=300 if dark else 280)
    return [el for el in body if el.tag != qn("w:sectPr")][n_before:]


def _move_to_start(document, elements):
    body = document.element.body
    for i, el in enumerate(elements):
        body.remove(el)
        body.insert(i, el)


def _cover_section_break(document, elements, restart_numbering=True):
    """End the cover with a section break, so the cover has no header or footer and the document's own pages
    keep theirs, numbered from 1."""
    import copy as _copy
    body = document.element.body
    main = body.find(qn("w:sectPr"))
    sect = _copy.deepcopy(main)
    for ref in sect.findall(qn("w:headerReference")) + sect.findall(qn("w:footerReference")):
        sect.remove(ref)
    tp = sect.find(qn("w:titlePg"))
    if tp is not None:
        sect.remove(tp)
    last = elements[-1]
    ppr = last.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        last.insert(0, ppr)
    ppr.append(sect)
    if restart_numbering:
        pg = main.find(qn("w:pgNumType"))
        if pg is None:
            pg = OxmlElement("w:pgNumType")
            cols = main.find(qn("w:cols"))
            (cols.addprevious(pg) if cols is not None else main.append(pg))
        pg.set(qn("w:start"), "1")


def doc_paragraphs(document, tables=True):
    """Every paragraph of a document in reading order, body text and table cells, for review and edits:
    [(index, where, style, text, paragraph)]."""
    from docx.text.paragraph import Paragraph
    out = []
    for el in document.element.body.iterchildren():
        if el.tag == qn("w:p"):
            p = Paragraph(el, document._body)
            out.append((len(out), "body", p.style.name if p.style is not None else "", p.text, p))
        elif el.tag == qn("w:tbl") and tables:
            for tc_p in el.iter(qn("w:p")):
                p = Paragraph(tc_p, document._body)
                if p.text.strip():
                    out.append((len(out), "table", p.style.name if p.style is not None else "", p.text, p))
    return out


def rewrite_paragraph(p, text):
    """Replace a paragraph's text and keep its look: font, size and color come from its first plain run (or the
    first run). **bold** spans in text become bold runs, everything else is not bold."""
    import copy as _copy
    runs = p.runs
    base = next((r for r in runs if not r.bold and r.text.strip()), runs[0] if runs else None)
    rpr = _copy.deepcopy(base._r.rPr) if base is not None and base._r.rPr is not None else None
    for r in runs:
        r._r.getparent().remove(r._r)
    for i, part in enumerate(re.split(r"\*\*", text)):
        if not part:
            continue
        r = p.add_run(part)
        if rpr is not None:
            r._r.insert(0, _copy.deepcopy(rpr))
        r.font.bold = bool(i % 2)
    return p


def delete_paragraph(p):
    el = p._element
    el.getparent().remove(el)



def compare_docs(src, out):
    """Polish-mode check: which numbers of the source are missing from the result, and what share of the source's
    words sits in paragraphs left unchanged. Returns dict(missing=[...], kept_share=0.0-1.0, words=(src, out))."""
    import docx as _docx
    import difflib

    def paras(path):
        d = _docx.Document(path)
        return [t for _, _, _, t, _ in doc_paragraphs(d) if t.strip()]

    a, b = paras(src), paras(out)
    num = re.compile(r"\d[\d,\s ]*(?:[.,]\d+)?")

    def nums(ps):
        return {re.sub(r"[\s ,]", "", m.group()).rstrip(".") for p in ps for m in num.finditer(p)}
    missing = sorted(nums(a) - nums(b), key=lambda x: (len(x), x))
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    same = sum(len(a[i].split()) for blk in sm.get_matching_blocks() for i in range(blk.a, blk.a + blk.size))
    wa = sum(len(p.split()) for p in a) or 1
    return {"missing": missing, "kept_share": round(same / wa, 2),
            "words": (wa, sum(len(p.split()) for p in b))}


def polish_docx(src, out, brand=None, cover=None, color=None, fonts=True, headings=True, tables=True, lang="en"):
    """Polish mode for Word files: apply the brand to an existing document in place and keep everything else
    (structure, text, images, charts, numbering). Text edits are made separately with doc_paragraphs(),
    rewrite_paragraph() and delete_paragraph().
    cover: dict(title=..., subtitle=..., label=..., footer=..., accent_words=...) to add a brand cover in front,
    in its own section with no header and page numbers restarting at 1. Returns (out, report lines)."""
    import docx as _docx
    brand = brand or Brand()
    col = brand.doc_color(color)
    d = _docx.Document(src)
    report = []
    if fonts:
        n = 0
        for st in d.styles:
            try:
                f = st.font
            except AttributeError:
                continue
            if f is None:
                continue
            target = brand.heading_font if st.name in ("Title",) else brand.font
            if f.name and f.name != target:
                _clean_fonts(st.element.get_or_add_rPr(), target)
                n += 1
        for _, _, _, _, p in doc_paragraphs(d):
            for r in p.runs:
                if r.font.name and r.font.name not in (brand.font, brand.heading_font, brand.serif):
                    _clean_fonts(r._r.get_or_add_rPr(), brand.font)
                    n += 1
        if n:
            report.append(f"fonts set to {brand.font} in {n} styles and runs")
    if headings:
        # Heading rules are found by their look, not by style name: a bottom border on a paragraph that is dark
        # and at least 0.75 pt. Light hairlines (contents rows, separators) stay as they are.
        rule_col = {"dark": brand.dark, "none": None}.get(brand.heading_rule, col.bright)
        n = 0
        for _, where, style, text, p in doc_paragraphs(d, tables=False):
            ppr = p._p.pPr
            bdr = ppr.find(qn("w:pBdr")) if ppr is not None else None
            if bdr is None and p.style is not None and p.style.element.pPr is not None:
                bdr = p.style.element.pPr.find(qn("w:pBdr"))
                if bdr is not None:
                    import copy as _copy
                    bdr = _copy.deepcopy(bdr)
                    p._p.get_or_add_pPr().append(bdr)
            bottom = bdr.find(qn("w:bottom")) if bdr is not None else None
            if bottom is None:
                continue
            c = bottom.get(qn("w:color")) or "000000"
            sz = int(bottom.get(qn("w:sz")) or 4)
            if c.lower() == "auto":
                c = "000000"
            if sz < 6 or _lum("#" + c) > 0.15:
                continue
            if rule_col is None:
                bdr.remove(bottom)
            else:
                bottom.set(qn("w:color"), rule_col.lstrip("#").upper())
                bottom.set(qn("w:sz"), str(max(sz, 10)))
            n += 1
        if n:
            report.append(f"{n} heading rules recolored to {rule_col or 'none'}")
    if tables:
        n = 0
        for t in d.tables:
            if len(t.rows) < 2 or len(t.columns) < 2:
                continue
            if t._tbl.xpath(".//w:drawing"):
                continue
            style_table(t, brand, col)
            n += 1
        if n and (brand.table_style != "open" or brand.table_header != "plain"):
            report.append(f"{n} tables restyled: {brand.table_style}, header {brand.table_header}")
    if cover:
        els = _build_cover(d, brand, col, cover.get("title", ""), cover.get("subtitle", ""), cover.get("label"),
                           cover.get("footer"), lang, cover.get("accent_words"))
        _move_to_start(d, els)
        _cover_section_break(d, els)
        report.append(f"{brand.cover} brand cover added in front, page numbers restart at 1")
    d.save(out)
    return out, report


class Charts:
    """Charts as 300 dpi PNG: direct labels, no gridlines, no legend box where labels fit on the marks.
    color: the document's color (hex, family name or number; by default the brand's main color).
    mode: 'colorful' (default; the document color plus the brand palette for several series) or 'focused'
    (greys with one highlight, the strict consulting style). The brand profile sets the default mode."""

    GREY, GREY_LIGHT = "#9A9A9A", "#C9C9C9"

    def __init__(self, brand=None, width_in=6.3, outdir=None, lang="en", color=None, mode=None):
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib import font_manager
        self.plt = plt
        self.b = brand or Brand()
        self.c = self.b.doc_color(color)
        self.mode = mode or ("focused" if str(self.b.charts).startswith(("focus", "один")) else "colorful")
        self.lang = lang
        self.tx = LABELS[lang]
        self.w = width_in
        self.outdir = outdir or tempfile.mkdtemp(prefix="charts_")
        names = {f.name for f in font_manager.fontManager.ttflist}
        family = next((f for f in (self.b.font, "Liberation Sans", "Arial", "DejaVu Sans") if f in names), "DejaVu Sans")
        plt.rcParams.update({"font.family": family, "font.size": 8, "axes.edgecolor": "#8C8C8C",
                             "axes.labelcolor": self.b.secondary, "xtick.color": self.b.secondary,
                             "ytick.color": self.b.secondary, "svg.fonttype": "none", "hatch.linewidth": 0.6})
        self._n = 0

    # -- colors
    @property
    def colorful(self):
        return self.mode == "colorful"

    def series_colors(self, n):
        """Colors for n series: the document color first, then the rest of the palette (focused: greys)."""
        if not self.colorful:
            return ([self.c.bright, "#595959", self.GREY, self.GREY_LIGHT, "#E0E0E0"] * 3)[:n]
        rest = [c for c in self.b.colors() if c != self.c.bright]
        cols = [self.c.bright] + rest
        while len(cols) < n:
            cols += [_mix(c, "#FFFFFF", 0.55) for c in cols[:n - len(cols)]]
        return [DocColor(c, self.b.text).line if contrast(c) < 2.0 else c for c in cols[:n]]

    def _base(self, any_highlight):
        """Color of the ordinary bars: soft document color next to a highlight in colorful mode, grey in
        focused mode."""
        if self.colorful:
            return self.c.soft if any_highlight else self.c.bright
        return self.GREY

    def _fig(self, h_ratio=0.5):
        fig, ax = self.plt.subplots(figsize=(self.w, self.w * h_ratio), dpi=300)
        for s in ("top", "right", "left"):
            ax.spines[s].set_visible(False)
        ax.spines["bottom"].set_linewidth(0.6)
        ax.tick_params(length=0)
        return fig, ax

    def _save(self, fig, name):
        self._n += 1
        path = os.path.join(self.outdir, f"{self._n:02d}_{name}.png")
        fig.tight_layout(pad=0.4)
        fig.savefig(path, dpi=300, facecolor="white")
        self.plt.close(fig)
        return path

    def _legend(self, ax, names, colors, below=False):
        """A one-line legend above (or below) the plot: small squares and names, no box."""
        from matplotlib.patches import Patch
        handles = [Patch(facecolor=c, edgecolor="none", label=n) for n, c in zip(names, colors)]
        kw = dict(loc="upper left", bbox_to_anchor=(0, -0.01)) if below else dict(loc="lower left",
                                                                                   bbox_to_anchor=(0, 1.0))
        ax.legend(handles=handles, frameon=False, ncol=len(names), fontsize=7.5, handlelength=0.9, handleheight=0.9,
                  handletextpad=0.4, columnspacing=1.4, borderaxespad=0.2, **kw)

    # -- charts
    def column(self, labels, values, highlight=None, forecast_from=None, fmt_fn=None, h_ratio=0.42, name="column"):
        """Vertical columns over time. highlight: index or list of indexes. forecast_from: index where the
        forecast starts (lighter columns behind a dotted divider)."""
        fmt_fn = fmt_fn or (lambda v: _num(v, 0, self.lang))
        hl = set([highlight] if isinstance(highlight, int) else (highlight or []))
        fig, ax = self._fig(h_ratio)
        base = self._base(bool(hl))
        colors = [self.c.bright if i in hl else base for i in range(len(values))]
        bars = ax.bar(range(len(values)), values, color=colors, width=0.62)
        top = max(values)
        if forecast_from is not None:
            for i, bar in enumerate(bars):
                if i >= forecast_from:
                    bar.set_facecolor(_mix(colors[i], "#FFFFFF", 0.5 if colors[i] != self.c.soft else 0.6))
            ax.axvline(forecast_from - 0.5, color="#BFBFBF", lw=0.6, ls=(0, (2, 2)))
            ax.text(forecast_from - 0.4, top * 1.12, self.tx["forecast"], fontsize=7.5, color=self.b.secondary)
        for i, v in enumerate(values):
            ax.text(i, v + top * 0.02, fmt_fn(v), ha="center", va="bottom", fontsize=8,
                    color=self.c.ink if i in hl else self.b.text, fontweight="bold" if i in hl else "normal")
        ax.set_xticks(range(len(values)))
        ax.set_xticklabels(labels)
        ax.set_yticks([])
        ax.set_ylim(0, top * 1.2)
        return self._save(fig, name)

    def bar(self, labels, values, highlight=None, fmt_fn=None, sort=True, name="bar"):
        """Horizontal bars for comparing categories, sorted largest on top."""
        fmt_fn = fmt_fn or (lambda v: _num(v, 0, self.lang))
        items = list(zip(labels, values))
        if sort:
            items.sort(key=lambda x: x[1])
        hl = {highlight} if isinstance(highlight, str) else set(highlight or [])
        fig, ax = self._fig(max(0.24, 0.058 * len(items) + 0.08))
        ax.spines["bottom"].set_visible(False)
        ax.spines["left"].set_visible(True)
        ax.spines["left"].set_linewidth(0.6)
        base = self._base(bool(hl))
        cols = [self.c.bright if l in hl else base for l, _ in items]
        ax.barh(range(len(items)), [v for _, v in items], color=cols, height=0.62)
        vmax = max(v for _, v in items)
        for i, (l, v) in enumerate(items):
            ax.text(v + vmax * 0.01, i, fmt_fn(v), va="center", fontsize=8,
                    fontweight="bold" if l in hl else "normal", color=self.c.ink if l in hl else self.b.text)
        ax.set_yticks(range(len(items)))
        ax.set_yticklabels([l for l, _ in items])
        ax.set_xticks([])
        ax.set_xlim(0, vmax * 1.15)
        return self._save(fig, name)

    def line(self, x, series, highlight=None, fmt_fn=None, forecast_from=None, name="line", h_ratio=0.42):
        """series: {name: [values]}. Labels at the line ends instead of a legend."""
        fmt_fn = fmt_fn or (lambda v: _num(v, 0, self.lang))
        fig, ax = self._fig(h_ratio)
        ax.spines["left"].set_visible(False)
        allv = [v for s in series.values() for v in s if v is not None]
        span = max(allv) - min(min(allv), 0)
        keys = list(series)
        if highlight in keys:
            keys = [highlight] + [k for k in keys if k != highlight]
        cols = dict(zip(keys, self.series_colors(len(keys))))
        for k in series:
            vals = series[k]
            is_h = (k == highlight) or (highlight is None and len(series) == 1)
            col = cols[k] if (self.colorful or is_h) else self.GREY
            ax.plot(range(len(vals)), vals, color=col, lw=2.2 if is_h else 1.5)
            ax.text(len(vals) - 1 + 0.15, vals[-1], f"{k}  {fmt_fn(vals[-1])}", va="center", fontsize=8,
                    color=self.b.text if is_h else self.b.secondary, fontweight="bold" if is_h else "normal")
            ax.text(0, vals[0] + span * 0.05, fmt_fn(vals[0]), va="bottom", ha="center", fontsize=7.5,
                    color=self.b.secondary)
        if forecast_from is not None:
            ax.axvspan(forecast_from - 0.5, len(x) - 0.5, color="#F4F4F4", zorder=0)
            ax.text(forecast_from - 0.35, max(allv) + span * 0.08, self.tx["forecast"], fontsize=7.5, color=self.b.secondary)
        ax.set_xticks(range(len(x)))
        ax.set_xticklabels(x)
        ax.set_yticks([])
        ax.set_xlim(-0.8, len(x) - 1 + 2.2)
        ax.set_ylim(min(min(allv), 0), max(allv) + span * 0.18)
        return self._save(fig, name)

    def grouped(self, labels, series, fmt_fn=None, h_ratio=0.42, name="grouped"):
        """Columns side by side for two or three series (plan and actual, this year and last).
        series: {name: [values]}; the first series takes the document color."""
        fmt_fn = fmt_fn or (lambda v: _num(v, 0, self.lang))
        fig, ax = self._fig(h_ratio)
        names = list(series)
        cols = self.series_colors(len(names))
        n = len(names)
        w = 0.8 / n
        top = max(v for s in series.values() for v in s)
        for j, nm in enumerate(names):
            xs = [i - 0.4 + w * (j + 0.5) for i in range(len(labels))]
            ax.bar(xs, series[nm], width=w * 0.92, color=cols[j])
            for xx, v in zip(xs, series[nm]):
                ax.text(xx, v + top * 0.02, fmt_fn(v), ha="center", va="bottom", fontsize=7)
        ax.set_xticks(range(len(labels)))
        ax.set_xticklabels(labels)
        ax.set_yticks([])
        ax.set_ylim(0, top * 1.18)
        self._legend(ax, names, cols)
        return self._save(fig, name)

    def stacked(self, labels, series, fmt_fn=None, pct=True, scale=True, name="stacked"):
        """Horizontal stacked bars: answer shares per group. series: {answer: [values per label]}, in scale order.
        pct=True scales each bar to 100. scale=True (answers on a scale, best first) shades the document color from
        dark to light; scale=False (unordered categories such as channels) uses the palette."""
        fmt_fn = fmt_fn or ((lambda v: f"{v:.0f}%") if pct else (lambda v: _num(v, 0, self.lang)))
        names = list(series)
        if scale:
            base = self.c.bright if self.colorful else "#595959"
            steps = [1.0, 0.55, 0.28, 0.14, 0.07][:len(names)] if len(names) <= 3 else [0.0, 1.0, 0.55, 0.28, 0.12]
            cols = [(_mix(base, "#000000", 0.7) if s == 0.0 else _mix(base, "#FFFFFF", s)) for s in steps][:len(names)]
        else:
            cols = self.series_colors(len(names))
        rows = list(zip(*[series[nm] for nm in names]))
        if pct:
            rows = [[v / sum(r) * 100 for v in r] for r in rows]
        fig, ax = self._fig(max(0.22, 0.07 * len(labels) + 0.12))
        ax.spines["bottom"].set_visible(False)
        for i, r in enumerate(reversed(rows)):
            left = 0
            for j, v in enumerate(r):
                ax.barh(i, v, left=left, color=cols[j], height=0.6, edgecolor="white", linewidth=0.8)
                if v >= (7 if pct else max(map(sum, rows)) * 0.07):
                    txt_col = "#FFFFFF" if contrast(cols[j]) >= 3.0 else self.b.text
                    ax.text(left + v / 2, i, fmt_fn(v), ha="center", va="center", fontsize=7.5, color=txt_col)
                left += v
        ax.set_yticks(range(len(labels)))
        ax.set_yticklabels(list(reversed(labels)))
        ax.set_xticks([])
        ax.set_xlim(0, 100 if pct else max(map(sum, rows)) * 1.02)
        self._legend(ax, names, cols)
        return self._save(fig, name)

    def gantt(self, periods, tasks, today=None, name="gantt"):
        """Timeline of workstreams or a roadmap. periods: column labels (months, quarters).
        tasks: [(label, start index, end index inclusive, group)]; each group takes a palette color.
        today: optional index; draws a dotted line in the middle of that period."""
        groups = list(dict.fromkeys(t[3] for t in tasks))
        cols = dict(zip(groups, self.series_colors(len(groups))))
        fig, ax = self._fig(max(0.22, 0.062 * len(tasks) + 0.14))
        ax.spines["bottom"].set_visible(False)
        n = len(tasks)
        for i, (lab, s, e, g) in enumerate(tasks):
            y = n - 1 - i
            ax.barh(y, e - s + 1, left=s, height=0.56, color=cols[g])
        for k in range(len(periods) + 1):
            ax.axvline(k, color="#E6E6E6", lw=0.5, zorder=0)
        if today is not None:
            ax.axvline(today + 0.5, color=self.b.text, lw=0.8, ls=(0, (2, 2)))
        ax.set_yticks(range(n))
        ax.set_yticklabels([t[0] for t in reversed(tasks)])
        ax.xaxis.tick_top()
        ax.set_xticks([k + 0.5 for k in range(len(periods))])
        ax.set_xticklabels(periods, fontsize=7.5)
        ax.set_xlim(0, len(periods))
        ax.set_ylim(-0.6, n - 0.4)
        if len(groups) > 1:
            self._legend(ax, groups, [cols[g] for g in groups], below=True)
        return self._save(fig, name)

    def waterfall(self, steps, fmt_fn=None, name="waterfall", h_ratio=0.45):
        """steps: [(label, value, kind)] with kind 'total' or 'delta'. Totals dark, increases in the document
        color, decreases in a second palette color (focused: grey)."""
        fmt_fn = fmt_fn or (lambda v: _num(v, 1, self.lang))
        fig, ax = self._fig(h_ratio)
        down = self.series_colors(2)[1] if self.colorful else self.GREY
        run = 0
        tops = []
        for i, (lab, v, kind) in enumerate(steps):
            if kind == "total":
                ax.bar(i, v, color=self.c.ink if self.colorful else self.b.text, width=0.6)
                run = v
                tops.append(v)
                ax.text(i, v, fmt_fn(v), ha="center", va="bottom", fontsize=8, fontweight="bold")
            else:
                bottom = run if v >= 0 else run + v
                ax.bar(i, abs(v), bottom=bottom, color=self.c.bright if v >= 0 else down, width=0.6)
                txt = fmt_fn(v) if v >= 0 else f"({fmt_fn(-v)})"
                ax.text(i, bottom + abs(v), txt, ha="center", va="bottom", fontsize=8)
                if i > 0:
                    ax.plot([i - 1.3, i - 0.3], [run, run], color="#BFBFBF", lw=0.6)
                run += v
                tops.append(run)
        ax.set_xticks(range(len(steps)))
        ax.set_xticklabels([s[0] for s in steps], fontsize=7.5)
        ax.set_yticks([])
        ax.set_ylim(0, max(tops + [s[1] for s in steps if s[2] == "total"]) * 1.18)
        return self._save(fig, name)

    def range_bars(self, methods, selected=None, unit="", fmt_fn=None, name="football_field"):
        """Football field: methods [(label, low, high)], selected (low, high) shaded band. Colorful mode gives
        each method its own palette color."""
        fmt_fn = fmt_fn or (lambda v: _num(v, 0, self.lang))
        fig, ax = self._fig(max(0.3, 0.085 * len(methods) + 0.12))
        ax.spines["bottom"].set_visible(False)
        lo_all = min(m[1] for m in methods)
        hi_all = max(m[2] for m in methods)
        pad = (hi_all - lo_all) * 0.18
        cols = self.series_colors(len(methods)) if self.colorful else ["#7F7F7F"] * len(methods)
        if selected:
            ax.axvspan(selected[0], selected[1], color=self.c.tint, zorder=0)
            ax.text((selected[0] + selected[1]) / 2, len(methods) - 0.35,
                    f"{self.tx['selected']} {unit}{fmt_fn(selected[0])}-{fmt_fn(selected[1])}", ha="center", fontsize=7.5,
                    color=self.c.ink, fontweight="bold")
        for i, (lab, lo, hi) in enumerate(reversed(methods)):
            ax.barh(i, hi - lo, left=lo, height=0.5, color=list(reversed(cols))[i])
            ax.text(lo - pad * 0.05, i, fmt_fn(lo), ha="right", va="center", fontsize=8)
            ax.text(hi + pad * 0.05, i, fmt_fn(hi), ha="left", va="center", fontsize=8)
        ax.set_yticks(range(len(methods)))
        ax.set_yticklabels([m[0] for m in reversed(methods)])
        ax.set_xticks([])
        ax.set_xlim(lo_all - pad, hi_all + pad)
        ax.set_ylim(-0.6, len(methods) - 0.1)
        return self._save(fig, name)


def contact_sheet(pngs, out_png, labels=None, cols=None, thumb_w=360, title=None):
    """Put first pages side by side with captions - the quickest way to see that a package's documents look
    different. Returns out_png."""
    from PIL import Image, ImageDraw, ImageFont
    ims = [Image.open(p).convert("RGB") for p in pngs]
    cols = cols or len(ims)
    rows = (len(ims) + cols - 1) // cols
    th = max(int(im.size[1] * thumb_w / im.size[0]) for im in ims)
    pad, cap, top = 24, 34, (56 if title else 16)
    W = cols * thumb_w + (cols + 1) * pad
    H = top + rows * (th + cap + pad) + pad
    sheet = Image.new("RGB", (W, H), "#F2F2F2")
    d = ImageDraw.Draw(sheet)
    try:
        f = ImageFont.truetype("LiberationSans-Bold.ttf", 15)
        ft = ImageFont.truetype("LiberationSans-Bold.ttf", 20)
    except Exception:
        f = ft = ImageFont.load_default()
    if title:
        d.text((pad, 18), title, fill="#1A1A1A", font=ft)
    for i, im in enumerate(ims):
        r, c = divmod(i, cols)
        x, y = pad + c * (thumb_w + pad), top + r * (th + cap + pad)
        t = im.resize((thumb_w, int(im.size[1] * thumb_w / im.size[0])))
        sheet.paste(t, (x, y))
        d.rectangle([x, y, x + t.size[0] - 1, y + t.size[1] - 1], outline="#BFBFBF")
        if labels:
            d.text((x, y + t.size[1] + 8), labels[i], fill="#1A1A1A", font=f)
    sheet.save(out_png)
    return out_png


# ---------------------------------------------------------------- rendering

def render(docx_path, outdir, pages=None, dpi=90):
    """Convert to PDF with LibreOffice, then PNG pages with pdftoppm. Returns (pdf, [png...])."""
    os.makedirs(outdir, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", outdir, docx_path],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    stem = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0])
    cmd = ["pdftoppm", "-png", "-r", str(dpi)]
    if pages:
        cmd += ["-f", "1", "-l", str(pages)]
    subprocess.run(cmd + [pdf, stem], check=True)
    pngs = sorted(f for f in os.listdir(outdir) if f.startswith(os.path.basename(stem)) and f.endswith(".png"))
    return pdf, [os.path.join(outdir, f) for f in pngs]


def find_pages(pdf, headings):
    """Page number of the first page containing each heading text (for a static Contents)."""
    out = subprocess.run(["pdftotext", "-layout", pdf, "-"], capture_output=True, text=True).stdout
    result = {}
    for i, page in enumerate(out.split("\f"), 1):
        for h in headings:
            if h not in result and h in page:
                result[h] = i
    return result
