"""model_kit - build, recalculate and audit Excel financial models in the house format.

House format: labels in column A, units in column B, values from column C. Monthly sheets carry the timeline in
rows 1-3 (month end, model year, month number); annual sheets carry year and model year in rows 1-2. Grey section
bars, black Arial 10, no fills, no gridlines. Tabs in order: Title, Glossary, Summary, Assumptions, the workings
(Volumes, Revenue, Team, Costs, all monthly), Unit economics, Financial statements (monthly) with the check rows at
the bottom, Financial statements (Annual), Valuation, WACC, Sources.

Formula discipline (PwC Global Financial Modeling Guidelines, FAST Standard, ICAEW Financial Modelling Code): every
input on Assumptions, one formula per row, timing by flags, balances by corkscrew, no circular references, checks
that must be zero and alerts that may trigger.

Build:
    from model_kit import Model
    m = Model("Dentaflow", start="2026-01-31", periods=36)
    A = m.assumptions
    A.section("Clinics")
    A.const("clinics_0", "Paying clinics at start", "#", 140, source="C1")
    A.scenario("new", "New clinics per month", "#", {"Base": [25, 44, 56], "Low": [15, 25, 30], "High": [32, 55, 70]})
    V = m.sheet("Volumes (monthly)")
    V.lookup("new_m", "New clinics", "#", "new")
    V.corkscrew("clinics", "Clinics", "#", opening="clinics_0", adds=["new_m"])
    m.save("model.xlsx")

Formula tokens: {key} same period of another row; {key@prev} previous period; {key:const} a constant or scalar
(absolute); {key:row} the whole row of an annual line; {key@y=2} model year 2 of an annual line. Time tokens on
monthly sheets: period_end, model_year, period_no, plus the flags actual_flag, forecast_flag, first_flag,
year_end_flag and any made with m.flag().

Check:
    python3 model_kit.py audit model.xlsx      # formula and structure rules, works on any workbook
    python3 model_kit.py recalc model.xlsx     # LibreOffice recalculation: formula errors, checks, alerts
"""
import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import tempfile
from copy import copy

from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

LABEL, UNIT, FIRST = 1, 2, 3                       # columns A, B and C (first value)
ROW_DATE, ROW_YEAR, ROW_NO, ROW_DATA = 1, 2, 3, 5
FONT = "Arial"
GREY_BAR = "D9D9D9"
INDENT = "     "
NUM = '#,##0_);(#,##0);"-"_)'
NUMFMT = {
    "usd": NUM, "eur": NUM, "rub": NUM, "руб": NUM, "#": NUM, "шт": NUM, "FTE": NUM, "чел": NUM,
    "%": '0.0%_);(0.0%);"-"_)', "x": '0.0"x"', "months": '#,##0.0', "мес": '#,##0.0', "days": '#,##0', "дн": '#,##0',
    "date": 'dd.mm.yyyy', "flag": '0', "year": '0', "text": '@', "factor": '0.0000', "years": '0.00',
}
ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

TXT = {
    "en": {
        "title": "Title", "glossary": "Glossary", "assumptions": "Assumptions", "sources": "Sources",
        "general": "General", "start": "First month end", "last_actual": "Last actual month end",
        "scenario": "Scenario switch (1 Base, 2 Low, 3 High)", "tolerance": "Check tolerance",
        "timing": "Timing flags", "actual_flag": "Actual month flag", "forecast_flag": "Forecast month flag",
        "first_flag": "First month flag", "year_end_flag": "Year-end flag",
        "month_end": "Month end", "model_year": "Model year", "month": "Month", "year": "Year",
        "source": "Source", "comment": "Comment", "ok": "OK", "error": "ERROR",
        "selected": "selected scenario", "opening": "opening", "closing": "closing",
        "checks": "Checks (must be zero)", "alerts_sec": "Alerts", "master": "Total check failures (must be 0)",
        "alerts": "Alerts triggered", "fin_model": "Financial Model", "last_update": "Last update",
        "how": "How to read this model", "purpose": "Purpose", "users": "Intended users", "status": "Status",
        "version": "Version", "scen": "Scenario switch", "integrity": "Integrity checks",
        "format_key": "Format key", "contents": "Contents",
        "fk_black": "Inputs live only on the {a} sheet, in black like all other figures",
        "fk_fill": "Input cells on {a} have a pale fill", "fk_blue": "Input cells on {a} are in blue font",
        "fk": [("Inputs", None),
               ("Constants", "Values that do not change over time sit in the first year column of {a}"),
               ("Timeline", "Rows 1-3 of every monthly sheet: month end, model year, month number"),
               ("Totals", "Bold with a rule above; sub-items indented"),
               ("Negatives", "In parentheses; zero shown as a dash"),
               ("Checks", "At the bottom of {c}; every check must be zero")],
        "src_cols": ["ID", "Block", "Item", "Value", "Source", "Link", "Date", "How it is used"],
        "scen_block": "Scenario comparison (values at last update {d})",
        "months": ["January", "February", "March", "April", "May", "June", "July", "August", "September",
                   "October", "November", "December"],
    },
    "ru": {
        "title": "Титул", "glossary": "Глоссарий", "assumptions": "Допущения", "sources": "Источники",
        "general": "Общие", "start": "Конец первого месяца", "last_actual": "Конец последнего фактического месяца",
        "scenario": "Переключатель сценария (1 базовый, 2 низкий, 3 высокий)", "tolerance": "Допуск проверок",
        "timing": "Флаги времени", "actual_flag": "Флаг фактического месяца", "forecast_flag": "Флаг прогнозного месяца",
        "first_flag": "Флаг первого месяца", "year_end_flag": "Флаг конца года",
        "month_end": "Конец месяца", "model_year": "Год модели", "month": "Месяц", "year": "Год",
        "source": "Источник", "comment": "Комментарий", "ok": "OK", "error": "ОШИБКА",
        "selected": "выбранный сценарий", "opening": "на начало", "closing": "на конец",
        "checks": "Проверки (должны быть равны нулю)", "alerts_sec": "Сигналы",
        "master": "Всего ошибок проверок (должно быть 0)", "alerts": "Сработавших сигналов",
        "fin_model": "Финансовая модель", "last_update": "Обновлено", "how": "Как читать модель",
        "purpose": "Назначение", "users": "Пользователи", "status": "Статус", "version": "Версия",
        "scen": "Переключатель сценария", "integrity": "Проверки целостности", "format_key": "Условные обозначения",
        "contents": "Содержание",
        "fk_black": "Входные данные только на листе {a}, чёрным, как и все остальные цифры",
        "fk_fill": "Входные ячейки на листе {a} со светлой заливкой", "fk_blue": "Входные ячейки на листе {a} синим шрифтом",
        "fk": [("Входные данные", None),
               ("Константы", "Значения, которые не меняются во времени, стоят в первом столбце года на листе {a}"),
               ("Шкала времени", "Строки 1-3 каждого месячного листа: конец месяца, год модели, номер месяца"),
               ("Итоги", "Жирным, с линией сверху; подпункты с отступом"),
               ("Отрицательные", "В скобках; ноль показан прочерком"),
               ("Проверки", "Внизу листа {c}; каждая проверка должна быть равна нулю")],
        "src_cols": ["Код", "Блок", "Показатель", "Значение", "Источник", "Ссылка", "Дата", "Как используется"],
        "scen_block": "Сравнение сценариев (значения на дату обновления {d})",
        "months": ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь",
                   "ноябрь", "декабрь"],
    },
}


def _font(bold=False, size=10, color="000000", underline=None):
    return Font(name=FONT, size=size, bold=bold, color=color, underline=underline)


class Row:
    def __init__(self, sheet, key, label, unit, kind, **spec):
        self.sheet, self.key, self.label, self.unit, self.kind, self.spec = sheet, key, label, unit, kind, spec
        self.row = None


class Sheet:
    def __init__(self, model, name, periodic, kind="workings", front=False):
        self.m, self.name, self.periodic, self.kind, self.front = model, name, periodic, kind, front
        self.items = []

    def _add(self, row):
        if row.key:
            if row.key in self.m.keys:
                raise ValueError(f"duplicate key {row.key}")
            self.m.keys[row.key] = row
        self.items.append(row)
        return row

    def section(self, title):
        self.items.append(Row(self, None, title, "", "section"))

    def blank(self):
        self.items.append(Row(self, None, "", "", "blank"))

    # -- inputs (Assumptions)
    def const(self, key, label, unit, value, source="", comment=""):
        """Time-invariant input, in the first year column."""
        return self._add(Row(self, key, label, unit, "const", value=value, source=source, comment=comment))

    def annual(self, key, label, unit, values, source="", comment=""):
        """Input by model year. The last value repeats if the list is short."""
        return self._add(Row(self, key, label, unit, "annual", values=values, source=source, comment=comment))

    def scenario(self, key, label, unit, cases, source="", comment=""):
        """One row per scenario plus a bold 'selected scenario' row picked with INDEX by the switch."""
        rows = [self._add(Row(self, f"{key}__{n}", f"{INDENT}{label} - {n}", unit, "annual", values=v,
                              source=source, comment=comment)) for n, v in cases.items()]
        return self._add(Row(self, key, f"{label} - {self.m.t['selected']}", unit, "selected", cases=rows, bold=True))

    # -- calculations
    def calc(self, key, label, unit, formula, bold=False, rule=False, indent=False):
        """One formula copied across every period (or year on annual sheets)."""
        return self._add(Row(self, key, (INDENT if indent else "") + label, unit, "calc", formula=formula,
                             bold=bold, rule=rule))

    def link(self, key, src, label=None, unit=None, indent=False):
        s = self.m.keys.get(src)
        return self.calc(key, label or (s.label.strip() if s else src), unit or (s.unit if s else ""),
                         "{%s}" % src, indent=indent)

    def lookup(self, key, label, unit, src, indent=False):
        """Monthly value of an annual Assumptions line, picked with INDEX by model year."""
        return self._add(Row(self, key, (INDENT if indent else "") + label, unit, "lookup", src=src))

    def corkscrew(self, key, label, unit, opening, adds=(), subs=()):
        """Opening (previous closing, plus the opening input in the first month), additions, reductions, closing.
        Creates keys key_beg and key."""
        t = self.m.t
        self.calc(f"{key}_beg", f"{label} - {t['opening']}", unit,
                  "{%s@prev} + {first_flag} * {%s:const}" % (key, opening), indent=True)
        expr = " + ".join(["{%s_beg}" % key] + ["{%s}" % a for a in adds])
        if subs:
            expr += " - " + " - ".join("{%s}" % s for s in subs)
        return self.calc(key, f"{label} - {t['closing']}", unit, expr, bold=True, rule=True)

    def scalar(self, key, label, unit, formula, bold=False, rule=False, indent=False):
        """A single value in column C (valuation, WACC). Refer to annual lines with {key@y=N} or {key:row}."""
        return self._add(Row(self, key, (INDENT if indent else "") + label, unit, "scalar", formula=formula,
                             bold=bold, rule=rule))

    # -- annual summaries of monthly lines
    def flow(self, key, src, label=None, bold=False, rule=False, indent=False):
        s = self.m.keys[src]
        return self._add(Row(self, key, (INDENT if indent else "") + (label or s.label.strip()), s.unit,
                             "annual_flow", src=src, bold=bold, rule=rule))

    def balance(self, key, src, label=None, bold=False, rule=False, indent=False):
        s = self.m.keys[src]
        return self._add(Row(self, key, (INDENT if indent else "") + (label or s.label.strip()), s.unit,
                             "annual_balance", src=src, bold=bold, rule=rule))


class Model:
    def __init__(self, name, start, periods, last_actual=None, purpose="", users="", status=None,
                 version="1.0", inputs_style="black", tolerance=0.001, lang="en"):
        self.name, self.periods, self.lang, self.t = name, periods, lang, TXT[lang]
        self.start = dt.date.fromisoformat(start) if isinstance(start, str) else start
        self.last_actual = dt.date.fromisoformat(last_actual) if isinstance(last_actual, str) else last_actual
        self.purpose, self.users, self.version = purpose, users, version
        self.status = status or ("Draft" if lang == "en" else "Черновик")
        self.inputs_style = inputs_style
        self.keys, self.sheets, self._flags, self._checks, self._alerts = {}, [], [], [], []
        self._glossary, self._sources = [], []
        end_index = self.start.year * 12 + self.start.month - 1 + periods - 1
        self.end = dt.date(end_index // 12, end_index % 12 + 1, 1)
        self.years = end_index // 12 - self.start.year + 1
        t = self.t
        self.assumptions = Sheet(self, t["assumptions"], "annual", "foundation")
        self.inputs = self.assumptions
        A = self.assumptions
        A.section(t["general"])
        A.const("start", t["start"], "date", self.start)
        A.const("last_actual", t["last_actual"], "date",
                self.last_actual or (self.start.replace(day=1) - dt.timedelta(days=1)))
        A.const("scenario", t["scenario"], "#", 1)
        A.const("tolerance", t["tolerance"], "factor", tolerance)
        for key, r in (("period_end", ROW_DATE), ("model_year", ROW_YEAR), ("period_no", ROW_NO)):
            row = Row(None, key, key, "", "header")
            row.row = r
            self.keys[key] = row
        self.flag("actual_flag", t["actual_flag"], "({period_end} <= {last_actual}) * 1")
        self.flag("forecast_flag", t["forecast_flag"], "1 - {actual_flag}")
        self.flag("first_flag", t["first_flag"], "({period_no} = 1) * 1")
        self.flag("year_end_flag", t["year_end_flag"], "(MONTH({period_end}) = 12) * 1")

    # -- definitions
    def flag(self, key, label, formula):
        """Timing flag, calculated once in the Timing block at the top of the first monthly sheet."""
        r = Row(None, key, label, "flag", "calc", formula=formula)
        self.keys[key] = r
        self._flags.append(r)
        return r

    def sheet(self, name, kind="workings"):
        """Monthly sheet. Use kind='statements' for Financial statements (monthly): the checks go to its bottom."""
        s = Sheet(self, name, "monthly", kind)
        self.sheets.append(s)
        return s

    def annual_sheet(self, name, front=False, kind="presentation"):
        """Annual sheet (Summary, Unit economics, Financial statements (Annual), Valuation, WACC).
        front=True places it before Assumptions, as for Summary."""
        s = Sheet(self, name, "annual", kind, front)
        self.sheets.append(s)
        return s

    def glossary(self, groups):
        """groups: [(group name, [(term, definition), ...]), ...]"""
        self._glossary.extend(groups)

    def source(self, sid, block, item, value, source, link="", date="", use=""):
        self._sources.append((sid, block, item, value, source, link, date, use))

    def check(self, label, expr):
        """Must be zero in every month and every scenario."""
        self._checks.append((label, expr))

    def alert(self, label, expr):
        """Commercial warning (e.g. cash below zero); may trigger in some scenarios."""
        self._alerts.append((label, expr))

    # -- layout helpers
    def q(self, sheet):
        return f"'{sheet.name}'!"

    def _ncols(self, s):
        return self.periods if s.periodic == "monthly" else self.years

    def _last(self, s):
        return FIRST + self._ncols(s) - 1

    def _prepare(self):
        monthly = [s for s in self.sheets if s.periodic == "monthly"]
        if not monthly:
            raise ValueError("a model needs at least one monthly sheet")
        timing = monthly[0]
        head = [Row(timing, None, self.t["timing"], "", "section")]
        for r in self._flags:
            r.sheet = timing
            head.append(r)
        head.append(Row(timing, None, "", "", "blank"))
        timing.items = head + timing.items
        self.timing_sheet = timing
        target = next((s for s in monthly if s.kind == "statements"), monthly[-1])
        self.check_sheet = target
        target.blank()
        target.section(self.t["checks"])
        chk = [target.calc(f"_chk{i}", lab, "flag", f"(ABS({e}) > {{tolerance}}) * 1") for i, (lab, e) in
               enumerate(self._checks)]
        self.master = target._add(Row(target, "_master", self.t["master"], "#", "total", rows=chk, bold=True))
        target.section(self.t["alerts_sec"])
        alr = [target.calc(f"_alr{i}", lab, "flag", f"(({e}) <> 0) * 1") for i, (lab, e) in enumerate(self._alerts)]
        self.alert_total = target._add(Row(target, "_alerts", self.t["alerts"], "#", "total", rows=alr, bold=True))
        for s in [self.assumptions] + self.sheets:
            r = ROW_DATA
            for it in s.items:
                it.row = r
                r += 1

    def _ref(self, key, col, here, mode="", scalar=False):
        if key not in self.keys:
            raise KeyError(f"{here.name}: unknown key {key}")
        r = self.keys[key]
        if r.kind == "header":
            if here.periodic != "monthly":
                raise ValueError(f"{here.name}: {key} exists only on monthly sheets")
            return f"{L(col - 1 if mode == 'prev' else col)}${r.row}"
        prefix = "" if r.sheet is here else self.q(r.sheet)
        if r.kind in ("const", "scalar") or mode == "const":
            return f"{prefix}${L(FIRST)}${r.row}"
        if mode == "row":
            return f"{prefix}${L(FIRST)}${r.row}:${L(self._last(r.sheet))}${r.row}"
        if mode.startswith("y="):
            return f"{prefix}${L(FIRST + int(mode[2:]) - 1)}${r.row}"
        if scalar:
            raise ValueError(f"{here.name}: in a scalar formula refer to {key} with @y=N or :row")
        if r.sheet.periodic != here.periodic:
            raise ValueError(f"{here.name}: {key} is on a {r.sheet.periodic} sheet; use lookup() for annual "
                             f"inputs or flow()/balance() on annual sheets")
        if mode == "prev":
            # the column before the first month is the unit column (text): N() reads it as zero
            return f"N({prefix}{L(col - 1)}${r.row})"
        return f"{prefix}{L(col)}${r.row}"

    def _resolve(self, formula, col, here, scalar=False):
        def sub(m):
            tok, mode = m.group(1), ""
            if "@prev" in tok:
                tok, mode = tok.replace("@prev", ""), "prev"
            elif "@y=" in tok:
                tok, mode = tok.split("@")
            elif tok.endswith(":const"):
                tok, mode = tok[:-6], "const"
            elif tok.endswith(":row"):
                tok, mode = tok[:-4], "row"
            return self._ref(tok, col, here, mode, scalar)
        return "=" + re.sub(r"\{([^}]+)\}", sub, formula)

    # -- writing
    def save(self, path):
        self._prepare()
        t = self.t
        wb = Workbook()
        wb.remove(wb.active)
        order = [s for s in self.sheets if s.front] + [self.assumptions] + [s for s in self.sheets if not s.front]
        ws_title = wb.create_sheet(t["title"])
        ws_gl = wb.create_sheet(t["glossary"]) if self._glossary else None
        self._ws = {}
        for s in order:
            self._ws[s.name] = wb.create_sheet(s.name)
        ws_src = wb.create_sheet(t["sources"]) if self._sources else None
        for s in order:
            self._write_sheet(s)
        self._write_title(ws_title, order + ([None] if ws_src else []), ws_gl, ws_src)
        if ws_gl:
            self._write_glossary(ws_gl)
        if ws_src:
            self._write_sources(ws_src)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if c.value is not None and c.font.name != FONT:
                        f = copy(c.font)
                        f.name = FONT
                        c.font = f
            ws.sheet_view.showGridLines = False
            ws.sheet_view.selection[0].activeCell = "A1"
            ws.sheet_view.selection[0].sqref = "A1"
        wb.active = 0
        wb.save(path)
        self.path = path
        return path

    def _header(self, ws, s):
        t, last = self.t, self._last(s)
        rule = Border(bottom=Side(style="thin", color="000000"))
        ws.column_dimensions["A"].width = 56
        ws.column_dimensions["B"].width = 10
        for col in range(FIRST, last + 1):
            ws.column_dimensions[L(col)].width = 13
        qa, sr = self.q(self.assumptions), self.keys["start"].row
        if s.periodic == "monthly":
            labels = {ROW_DATE: t["month_end"], ROW_YEAR: t["model_year"], ROW_NO: t["month"]}
            for col in range(FIRST, last + 1):
                cl, pl = L(col), L(col - 1)
                f = {ROW_DATE: f"=EOMONTH({qa}$C${sr}, {cl}{ROW_NO} - 1)",
                     ROW_YEAR: f"=YEAR({cl}{ROW_DATE}) - YEAR({qa}$C${sr}) + 1",
                     ROW_NO: f"=N({pl}{ROW_NO}) + 1"}
                for r, formula in f.items():
                    c = ws.cell(r, col, formula)
                    c.alignment = Alignment(horizontal="right")
                    c.font = _font(r == ROW_DATE, 10, "000000" if r == ROW_DATE else "595959")
                ws.cell(ROW_DATE, col).number_format = "mmm-yy"
                ws.cell(ROW_NO, col).border = rule
        else:
            pre = "" if s is self.assumptions else qa
            labels = {ROW_DATE: t["year"], ROW_YEAR: t["model_year"]}
            for col in range(FIRST, last + 1):
                cl, pl = L(col), L(col - 1)
                ws.cell(ROW_YEAR, col, f"=N({pl}{ROW_YEAR}) + 1").font = _font(False, 10, "595959")
                y = ws.cell(ROW_DATE, col, f"=YEAR({pre}$C${sr}) + {cl}{ROW_YEAR} - 1")
                y.number_format, y.font = "0", _font(True)
                ws.cell(ROW_YEAR, col).border = rule
            if s is self.assumptions:
                ws.cell(ROW_DATE, last + 1, t["source"]).font = _font(True)
                ws.cell(ROW_DATE, last + 2, t["comment"]).font = _font(True)
                ws.column_dimensions[L(last + 1)].width = 10
                ws.column_dimensions[L(last + 2)].width = 44
        for r, lab in labels.items():
            ws.cell(r, LABEL, lab).font = _font(r == ROW_DATE, 10, "000000" if r == ROW_DATE else "595959")
        bottom = max(labels)
        ws.cell(bottom, LABEL).border = rule
        ws.cell(bottom, UNIT).border = rule
        ws.freeze_panes = ws.cell(ROW_NO + 1, FIRST)

    def _input_style(self, c):
        if self.inputs_style == "fill":
            c.fill = PatternFill("solid", fgColor="FFF4D6")
        elif self.inputs_style == "blue":
            c.font = _font(color="0000FF")

    def _write_sheet(self, s):
        ws = self._ws[s.name]
        self._header(ws, s)
        last = self._last(s)
        A = self.assumptions
        for it in s.items:
            r = it.row
            if it.kind == "section":
                for col in range(LABEL, last + 1):
                    ws.cell(r, col).fill = PatternFill("solid", fgColor=GREY_BAR)
                ws.cell(r, LABEL, it.label).font = _font(True)
                continue
            if it.kind == "blank":
                continue
            bold = it.spec.get("bold", False)
            ws.cell(r, LABEL, it.label).font = _font(bold)
            ws.cell(r, UNIT, it.unit).font = _font(False, 10, "595959")
            fmt = NUMFMT.get(it.unit, NUM)
            cols = range(FIRST, last + 1)
            if it.kind == "const":
                c = ws.cell(r, FIRST, it.spec["value"])
                c.number_format = fmt
                self._input_style(c)
            elif it.kind == "annual":
                vals = list(it.spec["values"])
                vals += [vals[-1]] * (self.years - len(vals))
                for i, col in enumerate(cols):
                    c = ws.cell(r, col, vals[i])
                    c.number_format = fmt
                    self._input_style(c)
            elif it.kind == "selected":
                rows, sw = it.spec["cases"], self.keys["scenario"].row
                for col in cols:
                    cl = L(col)
                    ws.cell(r, col, f"=INDEX({cl}{rows[0].row}:{cl}{rows[-1].row}, $C${sw})")
            elif it.kind == "calc":
                for col in cols:
                    ws.cell(r, col, self._resolve(it.spec["formula"], col, s))
            elif it.kind == "scalar":
                ws.cell(r, FIRST, self._resolve(it.spec["formula"], FIRST, s, scalar=True))
                cols = [FIRST]
            elif it.kind == "lookup":
                src = self.keys[it.spec["src"]]
                rng = f"{self.q(A)}${L(FIRST)}${src.row}:${L(self._last(A))}${src.row}"
                for col in cols:
                    ws.cell(r, col, f"=INDEX({rng}, 1, {L(col)}${ROW_YEAR})")
            elif it.kind in ("annual_flow", "annual_balance"):
                src = self.keys[it.spec["src"]]
                ss, ml = src.sheet, L(self._last(src.sheet))
                rng = f"{self.q(ss)}${L(FIRST)}${src.row}:${ml}${src.row}"
                yrs = f"{self.q(ss)}${L(FIRST)}${ROW_YEAR}:${ml}${ROW_YEAR}"
                ye = self.keys["year_end_flag"]
                yer = f"{self.q(ye.sheet)}${L(FIRST)}${ye.row}:${ml}${ye.row}"
                for col in cols:
                    if it.kind == "annual_flow":
                        f = f"=SUMIFS({rng}, {yrs}, {L(col)}${ROW_YEAR})"
                    else:
                        f = f"=SUMIFS({rng}, {yrs}, {L(col)}${ROW_YEAR}, {yer}, 1)"
                    ws.cell(r, col, f)
            elif it.kind == "total":
                rows = it.spec["rows"]
                f = f"=SUM({L(FIRST)}{rows[0].row}:{L(last)}{rows[-1].row})" if rows else "=0"
                ws.cell(r, FIRST, f)
                cols = [FIRST]
            for col in cols:
                c = ws.cell(r, col)
                if it.kind not in ("const", "annual"):
                    c.number_format = fmt
                    c.font = _font(bold)
                if it.spec.get("rule"):
                    c.border = Border(top=Side(style="thin", color="000000"))
            if s is A and it.kind in ("const", "annual"):
                ws.cell(r, last + 1, it.spec.get("source", "")).font = _font(False, 9)
                ws.cell(r, last + 2, it.spec.get("comment", "")).font = _font(False, 9, "595959")

    def _write_title(self, ws, order, ws_gl, ws_src):
        t = self.t
        ws.column_dimensions["A"].width = 2
        ws.column_dimensions["B"].width = 34
        ws.column_dimensions["C"].width = 72
        ws["B2"], ws["B3"] = t["fin_model"], self.name
        ws["B2"].font = ws["B3"].font = _font(True, 30)
        mn = t["months"]
        ws["B4"] = f"{mn[self.start.month - 1]} {self.start.year} - {mn[self.end.month - 1]} {self.end.year}"
        ws["B4"].font = _font(False, 12)
        ws["B5"] = f"{t['last_update']}: {dt.date.today():%d.%m.%Y}"
        ws["B5"].font = _font(True, 20)
        r = 8
        ws.cell(r, 2, t["how"]).font = _font(True, 12)
        r += 1
        cs = self.check_sheet
        rows = [(t["purpose"], self.purpose), (t["users"], self.users), (t["status"], self.status),
                (t["version"], self.version),
                (t["scen"], f"={self.q(self.assumptions)}$C${self.keys['scenario'].row}"),
                (t["integrity"], f'=IF({self.q(cs)}$C${self.master.row}=0,"{t["ok"]}","{t["error"]}")'),
                (t["alerts"], f"={self.q(cs)}$C${self.alert_total.row}")]
        for lab, val in rows:
            ws.cell(r, 2, lab).font = _font(False, 10, "595959")
            c = ws.cell(r, 3, val)
            c.font = _font(lab == t["integrity"])
            c.alignment = Alignment(horizontal="left")
            r += 1
        r += 1
        ws.cell(r, 2, t["format_key"]).font = _font(True)
        r += 1
        key = t["fk_" + self.inputs_style].format(a=self.assumptions.name)
        for lab, val in t["fk"]:
            ws.cell(r, 2, lab).font = _font(False, 10, "595959")
            ws.cell(r, 3, (val or key).format(a=self.assumptions.name, c=cs.name)).font = _font()
            r += 1
        r += 1
        ws.cell(r, 2, t["contents"]).font = _font(True)
        r += 1
        names = ([ws_gl.title] if ws_gl else []) + [s.name for s in order if s] + ([ws_src.title] if ws_src else [])
        for n in names:
            c = ws.cell(r, 2, n)
            c.hyperlink = f"#'{n}'!A1"
            c.font = _font(underline="single")
            r += 1

    def _write_glossary(self, ws):
        ws.column_dimensions["A"].width = 2
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 90
        r = 2
        for group, terms in self._glossary:
            ws.cell(r, 2, group).font = _font(True, 11)
            r += 1
            for term, definition in terms:
                ws.cell(r, 2, term).font = _font(True)
                c = ws.cell(r, 3, definition)
                c.font = _font()
                c.alignment = Alignment(wrap_text=True, vertical="top")
                r += 1
            r += 1

    def _write_sources(self, ws):
        widths = [8, 16, 34, 14, 40, 40, 12, 40]
        rule = Border(bottom=Side(style="thin", color="000000"))
        for i, (h, w) in enumerate(zip(self.t["src_cols"], widths), 1):
            c = ws.cell(1, i, h)
            c.font, c.border = _font(True), rule
            ws.column_dimensions[L(i)].width = w
        for r, rec in enumerate(self._sources, 2):
            for i, v in enumerate(rec, 1):
                c = ws.cell(r, i, v)
                c.font = _font()
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if i == 6 and isinstance(v, str) and v.startswith("http"):
                    c.hyperlink = v
        ws.freeze_panes = "A2"

    def snapshot_scenarios(self, keys, cases=("Base", "Low", "High"), sheet=None):
        """Recalculate every scenario and write a static comparison block of annual lines (keys) at the bottom
        of the Summary sheet (or `sheet`). Run after save(); the block is labelled with the update date."""
        target = sheet or next((s for s in self.sheets if s.front), None)
        values = {}
        for i, name in enumerate(cases, 1):
            wb = load_workbook(self.path)
            wb[self.assumptions.name].cell(self.keys["scenario"].row, FIRST).value = i
            tmpdir = tempfile.mkdtemp(prefix="scen_")
            tmp = os.path.join(tmpdir, "scenario.xlsx")
            wb.save(tmp)
            res = recalc(tmp, os.path.join(tmpdir, "out"))
            v = load_workbook(res["path"], data_only=True)
            for k in keys:
                row = self.keys[k]
                values[(k, name)] = [v[row.sheet.name].cell(row.row, c).value for c in
                                     range(FIRST, self._last(row.sheet) + 1)]
            shutil.rmtree(tmpdir, ignore_errors=True)
        wb = load_workbook(self.path)
        ws = wb[target.name]
        last = self._last(target)
        r = ws.max_row + 2
        for col in range(LABEL, last + 1):
            ws.cell(r, col).fill = PatternFill("solid", fgColor=GREY_BAR)
        ws.cell(r, LABEL, self.t["scen_block"].format(d=f"{dt.date.today():%d.%m.%Y}")).font = _font(True)
        r += 1
        for k in keys:
            row = self.keys[k]
            ws.cell(r, LABEL, row.label.strip()).font = _font(True)
            ws.cell(r, UNIT, row.unit).font = _font(False, 10, "595959")
            r += 1
            for name in cases:
                ws.cell(r, LABEL, INDENT + name).font = _font()
                for i, val in enumerate(values[(k, name)]):
                    c = ws.cell(r, FIRST + i, val)
                    c.number_format, c.font = NUMFMT.get(row.unit, NUM), _font()
                r += 1
        wb.save(self.path)
        return values


# ---------------------------------------------------------------- recalculation, audit, preview

def _find_total(wb, labels):
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_col=1, max_col=1):
            c = row[0]
            if isinstance(c.value, str) and c.value.strip() in labels:
                return ws.cell(c.row, FIRST).value
    return None


def recalc(path, outdir=None):
    """Recalculate with LibreOffice and scan for formula errors. Returns errors, master check, alerts and the
    path of the recalculated copy (readable with openpyxl data_only=True)."""
    outdir = outdir or tempfile.mkdtemp(prefix="recalc_")
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, path],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    out = os.path.join(outdir, os.path.basename(path))
    wb = load_workbook(out, data_only=True)
    errors = [f"{ws.title}!{c.coordinate} {c.value}" for ws in wb.worksheets for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.strip() in ERRORS]
    master = _find_total(wb, {TXT[k]["master"] for k in TXT})
    alerts = _find_total(wb, {TXT[k]["alerts"] for k in TXT})
    return {"errors": errors, "master_check": master, "alerts": alerts, "path": out}


_ALLOWED_NUMBERS = {"0", "1", "2", "12", "100", "1000", "365", "4", "7", "52"}
_BANNED = ("OFFSET(", "INDIRECT(", "VLOOKUP(", "HLOOKUP(", "IFERROR(", "ISERROR(")


def audit(path, first_col=FIRST):
    """Review a workbook against the formula rules. Works on any model; first_col is the first period column."""
    wb = load_workbook(path)
    issues = []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            issues.append(f"{ws.title}: hidden sheet")
        for rng in ws.merged_cells.ranges:
            issues.append(f"{ws.title}!{rng}: merged cells")
        for k, d in ws.row_dimensions.items():
            if d.hidden:
                issues.append(f"{ws.title}: row {k} hidden")
        for k, d in ws.column_dimensions.items():
            if d.hidden:
                issues.append(f"{ws.title}: column {k} hidden")
        for row in ws.iter_rows():
            prev, reported = None, False
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    prev = None
                    continue
                up = v.upper()
                for fn in _BANNED:
                    if fn in up:
                        issues.append(f"{ws.title}!{c.coordinate}: {fn[:-1]} used")
                if up.count("IF(") - up.count("COUNTIF(") - up.count("SUMIF(") - up.count("AVERAGEIF(") >= 2:
                    issues.append(f"{ws.title}!{c.coordinate}: nested IF")
                if "[" in v:
                    issues.append(f"{ws.title}!{c.coordinate}: external link")
                bare = re.sub(r'"[^"]*"', "", v)
                bare = re.sub(r"(?:'[^']+'|[A-Za-z_][\w.]*)?!?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", "", bare)
                for num in re.findall(r"(?<![\w.])\d+(?:\.\d+)?(?![\w.(])", bare):
                    if num not in _ALLOWED_NUMBERS:
                        issues.append(f"{ws.title}!{c.coordinate}: hardcoded number {num} in formula")
                        break
                if (prev is not None and prev.column == c.column - 1 and prev.column >= first_col and not reported):
                    try:
                        expected = Translator(prev.value, origin=prev.coordinate).translate_formula(c.coordinate)
                    except Exception:
                        expected = None
                    if expected is not None and expected.replace(" ", "") != v.replace(" ", ""):
                        issues.append(f"{ws.title}!row {c.row}: formula changes at {c.coordinate} (one formula per row)")
                        reported = True
                prev = c
    return issues


def preview(path, outdir, months=12, dpi=70):
    """PNG previews of every sheet, landscape, fit to width; monthly sheets show the first `months` columns."""
    os.makedirs(outdir, exist_ok=True)
    tmpdir = tempfile.mkdtemp(prefix="preview_")
    src = recalc(path, os.path.join(tmpdir, "out"))["path"]
    wb = load_workbook(src)
    for ws in wb.worksheets:
        monthly = isinstance(ws.cell(ROW_DATE, FIRST).value, (dt.date, dt.datetime)) or (
            ws.max_column > FIRST + 12)
        last_col = min(ws.max_column, FIRST + months - 1) if monthly else ws.max_column
        ws.print_area = f"A1:{L(last_col)}{ws.max_row}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    prev = os.path.join(tmpdir, "preview.xlsx")
    wb.save(prev)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, prev], check=True,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    stem = os.path.join(outdir, os.path.splitext(os.path.basename(path))[0])
    subprocess.run(["pdftoppm", "-png", "-r", str(dpi), os.path.join(tmpdir, "preview.pdf"), stem], check=True)
    shutil.rmtree(tmpdir, ignore_errors=True)
    base = os.path.basename(stem)
    return sorted(os.path.join(outdir, f) for f in os.listdir(outdir) if f.startswith(base) and f.endswith(".png"))



# ---------------------------------------------------------------- polish mode for workbooks someone else built

def _hex(c):
    """openpyxl color to 'RRGGBB' or None (theme and indexed colors are left alone)."""
    if c is None or getattr(c, "type", None) != "rgb" or not isinstance(c.rgb, str):
        return None
    return c.rgb[-6:].upper()


def _hue_class(h):
    """Rough class of a font color: black, blue, green, grey, white or other."""
    import colorsys
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    hue, light, sat = colorsys.rgb_to_hls(r, g, b)
    if light > 0.92:
        return "white"
    if light < 0.2 and sat < 0.5 or max(r, g, b) < 0.2:
        return "black"
    if sat < 0.15:
        return "grey"
    deg = hue * 360
    if 200 <= deg <= 250:
        return "blue"
    if 90 <= deg <= 160:
        return "green"
    return "other"


def xlsx_risks(path):
    """Things openpyxl may not carry through a resave: pivot tables, macros, external links, slicers, newer chart
    types. Polish such workbooks only after telling the user, or restyle them in Excel itself."""
    import zipfile
    names = zipfile.ZipFile(path).namelist()
    out = []
    checks = {"pivot tables": "pivotTable", "macros": "vbaProject", "external links": "externalLink",
              "slicers": "slicer", "newer chart types": "chartEx", "timelines": "timeline"}
    for label, key in checks.items():
        if any(key.lower() in n.lower() for n in names):
            out.append(label)
    return out


def legend_check(wb):
    """Cells that explain a color code ("blue numbers are inputs", "зелёные - ссылки") must match the fonts that
    are actually used. Returns warnings."""
    used = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is None or isinstance(c.value, str) and not c.value.startswith("="):
                    continue
                h = _hex(c.font.color) if c.font and c.font.color is not None else None
                cls = _hue_class(h) if h else "black"
                used[cls] = used.get(cls, 0) + 1
    words = {"blue": r"\bblue\b|\bсин(?:ие|им|ий|его|ей)\b", "green": r"\bgreen\b|\bзел[её]н\w*"}
    out = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if not isinstance(c.value, str) or c.value.startswith("="):
                    continue
                for cls, pat in words.items():
                    if re.search(pat, c.value, re.I) and not used.get(cls):
                        out.append(f"{ws.title}!{c.coordinate} mentions {cls} numbers, but no number uses a {cls} font")
    return out


def empty_sheets(wb):
    """Sheets with no formulas, six filled cells or fewer and no formula elsewhere pointing at them (placeholders
    such as "Excluded from this plan"): candidates to remove
    in polish mode (say so to the user; remove only placeholders that the document puts out of scope)."""
    refs = set()
    counts = {}
    for ws in wb.worksheets:
        n_f = n = 0
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                n += 1
                if isinstance(c.value, str) and c.value.startswith("="):
                    n_f += 1
                    for other in wb.sheetnames:
                        if other != ws.title and (f"'{other}'!" in c.value or f"{other}!" in c.value):
                            refs.add(other)
        counts[ws.title] = (n_f, n)
    return [t for t, (n_f, n) in counts.items() if n_f == 0 and n <= 6 and t not in refs and t != wb.sheetnames[0]]


def polish_xlsx(src, out, brand=None, title_band=None, recolor_charts=True, force=False):
    """Polish mode for workbooks: apply the brand and keep every formula, number, sheet and layout.
    - fonts: the brand font everywhere; near-black text to the brand text color;
    - inputs: blue input fonts turn to the text color unless the profile keeps blue inputs; the input fill (the
      most common fill on typed numbers) turns into a light tint of the brand color;
    - links to other sheets: green kept, turned black or kept as found, by the profile (model_links);
    - headers: the most common fill on bold cells becomes grey, the brand dark color with white text, or the
      brand color, by the profile (model_header); sheet tabs take the brand color if the profile says so;
    - title band: on the first sheet, the title rows get the header fill (default: when headers are dark);
    - charts: series recolored with the brand palette.
    Returns (out, report). Run legend_check() and empty_sheets() and report what they find."""
    try:
        from doc_kit import Brand, _mix
    except ImportError:  # pragma: no cover
        raise SystemExit("polish_xlsx needs doc_kit.py next to model_kit.py for the brand profile")
    brand = brand or Brand()
    risks = xlsx_risks(src)
    if risks and not force:
        return None, [f"not resaved: the workbook has {', '.join(risks)}; tell the user or pass force=True"]
    wb = load_workbook(src)
    text = brand.text.lstrip("#").upper()
    accent = brand.accent.lstrip("#").upper()
    dark = brand.dark.lstrip("#").upper()
    header_fill = {"dark": dark, "accent": accent}.get(brand.model_header, "D9D9D9")
    header_font = "FFFFFF" if brand.model_header == "dark" else (
        "FFFFFF" if brand.model_header == "accent" and _lum_hex(accent) < 0.4 else text)
    input_tint = _mix(brand.accent, "#FFFFFF", 0.16).lstrip("#").upper()
    # find the header fill and the input fill as the file uses them
    from collections import Counter
    bold_fills, input_fills = Counter(), Counter()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is None or c.fill is None or c.fill.fill_type != "solid":
                    continue
                h = _hex(c.fill.fgColor)
                if not h or h == "FFFFFF":
                    continue
                if c.font and c.font.bold:
                    bold_fills[h] += 1
                elif isinstance(c.value, (int, float)):
                    input_fills[h] += 1
    old_header = bold_fills.most_common(1)[0][0] if bold_fills else None
    old_input = input_fills.most_common(1)[0][0] if input_fills else None
    counts = Counter()
    for ws in wb.worksheets:
        if brand.model_tab == "accent":
            ws.sheet_properties.tabColor = accent
        for row in ws.iter_rows():
            for c in row:
                if c.value is None and (c.fill is None or c.fill.fill_type != "solid"):
                    continue
                f = copy(c.font)
                f.name = brand.font
                h = _hex(c.font.color) if c.font.color is not None else None
                cls = _hue_class(h) if h else None
                fill_h = _hex(c.fill.fgColor) if c.fill is not None and c.fill.fill_type == "solid" else None
                if fill_h and fill_h == old_header and old_header != header_fill:
                    c.fill = PatternFill("solid", fgColor=header_fill)
                    f.color = header_font
                    counts["header cells"] += 1
                elif fill_h and fill_h == old_input and old_input != input_tint:
                    c.fill = PatternFill("solid", fgColor=input_tint)
                    counts["input cells"] += 1
                if not (fill_h and fill_h == old_header):
                    if cls == "black":
                        f.color = text
                    elif cls == "blue" and brand.model_inputs.lower().startswith(("black", "чёрн", "черн", "fill")):
                        f.color = text
                        counts["blue inputs turned black"] += 1
                    elif cls == "green" and brand.model_links == "black":
                        f.color = text
                        counts["green links turned black"] += 1
                c.font = f
    if title_band is None:
        title_band = brand.model_header == "dark"
    if title_band:
        ws = wb.worksheets[0]
        last = 0
        for r in range(1, 6):
            if any(ws.cell(r, k).value not in (None, "") for k in range(1, ws.max_column + 1)):
                last = r
            elif last:
                break
        width = max(ws.max_column, 8)
        for r in range(1, last + 1):
            for k in range(1, width + 1):
                cell = ws.cell(r, k)
                cell.fill = PatternFill("solid", fgColor=dark)
                f = copy(cell.font)
                f.color = accent if (r == 1 and last > 1) else "FFFFFF"
                cell.font = f
        for k in range(1, width + 1):
            cell = ws.cell(last, k)
            cell.border = Border(bottom=Side(style="medium", color=accent))
        counts["title rows on a band"] += last
    if recolor_charts:
        from openpyxl.chart.shapes import GraphicalProperties
        from openpyxl.drawing.line import LineProperties
        pal = [x.lstrip("#").upper() for x in brand.palette if x]
        if brand.doc_colors == "single":
            pal = [accent, dark, "8C8C8C", _mix(brand.accent, "#FFFFFF", 0.5).lstrip("#"), "C9C9C9"]
        n = 0
        for ws in wb.worksheets:
            for ch in getattr(ws, "_charts", []):
                is_line = ch.tagname in ("lineChart", "scatterChart", "radarChart")
                for i, s in enumerate(ch.series):
                    colr = pal[i % len(pal)]
                    if s.graphicalProperties is None:
                        s.graphicalProperties = GraphicalProperties()
                    gp = s.graphicalProperties
                    if gp.line is None:
                        gp.line = LineProperties()
                    gp.line.solidFill = colr
                    if not is_line:
                        gp.solidFill = colr
                    n += 1
        if n:
            counts["chart series recolored"] = n
    wb.save(out)
    report = [f"{k}: {v}" for k, v in counts.items()]
    report += legend_check(wb)
    gone = empty_sheets(wb)
    if gone:
        report.append("near-empty sheets with no formulas and no links to them: " + ", ".join(gone))
    return out, report


def _lum_hex(h):
    h = h.lstrip("#")
    vals = []
    for i in (0, 2, 4):
        x = int(h[i:i + 2], 16) / 255
        vals.append(x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "audit":
        res = audit(sys.argv[2])
        print("\n".join(res) if res else "No issues found")
        sys.exit(1 if res else 0)
    elif len(sys.argv) >= 3 and sys.argv[1] == "recalc":
        res = recalc(sys.argv[2])
        print(f"errors: {len(res['errors'])}", *res["errors"][:20], sep="\n  ")
        print(f"check failures: {res['master_check']}; alerts: {res['alerts']}")
        sys.exit(1 if res["errors"] or res["master_check"] else 0)
    elif len(sys.argv) >= 3 and sys.argv[1] == "legend":
        res = legend_check(load_workbook(sys.argv[2]))
        print("\n".join(res) if res else "Color legend matches the fonts")
    else:
        print(__doc__)
