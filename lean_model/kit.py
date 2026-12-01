"""Workbook build kit.

A thin, opinionated layer over openpyxl so every module builder writes cells the same way:

* one visual language for the whole workbook (inputs, calculations, cross-sheet links, checks, headers);
* symbolic addressing: builders register row and column keys and later resolve them to A1 references,
  so no builder hard-codes another sheet's cell addresses;
* every typed input carries a note saying what it is and where it came from.

Colour convention (standard financial-model practice):
    blue font on pale yellow   typed input the user maintains
    black font                 formula on the same sheet
    green font                 formula that only links to another sheet
    grey italic                documentation text
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Iterable

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

FONT_NAME = "Arial"
FONT_SIZE = 9

# number formats: zeros render as "-", negatives in parentheses
FMT = {
    "usd": '#,##0;(#,##0);"-"',
    "usd2": '#,##0.00;(#,##0.00);"-"',
    "usdm": '#,##0.0;(#,##0.0);"-"',
    "num": '#,##0.00;(#,##0.00);"-"',
    "int": '#,##0;(#,##0);"-"',
    "pct": '0.0%;(0.0%);"-"',
    "pct2": '0.00%;(0.00%);"-"',
    "pp": '0.0;(0.0);"-"',
    "rate": '0.0000;(0.0000);"-"',
    "date": "dd mmm yyyy",
    "month": "mmm yyyy",
    "text": "@",
    "general": "General",
}

NAVY = "1F3864"
MID = "D9E1F2"
LIGHT = "F2F2F2"
INPUT_FILL = "FFF9DB"
BLUE = "0000FF"
GREEN = "008000"
GREY = "7F7F7F"
RED = "C00000"

_thin = Side(style="thin", color="BFBFBF")
_med = Side(style="medium", color=NAVY)


def _font(**kw) -> Font:
    base = dict(name=FONT_NAME, size=FONT_SIZE)
    base.update(kw)
    return Font(**base)


STYLES: dict[str, dict[str, Any]] = {
    "title": dict(font=_font(size=14, bold=True, color=NAVY)),
    "subtitle": dict(font=_font(italic=True, color=GREY)),
    "section": dict(font=_font(size=10, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=NAVY)),
    "header": dict(font=_font(bold=True, color=NAVY), fill=PatternFill("solid", fgColor=MID),
                   align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                   border=Border(bottom=_med)),
    "label": dict(font=_font()),
    "label_b": dict(font=_font(bold=True)),
    "note": dict(font=_font(italic=True, color=GREY), align=Alignment(wrap_text=True, vertical="top")),
    "input": dict(font=_font(color=BLUE), fill=PatternFill("solid", fgColor=INPUT_FILL),
                  border=Border(left=_thin, right=_thin, top=_thin, bottom=_thin)),
    "data": dict(font=_font(color=BLUE)),                       # pasted or retrieved source data
    "calc": dict(font=_font()),
    "link": dict(font=_font(color=GREEN)),
    "total": dict(font=_font(bold=True), border=Border(top=_thin, bottom=_med)),
    "subtotal": dict(font=_font(bold=True), border=Border(top=_thin)),
    "check": dict(font=_font(bold=True), align=Alignment(horizontal="center")),
    "key": dict(font=_font(color=GREY)),
}


def a1(col: int | str, row: int, abs_col: bool = False, abs_row: bool = False) -> str:
    c = get_column_letter(col) if isinstance(col, int) else col
    return f"{'$' if abs_col else ''}{c}{'$' if abs_row else ''}{row}"


def qsheet(name: str) -> str:
    """Sheet name as it must appear in a formula."""
    if name.replace("_", "").isalnum() and not name[0].isdigit():
        return name
    return "'" + name.replace("'", "''") + "'"


@dataclass
class SheetKit:
    book: "Book"
    ws: Any
    name: str
    rows: dict[str, int] = field(default_factory=dict)
    cols: dict[str, str] = field(default_factory=dict)
    n_inputs: int = 0
    n_formulas: int = 0

    # ---- registry -------------------------------------------------------------------------
    def reg_row(self, key: str, row: int) -> int:
        if key in self.rows and self.rows[key] != row:
            raise KeyError(f"{self.name}: row key {key!r} already registered at {self.rows[key]}")
        self.rows[key] = row
        return row

    def reg_col(self, key: str, col: int | str) -> str:
        letter = get_column_letter(col) if isinstance(col, int) else col
        if key in self.cols and self.cols[key] != letter:
            raise KeyError(f"{self.name}: column key {key!r} already registered at {self.cols[key]}")
        self.cols[key] = letter
        return letter

    def row(self, key: str) -> int:
        try:
            return self.rows[key]
        except KeyError:
            raise KeyError(f"{self.name}: unknown row key {key!r}") from None

    def col(self, key: str) -> str:
        try:
            return self.cols[key]
        except KeyError:
            raise KeyError(f"{self.name}: unknown column key {key!r}") from None

    def ref(self, row_key: str | int, col_key: str, *, external: bool = True,
            abs_row: bool = True, abs_col: bool = True) -> str:
        """A1 reference to (row_key, col_key); with the sheet prefix when external."""
        r = row_key if isinstance(row_key, int) else self.row(row_key)
        c = self.cols.get(col_key, col_key)
        addr = a1(c, r, abs_col, abs_row)
        return f"{qsheet(self.name)}!{addr}" if external else addr

    def rng(self, col_key: str, r1: int, r2: int, *, external: bool = True) -> str:
        c = self.cols.get(col_key, col_key)
        addr = f"${c}${r1}:${c}${r2}"
        return f"{qsheet(self.name)}!{addr}" if external else addr

    # ---- writing --------------------------------------------------------------------------
    def put(self, ref: str, value: Any, kind: str = "calc", fmt: str | None = None,
            note: str | None = None, align: str | None = None, wrap: bool | None = None):
        """Write one cell. Strings starting with '=' are formulas."""
        c = self.ws[ref]
        c.value = value
        st = STYLES[kind]
        c.font = st["font"]
        if "fill" in st:
            c.fill = st["fill"]
        if "border" in st:
            c.border = st["border"]
        if "align" in st:
            c.alignment = st["align"]
        if align or wrap is not None:
            base = c.alignment
            c.alignment = Alignment(horizontal=align or base.horizontal, vertical=base.vertical or "center",
                                    wrap_text=base.wrap_text if wrap is None else wrap)
        if fmt:
            c.number_format = FMT.get(fmt, fmt)
        if note:
            cm = Comment(note, "Lean model build")
            cm.width, cm.height = 320, 110
            c.comment = cm
        is_formula = isinstance(value, str) and value.startswith("=")
        if is_formula:
            self.n_formulas += 1
            if kind in ("input", "data"):
                raise ValueError(f"{self.name}!{ref}: a formula cannot be styled as an input")
        elif kind == "input":
            self.n_inputs += 1
            if not note:
                raise ValueError(f"{self.name}!{ref}: every typed input needs a note (what it is and its source)")
        return c

    def title(self, text: str, subtitle: str | None = None):
        self.put("A1", text, "title")
        self.ws.row_dimensions[1].height = 22
        if subtitle:
            self.put("A2", subtitle, "subtitle")

    def section(self, row: int, text: str, c1: int = 1, c2: int = 12):
        for c in range(c1, c2 + 1):
            self.put(a1(c, row), text if c == c1 else None, "section")
        return row

    def header(self, row: int, labels: Iterable[Any], c1: int = 1, height: float | None = 28):
        for i, lab in enumerate(labels):
            self.put(a1(c1 + i, row), lab, "header")
        if height:
            self.ws.row_dimensions[row].height = height

    def widths(self, spec: dict[str, float]):
        for k, w in spec.items():
            if ":" in k:
                x, y = k.split(":")
                for ci in range(column_index_from_string(x), column_index_from_string(y) + 1):
                    self.ws.column_dimensions[get_column_letter(ci)].width = w
            else:
                self.ws.column_dimensions[k].width = w

    def freeze(self, ref: str):
        self.ws.freeze_panes = ref

    def status_format(self, rng: str):
        """Colour PASS / REVIEW / FAIL text cells."""
        ws = self.ws
        first = rng.split(":")[0].replace("$", "")
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{first}="PASS"'], font=Font(name=FONT_NAME, size=FONT_SIZE, bold=True, color="006100"), fill=PatternFill("solid", bgColor="C6EFCE")))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{first}="FAIL"'], font=Font(name=FONT_NAME, size=FONT_SIZE, bold=True, color="9C0006"), fill=PatternFill("solid", bgColor="FFC7CE")))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{first}="REVIEW"'], font=Font(name=FONT_NAME, size=FONT_SIZE, bold=True, color="9C5700"), fill=PatternFill("solid", bgColor="FFEB9C")))

    def dropdown(self, ref: str, options: Iterable[str] | str):
        formula = options if isinstance(options, str) else '"' + ",".join(options) + '"'
        dv = DataValidation(type="list", formula1=formula, allow_blank=False)
        self.ws.add_data_validation(dv)
        dv.add(ref)


class Book:
    """The workbook under construction plus the cross-module registry."""

    def __init__(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.sheets: dict[str, SheetKit] = {}
        self.ties: list[dict[str, Any]] = []      # tie-out anchors: lean cell versus the original workbook's value
        self.checks: list[dict[str, Any]] = []    # in-workbook controls registered by modules

    def sheet(self, name: str, tab: str | None = None, zoom: int = 85, gridlines: bool = False) -> SheetKit:
        if name in self.sheets:
            return self.sheets[name]
        if len(name) > 31:
            raise ValueError(f"sheet name too long: {name}")
        ws = self.wb.create_sheet(name)
        ws.sheet_view.showGridLines = gridlines
        ws.sheet_view.zoomScale = zoom
        if tab:
            ws.sheet_properties.tabColor = tab
        sk = SheetKit(self, ws, name)
        self.sheets[name] = sk
        return sk

    def __getitem__(self, name: str) -> SheetKit:
        return self.sheets[name]

    def name(self, name: str, ref: str):
        """Workbook-level defined name; ref must include the sheet, e.g. Config!$C$4."""
        self.wb.defined_names[name] = DefinedName(name, attr_text=ref)

    def tie(self, label: str, lean_ref: str, source_ref: str, expected: Any, tol: float = 0.005, group: str = ""):
        """Register a tie-out: lean_ref ('Sheet!A1') must equal the original workbook's source_ref value."""
        self.ties.append(dict(label=label, lean=lean_ref, source=source_ref, expected=expected, tol=tol, group=group))

    def check(self, check_id: str, description: str, status_ref: str, group: str = ""):
        self.checks.append(dict(id=check_id, description=description, ref=status_ref, group=group))

    def save(self, path: str):
        self.wb.save(path)
