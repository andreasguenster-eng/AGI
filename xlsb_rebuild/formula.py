"""Parsed-formula (rgce / rgcb) decoder -> canonical SpreadsheetML formula text.

Implements the BIFF12 formula grammar of [MS-XLSB] 2.5.98 (Rgce, Ptg tokens,
RgbExtra).  The output is the text Excel writes inside ``<f>`` in an .xlsx:
no leading ``=``, English function names, ``,`` as argument separator,
``_xlfn.`` / ``_xlpm.`` prefixes kept, sheet names quoted when required.

The token stream is reverse-polish.  Parentheses are explicit tokens
(``PtgParen``), so the text is rebuilt by simple stack concatenation and no
operator-precedence logic is needed.  White space typed by the author is
stored in ``PtgAttrSpace`` tokens and is reproduced.

Design rules
------------
* No token is skipped silently.  Anything this module does not fully
  understand raises :class:`FormulaError`; callers record the failure per
  cell instead of emitting wrong text.
* Every length is checked: the decoder must consume ``rgce`` and ``rgcb``
  exactly and leave exactly one operand on the stack.

Reference modes
---------------
``MODE_CELL``    ordinary cell formula; ``PtgRef``/``PtgArea`` carry absolute
                 coordinates, the relative flags only decide where ``$`` goes.
``MODE_SHARED``  body of a ``BrtShrFmla``; ``PtgRefN``/``PtgAreaN`` carry
                 offsets from the *host* cell for the components flagged
                 relative (wrapping at the sheet edge).
``MODE_NAME``    defined-name formula; relative components are offsets from
                 the cell that uses the name.  They are resolved against A1,
                 which is what Excel writes in ``<definedName>``.
"""
from __future__ import annotations

import re
import struct
from dataclasses import dataclass, field
from decimal import Decimal
from typing import Dict, List, Optional, Tuple

from biff12 import ERROR_LITERALS, MAX_COL, MAX_ROW, col_name
from ftab import FTAB, IFTAB_USER_DEFINED

MODE_CELL = 0
MODE_SHARED = 1
MODE_NAME = 2

_ROW_MASK = MAX_ROW - 1  # 0xFFFFF
_COL_MASK = MAX_COL - 1  # 0x3FFF
_LAST_ROW = MAX_ROW - 1
_LAST_COL = MAX_COL - 1

_unpack_ref = struct.Struct("<IH").unpack_from  # row, col+flags
_unpack_area = struct.Struct("<IIHH").unpack_from  # rowFirst, rowLast, colFirst, colLast
_unpack_ref3d = struct.Struct("<HIH").unpack_from
_unpack_area3d = struct.Struct("<HIIHH").unpack_from
_u16 = struct.Struct("<H").unpack_from
_u32 = struct.Struct("<I").unpack_from
_i32 = struct.Struct("<i").unpack_from
_f64 = struct.Struct("<d").unpack_from


class FormulaError(ValueError):
    """The token stream could not be decoded faithfully."""


# --------------------------------------------------------------------------
# Workbook-level context needed to print names and 3-D references
# --------------------------------------------------------------------------
@dataclass
class SupLink:
    """One supporting link (entry between BrtBeginExternals/BrtEndExternals).

    ``kind``       'self' (BrtSupSelf), 'same' (BrtSupSame), 'book'
                   (BrtSupBookSrc: external workbook or .xla add-in) or
                   another record name for kinds this package only lists.
    ``ext_index``  1-based external-link number, i.e. the ``n`` of ``[n]`` in
                   formula text; ``None`` for self/same.
    ``sheet_names`` / ``names``  tab names and defined names of an external
                   book, read from its externalLink part.
    """

    kind: str
    target: Optional[str] = None
    ext_index: Optional[int] = None
    sheet_names: List[str] = field(default_factory=list)
    names: List[str] = field(default_factory=list)


@dataclass
class FormulaContext:
    """Everything a formula needs from workbook.bin to be printed."""

    sheet_names: List[str]
    #: ``(text, scope, is_future_function)`` per BrtName, in file order; PtgName
    #: indexes it 1-based.  ``is_future_function`` is true for the hidden
    #: ``_xlfn.*`` function names (fFutureFunction and fFunc both set).
    names: List[Tuple[str, Optional[int], bool]]
    #: BrtExternSheet entries: (supporting-link index, first sheet, last sheet).
    xti: List[Tuple[int, int, int]]
    sups: List[SupLink]
    _prefix_cache: Dict[int, str] = field(default_factory=dict, repr=False)

    def sheet_prefix(self, ixti: int) -> str:
        """Text placed before a 3-D reference, including the trailing ``!``."""
        cached = self._prefix_cache.get(ixti)
        if cached is not None:
            return cached
        if ixti >= len(self.xti):
            raise FormulaError(f"ixti {ixti} outside BrtExternSheet ({len(self.xti)} entries)")
        sup_index, first, last = self.xti[ixti]
        if sup_index >= len(self.sups):
            raise FormulaError(f"xti {ixti} points at missing supporting link {sup_index}")
        sup = self.sups[sup_index]
        if sup.kind == "self":
            book = ""
            tabs = self.sheet_names
        elif sup.kind == "book":
            book = f"[{sup.ext_index}]"
            tabs = sup.sheet_names
        else:
            raise FormulaError(f"3-D reference through unsupported supporting link kind {sup.kind!r}")
        if first == -1 or last == -1:
            # Reference to a deleted sheet.
            text = f"{book}#REF!"
        elif first < 0 or last < 0:
            raise FormulaError(f"xti {ixti} has scope marker {first}/{last}, not a sheet range")
        else:
            if first >= len(tabs) or last >= len(tabs):
                raise FormulaError(f"xti {ixti} sheet index {first}:{last} out of range")
            if first == last:
                text = quote_sheet(tabs[first], book) + "!"
            else:
                text = quote_sheet_range(tabs[first], tabs[last], book) + "!"
        self._prefix_cache[ixti] = text
        return text

    def name_text(self, index1: int, host_sheet: Optional[int]) -> str:
        """Text of ``PtgName`` (1-based index into the BrtName list)."""
        if not 1 <= index1 <= len(self.names):
            raise FormulaError(f"PtgName index {index1} outside the name table")
        text, scope, _ = self.names[index1 - 1]
        if scope is not None and scope != host_sheet:
            # A sheet-scoped name seen from elsewhere must be qualified.
            return f"{quote_sheet(self.sheet_names[scope])}!{text}"
        return text

    def namex_text(self, ixti: int, index1: int) -> str:
        """Text of ``PtgNameX`` (name reached through a supporting link)."""
        if ixti >= len(self.xti):
            raise FormulaError(f"ixti {ixti} outside BrtExternSheet ({len(self.xti)} entries)")
        sup_index, first, last = self.xti[ixti]
        if sup_index >= len(self.sups):
            raise FormulaError(f"xti {ixti} points at missing supporting link {sup_index}")
        sup = self.sups[sup_index]
        if sup.kind == "self":
            if not 1 <= index1 <= len(self.names):
                raise FormulaError(f"PtgNameX index {index1} outside the name table")
            text = self.names[index1 - 1][0]
            if first == -2:
                # Explicit workbook-level qualification, written "[0]!Name".
                return f"[0]!{text}"
            if first < 0 or first != last:
                raise FormulaError(f"PtgNameX through xti {ixti} with sheet range {first}:{last}")
            return f"{quote_sheet(self.sheet_names[first])}!{text}"
        if sup.kind == "book":
            if not 1 <= index1 <= len(sup.names):
                raise FormulaError(
                    f"PtgNameX index {index1} outside the {len(sup.names)} names of external link {sup.ext_index}"
                )
            text = sup.names[index1 - 1]
            book = f"[{sup.ext_index}]"
            if first == -2:
                return f"{book}!{text}"
            if first < 0 or first != last or first >= len(sup.sheet_names):
                raise FormulaError(f"PtgNameX through xti {ixti} with sheet range {first}:{last}")
            return f"{quote_sheet(sup.sheet_names[first], book)}!{text}"
        raise FormulaError(f"PtgNameX through unsupported supporting link kind {sup.kind!r}")


# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------
_A1_LIKE = re.compile(r"^([A-Za-z]{1,3})([0-9]{1,7})$")
_R1C1_LIKE = re.compile(r"^(?:[Rr][0-9]*(?:[Cc][0-9]*)?|[Cc][0-9]*)$")


def sheet_name_needs_quotes(name: str) -> bool:
    """True when Excel wraps this sheet name in single quotes in a formula.

    Quotes are needed when the name is not a plain identifier (letters,
    digits, ``_`` and ``.``, not starting with a digit or ``.``), or when it
    could be read as a cell reference (``AB12``, ``R1C1``, ``RC``) or a
    boolean.  This mirrors Excel's behaviour for the usual cases; quoting a
    name that does not strictly need it is always valid formula syntax.
    """
    if not name:
        return True
    first = name[0]
    if first.isdigit() or first == ".":
        return True
    for ch in name:
        if not (ch.isalnum() or ch == "_" or ch == "."):
            return True
    m = _A1_LIKE.match(name)
    if m:
        letters, digits = m.group(1).upper(), int(m.group(2))
        colnum = 0
        for ch in letters:
            colnum = colnum * 26 + (ord(ch) - 64)
        if colnum <= MAX_COL and 1 <= digits <= MAX_ROW:
            return True
    if _R1C1_LIKE.match(name):
        return True
    if name.upper() in ("TRUE", "FALSE"):
        return True
    return False


def quote_sheet(name: str, book: str = "") -> str:
    """``Sheet1`` / ``'My Sheet'`` / ``[1]Sheet1`` / ``'[1]My Sheet'``."""
    if sheet_name_needs_quotes(name):
        return "'" + book + name.replace("'", "''") + "'"
    return book + name


def quote_sheet_range(first: str, last: str, book: str = "") -> str:
    """``Sheet1:Sheet3`` or ``'First Tab:Last Tab'`` for a 3-D sheet span."""
    if sheet_name_needs_quotes(first) or sheet_name_needs_quotes(last):
        return "'" + book + first.replace("'", "''") + ":" + last.replace("'", "''") + "'"
    return f"{book}{first}:{last}"


def format_number(x: float) -> str:
    """Text of a numeric literal: the shortest digits that round-trip the double.

    Integers are written without ``.0``.  Other values use plain decimal
    notation while the exponent is moderate (``0.00005``, ``1234.5``) and
    Excel-style scientific notation beyond that (``9.99E+15``, ``1E-12``).
    """
    if x != x or x in (float("inf"), float("-inf")):
        raise FormulaError(f"non-finite number {x!r} in formula")
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    value = Decimal(repr(x))  # repr() is the shortest round-trip form
    exponent = value.adjusted()
    if -10 <= exponent < 15:
        return format(value, "f")
    sign, digits, _ = value.as_tuple()
    text = "".join(map(str, digits)).rstrip("0") or "0"
    mantissa = text[0] + ("." + text[1:] if len(text) > 1 else "")
    return f"{'-' if sign else ''}{mantissa}E{'+' if exponent >= 0 else '-'}{abs(exponent)}"


def quote_string(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


def _error_literal(code: int) -> str:
    try:
        return ERROR_LITERALS[code]
    except KeyError:
        raise FormulaError(f"unknown error code 0x{code:02X}") from None


_BINARY_OPS = {
    0x03: "+",
    0x04: "-",
    0x05: "*",
    0x06: "/",
    0x07: "^",
    0x08: "&",
    0x09: "<",
    0x0A: "<=",
    0x0B: "=",
    0x0C: ">=",
    0x0D: ">",
    0x0E: "<>",
    0x0F: " ",  # PtgIsect: intersection
    0x10: ",",  # PtgUnion
    0x11: ":",  # PtgRange
}


class _Callee(str):
    """Operand text that may legitimately be the callee of a PtgFuncVar 0x00FF
    call: produced directly by a PtgName / PtgNameX token, or the result of a
    call or parenthesised expression (a LAMBDA being invoked)."""

    __slots__ = ()


class _FutureName(_Callee):
    """Operand text of a PtgName that refers to an ``_xlfn.`` future function."""

    __slots__ = ()


class _DisplacedCallee(FormulaError):
    """Internal: the strict reverse-polish reading mis-pairs a future-function
    name with its call (see ``decode_formula``)."""


#: (min, max) argument counts of future functions, used only to validate the
#: repair of a displaced callee.  ``None`` = unbounded.
_FUTURE_ARITY = {
    "_xlfn.SINGLE": (1, 1),
    "_xlfn.ISFORMULA": (1, 1),
    "_xlfn.IFERROR": (2, 2),
    "_xlfn.IFNA": (2, 2),
    "_xlfn.UNIQUE": (1, 3),
    "_xlfn._xlws.SORT": (1, 4),
    "_xlfn._xlws.FILTER": (2, 3),
    "_xlfn.SEQUENCE": (1, 4),
    "_xlfn.XMATCH": (2, 4),
    "_xlfn.XLOOKUP": (3, 6),
    "_xlfn.TEXTJOIN": (3, None),
    "_xlfn.CONCAT": (1, None),
    "_xlfn.LET": (3, None),
    "_xlfn.LAMBDA": (1, None),
    "_xlfn.MAP": (2, None),
    "_xlfn.SHEET": (0, 1),
    "_xlfn.SHEETS": (0, 1),
    "_xlfn.AVERAGEIF": (2, 3),
    "_xlfn.SUMIFS": (3, None),
    "_xlfn.COUNTIFS": (2, None),
    "_xlfn.AGGREGATE": (3, None),
    "_xlfn.ANCHORARRAY": (1, 1),
}


def _cell_text(r: int, c: int, rrel: int, crel: int) -> str:
    return f"{'' if crel else '$'}{col_name(c)}{'' if rrel else '$'}{r + 1}"


def _area_text(r1: int, r2: int, c1: int, c2: int, rrel1: int, rrel2: int, crel1: int, crel2: int) -> str:
    if c1 == 0 and c2 == _LAST_COL:
        # Whole rows: "8:8", "$3:$5".
        return f"{'' if rrel1 else '$'}{r1 + 1}:{'' if rrel2 else '$'}{r2 + 1}"
    if r1 == 0 and r2 == _LAST_ROW:
        # Whole columns: "$D:$D".
        return f"{'' if crel1 else '$'}{col_name(c1)}:{'' if crel2 else '$'}{col_name(c2)}"
    return (
        f"{'' if crel1 else '$'}{col_name(c1)}{'' if rrel1 else '$'}{r1 + 1}:"
        f"{'' if crel2 else '$'}{col_name(c2)}{'' if rrel2 else '$'}{r2 + 1}"
    )


def _resolve_area(
    raw: Tuple[int, int, int, int], row: int, col: int, offsets: bool
) -> Tuple[int, int, int, int, int, int, int, int]:
    """Turn the four raw fields of an area token into coordinates and flags.

    ``offsets`` is true for tokens whose relative components are stored as
    offsets (PtgAreaN, and every area in a defined name).  A span that covers
    all rows (0..1048575) or all columns (0..16383) is stored literally even
    when flagged relative, so it is never shifted.
    """
    r1, r2, cw1, cw2 = raw
    c1 = cw1 & _COL_MASK
    c2 = cw2 & _COL_MASK
    crel1 = cw1 & 0x4000
    rrel1 = cw1 & 0x8000
    crel2 = cw2 & 0x4000
    rrel2 = cw2 & 0x8000
    if offsets:
        if not (r1 == 0 and r2 == _LAST_ROW):
            if rrel1:
                r1 = (row + r1) & _ROW_MASK
            if rrel2:
                r2 = (row + r2) & _ROW_MASK
        if not (c1 == 0 and c2 == _LAST_COL):
            if crel1:
                c1 = (col + c1) & _COL_MASK
            if crel2:
                c2 = (col + c2) & _COL_MASK
    if r1 > _LAST_ROW or r2 > _LAST_ROW:
        raise FormulaError(f"area row {r1}:{r2} beyond the sheet")
    return r1, r2, c1, c2, rrel1, rrel2, crel1, crel2


def _read_array_constant(rgcb: bytes, pos: int) -> Tuple[str, int]:
    """PtgExtraArray ([MS-XLSB] 2.5.98.35): rows, cols, then SerAr values."""
    try:
        rows, cols = struct.unpack_from("<ii", rgcb, pos)
        pos += 8
        if rows <= 0 or cols <= 0:
            raise FormulaError(f"array constant with {rows} rows x {cols} columns")
        row_texts: List[str] = []
        for _ in range(rows):
            items: List[str] = []
            for _ in range(cols):
                kind = rgcb[pos]
                pos += 1
                if kind == 0x00:  # SerNum
                    items.append(format_number(_f64(rgcb, pos)[0]))
                    pos += 8
                elif kind == 0x01:  # SerStr
                    cch = _u16(rgcb, pos)[0]
                    pos += 2
                    end = pos + 2 * cch
                    if end > len(rgcb):
                        raise FormulaError("array string runs past rgcb")
                    items.append(quote_string(rgcb[pos:end].decode("utf-16-le")))
                    pos = end
                elif kind == 0x02:  # SerBool
                    items.append("TRUE" if rgcb[pos] else "FALSE")
                    pos += 1
                elif kind == 0x04:  # SerErr: error byte + 3 reserved bytes
                    items.append(_error_literal(rgcb[pos]))
                    pos += 4
                else:
                    raise FormulaError(f"unknown array element type 0x{kind:02X}")
            row_texts.append(",".join(items))
    except (IndexError, struct.error):
        raise FormulaError("array constant runs past rgcb") from None
    return "{" + ";".join(row_texts) + "}", pos


def decode_formula(
    rgce: bytes,
    rgcb: bytes,
    ctx: FormulaContext,
    row: int = 0,
    col: int = 0,
    sheet: Optional[int] = None,
    mode: int = MODE_CELL,
    notes: Optional[List[str]] = None,
) -> str:
    """Decode one parsed formula to canonical text.

    ``row``/``col`` are the zero-based coordinates of the host cell (used for
    relative tokens of shared formulas); ``sheet`` is the zero-based index of
    the host sheet (used to decide whether a sheet-scoped name needs a
    qualifier).  Raises :class:`FormulaError` on anything not understood.

    Displaced future-function names
    -------------------------------
    A call to an ``_xlfn.`` function is stored as ``PtgName(callee)``, the
    arguments, then ``PtgFuncVar(iftab=0x00FF)``; in reverse-polish order the
    callee is the first operand of the call.  Excel has been observed to write
    the callee name *late*, immediately before a ``PtgMemFunc`` inside the
    first argument (e.g. for ``UNIQUE(a&b&x:INDEX(...))``), so that a strict
    stack reading pairs the name with the wrong operator and yields text that
    is not a formula at all.  The strict reading is always tried first and is
    used whenever every future-function name ends up as the callee of a call.
    Otherwise the formula is decoded again treating future-function names as
    call markers (matched last-in-first-out with the 0x00FF calls, argument
    counts validated against the known signatures).  When that fallback is
    used a line is appended to ``notes`` so the caller can record it; without
    a ``notes`` list the fallback is refused and the error is raised.
    """
    try:
        try:
            return _decode(rgce, rgcb, ctx, row, col, sheet, mode, False)
        except _DisplacedCallee as exc:
            if notes is None:
                raise FormulaError(str(exc)) from None
            text = _decode(rgce, rgcb, ctx, row, col, sheet, mode, True)
            notes.append(f"displaced future-function name repaired ({exc})")
            return text
    except (IndexError, struct.error):
        raise FormulaError("token stream truncated") from None
    except UnicodeDecodeError as exc:
        raise FormulaError(f"bad UTF-16 in formula string: {exc}") from None


def _decode(
    rgce: bytes,
    rgcb: bytes,
    ctx: FormulaContext,
    row: int,
    col: int,
    sheet: Optional[int],
    mode: int,
    marker_mode: bool,
) -> str:
    n = len(rgce)
    pos = 0
    xpos = 0  # cursor in rgcb (extra data is stored in token order)
    stack: List[str] = []
    push = stack.append
    pop = stack.pop
    # Pending white space from PtgAttrSpace tokens.
    ws = ""  # before the next token (types 0, 1, 6)
    ws_open = ""  # before the next "("  (types 2, 3)
    ws_close = ""  # before the next ")"  (types 4, 5)
    name_mode = mode == MODE_NAME
    if name_mode:
        row = col = 0
    # Book-keeping for future-function names (see decode_formula).
    future_seen = 0  # PtgName tokens naming an _xlfn. function
    future_called = 0  # ... of which were consumed as the callee of a call
    markers: List[Tuple[str, int]] = []  # marker mode: (name text, stack depth when seen)
    names = ctx.names

    while pos < n:
        ptg = rgce[pos]
        pos += 1
        if ptg >= 0x20:
            if ptg >= 0x80:
                raise FormulaError(f"invalid ptg 0x{ptg:02X}")
            base = (ptg & 0x1F) | 0x20
            # ---- operands with a data class (reference / value / array) ----
            if base == 0x24:  # PtgRef
                r, cw = _unpack_ref(rgce, pos)
                pos += 6
                c = cw & _COL_MASK
                if name_mode:
                    r &= _ROW_MASK
                elif r > _LAST_ROW:
                    raise FormulaError(f"PtgRef row {r} beyond the sheet")
                text = _cell_text(r, c, cw & 0x8000, cw & 0x4000)
            elif base == 0x22:  # PtgFuncVar
                argc = rgce[pos]
                iftab = _u16(rgce, pos + 1)[0]
                pos += 3
                if argc & 0x80:
                    raise FormulaError("PtgFuncVar with reserved high bit of cparams set")
                if iftab & 0x8000:
                    raise FormulaError(f"command-equivalent function (Cetab 0x{iftab & 0x7FFF:04X}) not supported")
                fname = None
                if iftab == IFTAB_USER_DEFINED:
                    # Callee is the first operand: a PtgName (_xlfn.* future
                    # function, VBA function), a PtgNameX (add-in function) or
                    # a call / parenthesised expression yielding a LAMBDA.
                    if argc == 0:
                        raise FormulaError("user-defined function call without a callee operand")
                    if marker_mode and markers and markers[-1][1] > len(stack) - argc:
                        # Repair mode: the innermost open future-function name
                        # is the callee.  It was never pushed, so the call
                        # owns only argc-1 operands.  (A marker seen at stack
                        # depth d is the callee exactly when d is above the
                        # depth an operand callee would sit at.)
                        fname = markers.pop()[0]
                        argc -= 1
                if argc > len(stack):
                    raise FormulaError("PtgFuncVar pops more operands than available")
                if argc:
                    args = stack[-argc:]
                    del stack[-argc:]
                else:
                    args = []
                if fname is not None:
                    low, high = _FUTURE_ARITY.get(fname.strip(), (0, None))
                    if len(args) < low or (high is not None and len(args) > high):
                        raise FormulaError(f"cannot repair displaced callee: {fname.strip()} with {len(args)} arguments")
                elif iftab == IFTAB_USER_DEFINED:
                    fname = args[0]
                    kind = type(fname)
                    if kind is _FutureName:
                        future_called += 1
                    elif kind is not _Callee:
                        raise _DisplacedCallee("the callee of a user-defined call is not a name or call")
                    del args[0]
                else:
                    try:
                        fname = FTAB[iftab][0]
                    except KeyError:
                        raise FormulaError(f"unknown function index 0x{iftab:04X}") from None
                text = _Callee(f"{fname}{ws_open}({','.join(args)}{ws_close})")
                ws_open = ws_close = ""
            elif base == 0x21:  # PtgFunc
                iftab = _u16(rgce, pos)[0]
                pos += 2
                try:
                    fname, argc_fixed = FTAB[iftab]
                except KeyError:
                    raise FormulaError(f"unknown function index 0x{iftab:04X}") from None
                if argc_fixed is None:
                    raise FormulaError(f"PtgFunc used with variable-argument function {fname}")
                if argc_fixed > len(stack):
                    raise FormulaError("PtgFunc pops more operands than available")
                if argc_fixed:
                    args = stack[-argc_fixed:]
                    del stack[-argc_fixed:]
                    text = f"{fname}{ws_open}({','.join(args)}{ws_close})"
                else:
                    text = f"{fname}{ws_open}({ws_close})"
                ws_open = ws_close = ""
            elif base == 0x25:  # PtgArea
                raw = _unpack_area(rgce, pos)
                pos += 12
                text = _area_text(*_resolve_area(raw, row, col, name_mode))
            elif base == 0x23:  # PtgName
                index1 = _u32(rgce, pos)[0]
                pos += 4
                text = ctx.name_text(index1, sheet)
                if names[index1 - 1][2]:
                    if marker_mode:
                        markers.append((ws + text, len(stack)))
                        ws = ""
                        continue
                    future_seen += 1
                    text = _FutureName(text)
                else:
                    text = _Callee(text)
            elif base == 0x3A:  # PtgRef3d
                ixti, r, cw = _unpack_ref3d(rgce, pos)
                pos += 8
                if name_mode:
                    r &= _ROW_MASK
                elif r > _LAST_ROW:
                    raise FormulaError(f"PtgRef3d row {r} beyond the sheet")
                text = ctx.sheet_prefix(ixti) + _cell_text(r, cw & _COL_MASK, cw & 0x8000, cw & 0x4000)
            elif base == 0x3B:  # PtgArea3d
                ixti = _u16(rgce, pos)[0]
                raw = _unpack_area(rgce, pos + 2)
                pos += 14
                text = ctx.sheet_prefix(ixti) + _area_text(*_resolve_area(raw, row, col, name_mode))
            elif base == 0x2C:  # PtgRefN (relative components are offsets)
                r, cw = _unpack_ref(rgce, pos)
                pos += 6
                c = cw & _COL_MASK
                if cw & 0x8000:
                    r = (row + r) & _ROW_MASK
                elif r > _LAST_ROW:
                    raise FormulaError(f"PtgRefN row {r} beyond the sheet")
                if cw & 0x4000:
                    c = (col + c) & _COL_MASK
                text = _cell_text(r, c, cw & 0x8000, cw & 0x4000)
            elif base == 0x2D:  # PtgAreaN
                raw = _unpack_area(rgce, pos)
                pos += 12
                text = _area_text(*_resolve_area(raw, row, col, True))
            elif base == 0x39:  # PtgNameX
                ixti = _u16(rgce, pos)[0]
                text = _Callee(ctx.namex_text(ixti, _u32(rgce, pos + 2)[0]))
                pos += 6
            elif base == 0x20:  # PtgArray: 14 unused bytes in BIFF12, values in rgcb
                pos += 14
                text, xpos = _read_array_constant(rgcb, xpos)
            elif base == 0x2A:  # PtgRefErr
                pos += 6
                text = "#REF!"
            elif base == 0x2B:  # PtgAreaErr
                pos += 12
                text = "#REF!"
            elif base == 0x3C:  # PtgRefErr3d
                text = ctx.sheet_prefix(_u16(rgce, pos)[0]) + "#REF!"
                pos += 8
            elif base == 0x3D:  # PtgAreaErr3d
                text = ctx.sheet_prefix(_u16(rgce, pos)[0]) + "#REF!"
                pos += 14
            elif base == 0x29:  # PtgMemFunc: cce of the sub-expression that follows
                pos += 2
                continue
            elif base == 0x26:  # PtgMemArea: cached rectangles live in rgcb
                pos += 6
                count = _u32(rgcb, xpos)[0]
                xpos += 4 + 16 * count
                if xpos > len(rgcb):
                    raise FormulaError("PtgMemArea extra data runs past rgcb")
                continue
            elif base == 0x27 or base == 0x28:  # PtgMemErr / PtgMemNoMem
                pos += 6
                continue
            else:
                raise FormulaError(f"unsupported ptg 0x{ptg:02X}")
            if ws:
                text = type(text)(ws + text)  # keep the _Callee / _FutureName tag
                ws = ""
            push(text)
            continue

        # ---- unclassified tokens (0x01..0x1F) ----
        if ptg == 0x1E:  # PtgInt
            text = str(_u16(rgce, pos)[0])
            pos += 2
        elif ptg == 0x17:  # PtgStr: cch (u16) + UTF-16LE
            cch = _u16(rgce, pos)[0]
            pos += 2
            end = pos + 2 * cch
            if end > n:
                raise FormulaError("PtgStr runs past rgce")
            text = quote_string(rgce[pos:end].decode("utf-16-le"))
            pos = end
        elif 0x03 <= ptg <= 0x11:  # binary operators
            if len(stack) < 2:
                raise FormulaError("binary operator with fewer than two operands")
            right = pop()
            left = pop()
            push(f"{left}{ws}{_BINARY_OPS[ptg]}{right}")
            ws = ""
            continue
        elif ptg == 0x15:  # PtgParen
            if not stack:
                raise FormulaError("PtgParen without operand")
            push(_Callee(f"{ws}{ws_open}({pop()}{ws_close})"))
            ws = ws_open = ws_close = ""
            continue
        elif ptg == 0x19:  # PtgAttr*
            attr = rgce[pos]
            pos += 1
            if attr == 0x40 or attr == 0x41:  # PtgAttrSpace / PtgAttrSpaceSemi
                space_type = rgce[pos]
                count = rgce[pos + 1]
                pos += 2
                if space_type == 0 or space_type == 6:  # spaces before the next token / after "="
                    ws += " " * count
                elif space_type == 1:  # line breaks before the next token
                    ws += "\n" * count
                elif space_type == 2:  # spaces before "("
                    ws_open += " " * count
                elif space_type == 3:  # line breaks before "("
                    ws_open += "\n" * count
                elif space_type == 4:  # spaces before ")"
                    ws_close += " " * count
                elif space_type == 5:  # line breaks before ")"
                    ws_close += "\n" * count
                else:
                    raise FormulaError(f"unknown PtgAttrSpace type {space_type}")
            elif attr == 0x10:  # PtgAttrSum: SUM with one argument
                pos += 2
                if not stack:
                    raise FormulaError("PtgAttrSum without operand")
                push(f"{ws}SUM{ws_open}({pop()}{ws_close})")
                ws = ws_open = ws_close = ""
            elif attr in (0x01, 0x02, 0x08, 0x80):
                # PtgAttrSemi (volatile marker), PtgAttrIf, PtgAttrGoto,
                # PtgAttrIfError: evaluation shortcuts, no text.
                pos += 2
            elif attr == 0x04:  # PtgAttrChoose: jump table
                c_offset = _u16(rgce, pos)[0]
                pos += 2 + 2 * (c_offset + 1)
            else:
                raise FormulaError(f"unsupported PtgAttr 0x{attr:02X}")
            continue
        elif ptg == 0x16:  # PtgMissArg
            text = ""
        elif ptg == 0x1F:  # PtgNum
            text = format_number(_f64(rgce, pos)[0])
            pos += 8
        elif ptg == 0x1D:  # PtgBool
            text = "TRUE" if rgce[pos] else "FALSE"
            pos += 1
        elif ptg == 0x1C:  # PtgErr
            text = _error_literal(rgce[pos])
            pos += 1
        elif ptg == 0x13 or ptg == 0x12:  # PtgUminus / PtgUplus
            if not stack:
                raise FormulaError("unary operator without operand")
            push(f"{ws}{'-' if ptg == 0x13 else '+'}{pop()}")
            ws = ""
            continue
        elif ptg == 0x14:  # PtgPercent
            if not stack:
                raise FormulaError("percent operator without operand")
            push(f"{pop()}{ws}%")
            ws = ""
            continue
        elif ptg == 0x01:
            raise FormulaError("PtgExp must be resolved by the caller (shared/array formula link)")
        elif ptg == 0x02:
            raise FormulaError("PtgTbl (data table) is not supported")
        elif ptg == 0x18:
            eptg = rgce[pos]
            raise FormulaError(f"extended ptg 0x18/0x{eptg:02X} (PtgList / PtgSxName) is not supported")
        else:
            raise FormulaError(f"unsupported ptg 0x{ptg:02X}")
        if ws:
            text = ws + text
            ws = ""
        push(text)

    if pos != n:
        raise FormulaError("token stream overran rgce")
    if len(stack) != 1:
        raise FormulaError(f"formula left {len(stack)} operands on the stack")
    if xpos != len(rgcb):
        raise FormulaError(f"rgcb has {len(rgcb) - xpos} unconsumed bytes")
    if markers:
        raise FormulaError(f"cannot repair displaced callee: {len(markers)} future-function names left without a call")
    if future_called != future_seen:
        # A future-function name was consumed by something other than its own
        # call: the strict reading is wrong even though the stack balanced.
        raise _DisplacedCallee(f"{future_seen - future_called} future-function name(s) not used as a callee")
    result = stack[0]
    if ws or ws_open or ws_close:
        # Trailing white space after the last token (Excel keeps it).
        result += ws + ws_open + ws_close
    return result


def ptg_exp_target(rgce: bytes, rgcb: bytes) -> Optional[Tuple[int, int]]:
    """If the formula is a lone ``PtgExp``, return the (row, col) it points at.

    ``PtgExp`` ([MS-XLSB] 2.5.98.61) links a cell to the ``BrtShrFmla`` or
    ``BrtArrFmla`` that holds its real formula.  The row is in ``rgce``; the
    column is the ``PtgExtraCol`` in ``rgcb``.
    """
    if len(rgce) == 5 and rgce[0] == 0x01:
        if len(rgcb) != 4:
            raise FormulaError(f"PtgExp with {len(rgcb)} bytes of extra data, expected 4")
        return _u32(rgce, 1)[0], _u32(rgcb, 0)[0]
    return None

