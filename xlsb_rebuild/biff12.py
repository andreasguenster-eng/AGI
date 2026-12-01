"""BIFF12 record framing and primitive readers ([MS-XLSB] 2.1.4, 2.5.*).

An .xlsb part is a flat sequence of records.  Each record is

    record id   1 or 2 bytes  (7 payload bits per byte, high bit = "one more byte")
    length      1 to 4 bytes  (7 payload bits per byte, high bit = "one more byte")
    payload     ``length`` bytes

Record ids are reported in the numbering used by the specification
(``BrtFmlaNum`` = 9, ``BrtBeginSheet`` = 129, ``BrtShrFmla`` = 427, ...).

Only the standard library is used.  Everything here is pure parsing: no value
read from a workbook is ever evaluated or executed.
"""
from __future__ import annotations

import struct
from typing import Iterator, Tuple

# --------------------------------------------------------------------------
# Record ids used by this package (spec numbering)
# --------------------------------------------------------------------------
BRT_ROW_HDR = 0
BRT_CELL_BLANK = 1
BRT_CELL_RK = 2
BRT_CELL_ERROR = 3
BRT_CELL_BOOL = 4
BRT_CELL_REAL = 5
BRT_CELL_ST = 6
BRT_CELL_ISST = 7
BRT_FMLA_STRING = 8
BRT_FMLA_NUM = 9
BRT_FMLA_BOOL = 10
BRT_FMLA_ERROR = 11
BRT_SST_ITEM = 19
BRT_NAME = 39
BRT_CELL_META = 49
BRT_VALUE_META = 50
BRT_MDTINFO = 51
BRT_MDB = 54
BRT_CELL_R_STRING = 62
BRT_BEGIN_SHEET_DATA = 145
BRT_END_SHEET_DATA = 146
BRT_WS_DIM = 148
BRT_WB_PROP = 153
BRT_BUNDLE_SH = 156
BRT_CALC_PROP = 157
BRT_BEGIN_SST = 159
BRT_BEGIN_ESMDTINFO = 334
BRT_BEGIN_ESMDB = 336
BRT_END_ESMDB = 337
BRT_BEGIN_EXTERNALS = 353
BRT_SUP_SAME = 354
BRT_SUP_BOOK_SRC = 355
BRT_SUP_SELF = 357
BRT_BEGIN_SUP_BOOK = 360
BRT_PLACEHOLDER_NAME = 361
BRT_EXTERN_SHEET = 362
BRT_SUP_TABS = 362 + 0  # placeholder, real id resolved below
BRT_ARR_FMLA = 426
BRT_SHR_FMLA = 427
BRT_TABLE = 428
BRT_SUP_NAME_START = 577
BRT_SUP_ADDIN = 667

#: Record ids that carry one worksheet cell.
CELL_RECORD_IDS = frozenset(
    (
        BRT_CELL_BLANK,
        BRT_CELL_RK,
        BRT_CELL_ERROR,
        BRT_CELL_BOOL,
        BRT_CELL_REAL,
        BRT_CELL_ST,
        BRT_CELL_ISST,
        BRT_FMLA_STRING,
        BRT_FMLA_NUM,
        BRT_FMLA_BOOL,
        BRT_FMLA_ERROR,
        BRT_CELL_R_STRING,
    )
)

#: Record ids of cells that carry a formula.
FORMULA_RECORD_IDS = frozenset((BRT_FMLA_STRING, BRT_FMLA_NUM, BRT_FMLA_BOOL, BRT_FMLA_ERROR))

#: Error byte -> literal ([MS-XLSB] 2.5.97.2 BErr / 2.5.98.43 FmlaError).
ERROR_LITERALS = {
    0x00: "#NULL!",
    0x07: "#DIV/0!",
    0x0F: "#VALUE!",
    0x17: "#REF!",
    0x1D: "#NAME?",
    0x24: "#NUM!",
    0x2A: "#N/A",
    0x2B: "#GETTING_DATA",
}

MAX_ROW = 1048576  # rows per sheet (2**20)
MAX_COL = 16384  # columns per sheet (2**14)

_u16 = struct.Struct("<H").unpack_from
_u32 = struct.Struct("<I").unpack_from
_i32 = struct.Struct("<i").unpack_from
_f64 = struct.Struct("<d").unpack_from


class Biff12Error(ValueError):
    """Raised when a part is not well-formed BIFF12."""


def iter_records(data: bytes) -> Iterator[Tuple[int, int, int]]:
    """Yield ``(record_id, payload_offset, payload_length)`` for every record.

    The payload is not copied; slice ``data[offset:offset + length]`` on demand.
    Raises :class:`Biff12Error` if the stream is truncated, so a framing slip
    can never go unnoticed.
    """
    pos = 0
    end = len(data)
    while pos < end:
        b = data[pos]
        pos += 1
        rid = b & 0x7F
        if b & 0x80:
            if pos >= end:
                raise Biff12Error("truncated record id at end of stream")
            rid |= (data[pos] & 0x7F) << 7
            pos += 1
        length = 0
        shift = 0
        for _ in range(4):
            if pos >= end:
                raise Biff12Error("truncated record length at end of stream")
            b = data[pos]
            pos += 1
            length |= (b & 0x7F) << shift
            if not b & 0x80:
                break
            shift += 7
        if pos + length > end:
            raise Biff12Error(
                f"record {rid} at offset {pos} claims {length} bytes, only {end - pos} left"
            )
        yield rid, pos, length
        pos += length


# --------------------------------------------------------------------------
# Primitive readers.  All take (buffer, offset) and return (value, new_offset)
# unless noted.
# --------------------------------------------------------------------------
def read_u16(buf: bytes, pos: int) -> int:
    return _u16(buf, pos)[0]


def read_u32(buf: bytes, pos: int) -> int:
    return _u32(buf, pos)[0]


def read_i32(buf: bytes, pos: int) -> int:
    return _i32(buf, pos)[0]


def read_xnum(buf: bytes, pos: int) -> float:
    """Xnum: IEEE-754 binary64, little endian."""
    return _f64(buf, pos)[0]


def read_wide_string(buf: bytes, pos: int) -> Tuple[str, int]:
    """XLWideString: cchCharacters (u32) followed by UTF-16LE code units."""
    cch = _u32(buf, pos)[0]
    pos += 4
    end = pos + 2 * cch
    if end > len(buf):
        raise Biff12Error("XLWideString runs past the end of its record")
    return buf[pos:end].decode("utf-16-le", "surrogatepass"), end


def read_nullable_wide_string(buf: bytes, pos: int) -> Tuple[str | None, int]:
    """XLNullableWideString: like XLWideString, cch 0xFFFFFFFF means NULL."""
    cch = _u32(buf, pos)[0]
    if cch == 0xFFFFFFFF:
        return None, pos + 4
    return read_wide_string(buf, pos)


def decode_rk(raw: int) -> int | float:
    """RkNumber ([MS-XLSB] 2.5.122) -> exact Python number.

    bit 0  fX100  the stored number must be divided by 100
    bit 1  fInt   the upper 30 bits are a signed integer, otherwise they are
                  the 30 most significant bits of a binary64 (low 34 bits zero)

    An integer is returned only when the stored value is an integer that is
    not divided by 100; every other case is a float, computed with one IEEE
    division exactly as Excel does.
    """
    if raw & 2:
        num: int | float = struct.unpack("<i", struct.pack("<I", raw & 0xFFFFFFFC))[0] >> 2
    else:
        num = struct.unpack("<d", struct.pack("<Q", (raw & 0xFFFFFFFC) << 32))[0]
    if raw & 1:
        return num / 100
    return num


def read_rfx(buf: bytes, pos: int) -> Tuple[int, int, int, int]:
    """UncheckedRfX: rwFirst, rwLast, colFirst, colLast (all zero-based)."""
    return struct.unpack_from("<iiii", buf, pos)


# --------------------------------------------------------------------------
# A1 helpers
# --------------------------------------------------------------------------
_COL_CACHE: list[str] = []


def col_name(col0: int) -> str:
    """Zero-based column index -> letters (0 -> A, 16383 -> XFD)."""
    if not _COL_CACHE:
        for i in range(MAX_COL):
            n = i + 1
            s = ""
            while n:
                n, r = divmod(n - 1, 26)
                s = chr(65 + r) + s
            _COL_CACHE.append(s)
    return _COL_CACHE[col0]


def a1(row0: int, col0: int) -> str:
    """Zero-based (row, col) -> relative A1 text."""
    return f"{col_name(col0)}{row0 + 1}"


def rfx_a1(rfx: Tuple[int, int, int, int]) -> str:
    """UncheckedRfX -> 'A1' or 'A1:B2'."""
    r1, r2, c1, c2 = rfx
    first = a1(r1, c1)
    last = a1(r2, c2)
    return first if first == last else f"{first}:{last}"
