"""Check 5 - spot-print hard formulas next to their raw token streams.

Usage: python3 -I check5_spot.py <unzipped_xlsb_dir> <model.sqlite> [--per-kind N]

Prints, for a handful of formulas of each difficult kind, the canonical text
stored in the database followed by a flat disassembly of the token stream
(``rgce``) it was decoded from.  The disassembler below is a plain linear
walk that only names tokens and their raw fields; it does not share the
stack logic of formula.py, so a human can read both and judge the text.

Kinds: Smart View add-in calls, MAP/LAMBDA dynamic arrays, LET, sheet-qualified
(3-D) references, defined names, array constants, shared-formula children far
from their master, implicit intersection (_xlfn.SINGLE).

The output contains workbook content: print it to a terminal or a scratch
file, never into the repository.
"""
from __future__ import annotations

import argparse
import os
import sqlite3
import struct
import sys

_BIN = {0x03: "Add", 0x04: "Sub", 0x05: "Mul", 0x06: "Div", 0x07: "Power", 0x08: "Concat", 0x09: "Lt", 0x0A: "Le",
        0x0B: "Eq", 0x0C: "Ge", 0x0D: "Gt", 0x0E: "Ne", 0x0F: "Isect", 0x10: "Union", 0x11: "Range",
        0x12: "Uplus", 0x13: "Uminus", 0x14: "Percent", 0x15: "Paren", 0x16: "MissArg"}
_ATTR = {0x01: "Semi", 0x02: "If", 0x08: "Goto", 0x10: "Sum", 0x80: "IfError"}
_CLASS = {0x20: "R", 0x40: "V", 0x60: "A"}


def _loc(r, cw):
    return f"row={r},col={cw & 0x3FFF},rowRel={(cw >> 15) & 1},colRel={(cw >> 14) & 1}"


def disassemble(rgce: bytes, rgcb: bytes):
    """Flat token listing; raises ValueError on a token it does not know."""
    out = []
    pos, n = 0, len(rgce)
    while pos < n:
        ptg = rgce[pos]
        pos += 1
        if ptg in _BIN:
            out.append(_BIN[ptg])
        elif ptg == 0x01:
            out.append(f"Exp(row={struct.unpack_from('<I', rgce, pos)[0]},col={struct.unpack_from('<I', rgcb, 0)[0]})")
            pos += 4
        elif ptg == 0x17:
            cch = struct.unpack_from("<H", rgce, pos)[0]
            out.append("Str(" + repr(rgce[pos + 2 : pos + 2 + 2 * cch].decode("utf-16-le")) + ")")
            pos += 2 + 2 * cch
        elif ptg == 0x19:
            attr = rgce[pos]
            if attr in (0x40, 0x41):
                out.append(f"AttrSpace(type={rgce[pos + 1]},n={rgce[pos + 2]})")
                pos += 3
            elif attr == 0x04:
                count = struct.unpack_from("<H", rgce, pos + 1)[0]
                out.append(f"AttrChoose(n={count})")
                pos += 3 + 2 * (count + 1)
            elif attr in _ATTR:
                out.append(f"Attr{_ATTR[attr]}({struct.unpack_from('<H', rgce, pos + 1)[0]})")
                pos += 3
            else:
                raise ValueError(f"attr 0x{attr:02X}")
        elif ptg == 0x1C:
            out.append(f"Err(0x{rgce[pos]:02X})")
            pos += 1
        elif ptg == 0x1D:
            out.append(f"Bool({rgce[pos]})")
            pos += 1
        elif ptg == 0x1E:
            out.append(f"Int({struct.unpack_from('<H', rgce, pos)[0]})")
            pos += 2
        elif ptg == 0x1F:
            out.append(f"Num({struct.unpack_from('<d', rgce, pos)[0]!r})")
            pos += 8
        elif 0x20 <= ptg < 0x80:
            base = (ptg & 0x1F) | 0x20
            cls = _CLASS[ptg & 0x60]
            if base == 0x20:
                out.append(f"Array{cls}(values in rgcb)")
                pos += 14
            elif base == 0x21:
                out.append(f"Func{cls}(iftab=0x{struct.unpack_from('<H', rgce, pos)[0]:04X})")
                pos += 2
            elif base == 0x22:
                out.append(f"FuncVar{cls}(argc={rgce[pos]},iftab=0x{struct.unpack_from('<H', rgce, pos + 1)[0]:04X})")
                pos += 3
            elif base == 0x23:
                out.append(f"Name{cls}(#{struct.unpack_from('<I', rgce, pos)[0]})")
                pos += 4
            elif base in (0x24, 0x2C):
                r, cw = struct.unpack_from("<IH", rgce, pos)
                out.append(f"{'Ref' if base == 0x24 else 'RefN'}{cls}({_loc(r, cw)})")
                pos += 6
            elif base in (0x25, 0x2D):
                r1, r2, c1, c2 = struct.unpack_from("<IIHH", rgce, pos)
                out.append(f"{'Area' if base == 0x25 else 'AreaN'}{cls}({_loc(r1, c1)} : {_loc(r2, c2)})")
                pos += 12
            elif base == 0x26:
                out.append(f"MemArea{cls}(cce={struct.unpack_from('<H', rgce, pos + 4)[0]})")
                pos += 6
            elif base in (0x27, 0x28):
                out.append(f"{'MemErr' if base == 0x27 else 'MemNoMem'}{cls}(cce={struct.unpack_from('<H', rgce, pos + 4)[0]})")
                pos += 6
            elif base == 0x29:
                out.append(f"MemFunc{cls}(cce={struct.unpack_from('<H', rgce, pos)[0]})")
                pos += 2
            elif base == 0x2A:
                out.append(f"RefErr{cls}")
                pos += 6
            elif base == 0x2B:
                out.append(f"AreaErr{cls}")
                pos += 12
            elif base == 0x39:
                ixti, idx = struct.unpack_from("<HI", rgce, pos)
                out.append(f"NameX{cls}(ixti={ixti},#{idx})")
                pos += 6
            elif base == 0x3A:
                ixti, r, cw = struct.unpack_from("<HIH", rgce, pos)
                out.append(f"Ref3d{cls}(ixti={ixti},{_loc(r, cw)})")
                pos += 8
            elif base == 0x3B:
                ixti, r1, r2, c1, c2 = struct.unpack_from("<HIIHH", rgce, pos)
                out.append(f"Area3d{cls}(ixti={ixti},{_loc(r1, c1)} : {_loc(r2, c2)})")
                pos += 14
            elif base == 0x3C:
                out.append(f"RefErr3d{cls}(ixti={struct.unpack_from('<H', rgce, pos)[0]})")
                pos += 8
            elif base == 0x3D:
                out.append(f"AreaErr3d{cls}(ixti={struct.unpack_from('<H', rgce, pos)[0]})")
                pos += 14
            else:
                raise ValueError(f"ptg 0x{ptg:02X}")
        else:
            raise ValueError(f"ptg 0x{ptg:02X}")
    if pos != n:
        raise ValueError("overran rgce")
    return out


def walk(data: bytes):
    pos, end = 0, len(data)
    while pos < end:
        b0 = data[pos]; pos += 1
        rid = b0 & 0x7F
        if b0 & 0x80:
            rid += (data[pos] & 0x7F) * 128; pos += 1
        size = 0
        for i in range(4):
            b = data[pos]; pos += 1
            size += (b & 0x7F) << (7 * i)
            if b < 0x80:
                break
        yield rid, pos, size
        pos += size


def col_letters(col0: int) -> str:
    n, s = col0 + 1, ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def raw_streams(path: str, wanted: set):
    """{a1: (cell rgce, cell rgcb)} for wanted cells plus {master a1: (rgce, rgcb)} of every linked formula."""
    with open(path, "rb") as fh:
        data = fh.read()
    cells, linked = {}, {}
    row = None
    last_target = None
    for rid, off, size in walk(data):
        if rid == 0:
            row = struct.unpack_from("<I", data, off)[0]
        elif 8 <= rid <= 11:
            col = struct.unpack_from("<I", data, off)[0]
            pos = off + 8
            if rid == 8:
                pos += 4 + 2 * struct.unpack_from("<I", data, pos)[0]
            elif rid == 9:
                pos += 8
            else:
                pos += 1
            cce = struct.unpack_from("<I", data, pos + 2)[0]
            rgce = data[pos + 6 : pos + 6 + cce]
            cb = struct.unpack_from("<I", data, pos + 6 + cce)[0]
            rgcb = data[pos + 10 + cce : pos + 10 + cce + cb]
            a1 = f"{col_letters(col)}{row + 1}"
            last_target = None
            if cce == 5 and rgce[0] == 1:
                last_target = f"{col_letters(struct.unpack_from('<I', rgcb, 0)[0])}{struct.unpack_from('<I', rgce, 1)[0] + 1}"
            if a1 in wanted:
                cells[a1] = (rgce, rgcb, last_target)
        elif rid in (426, 427) and last_target:
            pos = off + 16 + (1 if rid == 426 else 0)
            cce = struct.unpack_from("<I", data, pos)[0]
            rgce = data[pos + 4 : pos + 4 + cce]
            cb = struct.unpack_from("<I", data, pos + 4 + cce)[0]
            linked[last_target] = (rgce, data[pos + 8 + cce : pos + 8 + cce + cb])
        elif 1 <= rid <= 7:
            last_target = None
    return cells, linked


KINDS = [
    ("Smart View add-in call (HsGetValue), ING_TB_USD row 8",
     "SELECT sheet_idx, a1 FROM cells WHERE sheet_idx=(SELECT sheet_idx FROM sheets WHERE name='ING_TB_USD') AND row=8 AND formula LIKE '%HsGetValue%' ORDER BY col LIMIT ?"),
    ("MAP/LAMBDA dynamic array, ING_TB_USD row 8 columns R:BS",
     "SELECT sheet_idx, a1 FROM cells WHERE sheet_idx=(SELECT sheet_idx FROM sheets WHERE name='ING_TB_USD') AND row=8 AND col BETWEEN 18 AND 71 AND formula LIKE '%LAMBDA%' ORDER BY col LIMIT ?"),
    ("LET", "SELECT sheet_idx, a1 FROM cells WHERE formula LIKE '%\\_xlfn.LET(%' ESCAPE '\\' ORDER BY length(formula) LIMIT ?"),
    ("sheet-qualified (3-D) references", "SELECT sheet_idx, a1 FROM cells WHERE fkind='normal' AND formula LIKE '%''!%' AND length(formula) < 160 ORDER BY sheet_idx DESC, row LIMIT ?"),
    ("defined names", "SELECT c.sheet_idx, c.a1 FROM cells c WHERE c.fkind='normal' AND length(c.formula) < 200 AND EXISTS (SELECT 1 FROM names n WHERE n.is_builtin=0 AND n.hidden=0 AND instr(c.formula, n.name) > 0) ORDER BY c.sheet_idx * 7919 % 101, c.row LIMIT ?"),
    ("array constants", "SELECT sheet_idx, a1 FROM cells WHERE formula LIKE '%{%' AND length(formula) < 400 ORDER BY sheet_idx * 7919 % 97, row LIMIT ?"),
    ("shared-formula children far from the master",
     "SELECT c.sheet_idx, c.a1 FROM cells c WHERE c.fkind='shared' AND c.a1 <> c.shared_master AND length(c.formula) < 300 ORDER BY (c.row - (SELECT m.row FROM cells m WHERE m.sheet_idx=c.sheet_idx AND m.a1=c.shared_master)) DESC LIMIT ?"),
    ("implicit intersection (_xlfn.SINGLE)", "SELECT sheet_idx, a1 FROM cells WHERE formula LIKE '%\\_xlfn.SINGLE(%' ESCAPE '\\' ORDER BY sheet_idx * 7919 % 89, length(formula) LIMIT ?"),
]


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("root")
    parser.add_argument("db")
    parser.add_argument("--per-kind", type=int, default=5)
    args = parser.parse_args()
    con = sqlite3.connect(args.db)
    parts = {i: (n, p) for i, n, p in con.execute("SELECT sheet_idx, name, part FROM sheets")}
    picks = []
    for title, sql in KINDS:
        rows = con.execute(sql, (args.per_kind,)).fetchall()
        picks.append((title, rows))
    by_sheet = {}
    for _, rows in picks:
        for sheet_idx, a1 in rows:
            by_sheet.setdefault(sheet_idx, set()).add(a1)
    raw = {i: raw_streams(os.path.join(args.root, parts[i][1]), wanted) for i, wanted in by_sheet.items()}
    printed = 0
    for title, rows in picks:
        print("=" * 100)
        print(title, f"({len(rows)} shown)")
        for sheet_idx, a1 in rows:
            text, fkind, fref, master, value = con.execute(
                "SELECT formula, fkind, fref, shared_master, value FROM cells WHERE sheet_idx=? AND a1=?", (sheet_idx, a1)
            ).fetchone()
            cells, linked = raw[sheet_idx]
            rgce, rgcb, target = cells[a1]
            where = "cell record"
            if target:
                rgce, rgcb = linked[target]
                where = f"linked {'BrtShrFmla' if fkind == 'shared' else 'BrtArrFmla'} at {target}"
            print("-" * 100)
            print(f"{parts[sheet_idx][0]}!{a1}  fkind={fkind} fref={fref} master={master}  cached={value!r:.60}")
            print("  TEXT  :", text)
            print(f"  TOKENS ({where}):", " | ".join(disassemble(rgce, rgcb)))
            printed += 1
    print("=" * 100)
    print(f"formulas printed: {printed}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
