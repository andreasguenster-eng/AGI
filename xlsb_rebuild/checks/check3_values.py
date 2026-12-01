"""Check 3 - cached-value oracle against pyxlsb.

Usage: python3 -I check3_values.py <unzipped_xlsb_dir> <model.sqlite> [--jobs N] [--sheets NAME,NAME,...]

pyxlsb reads the same bytes with completely independent code (its own record
framing, RK decoding and string-table reader).  For every cell record of the
selected sheets (default: all sheets) this compares

* position: same (row, col) in the same stream order,
* numbers: bit-for-bit as IEEE doubles (RK, real and formula numbers),
* strings: shared strings (resolved through pyxlsb's own string table) and
  formula strings,
* booleans, error codes (mapped with a table local to this script) and blanks.

pyxlsb has no handler for BrtCellSt (record 6, inline string constant) and
silently skips those records; such cells are counted as "not_covered" by
pyxlsb (they must be constant strings, anything else left over is reported as
a mismatch) and are then compared against pyxlsb2, which does read record 6
("inline_checked").

pyxlsb is used ONLY here, as an oracle.  Exit status 0 when no mismatch.
"""
from __future__ import annotations

import argparse
import multiprocessing
import os
import sqlite3
import struct
import sys

ERRORS = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!", 0x2A: "#N/A", 0x2B: "#GETTING_DATA"}

_ROOT = _DB = ""
_STRINGS = None


def _init(root: str, db: str) -> None:
    global _ROOT, _DB, _STRINGS
    from pyxlsb.stringtable import StringTable

    _ROOT, _DB = root, db
    table = StringTable(fp=open(os.path.join(root, "xl/sharedStrings.bin"), "rb"))
    _STRINGS = table


def _bits(x: float) -> bytes:
    return struct.pack("<d", x)


def _check(job):
    from pyxlsb import biff12 as pb
    from pyxlsb.reader import BIFF12Reader

    sheet_idx, name, part = job
    con = sqlite3.connect(_DB)
    db_cells = {
        (r, c): (vtype, value, fkind)
        for r, c, vtype, value, fkind in con.execute(
            "SELECT row, col, vtype, value, fkind FROM cells WHERE sheet_idx=?", (sheet_idx,)
        )
    }
    con.close()
    stats = {"sheet_idx": sheet_idx, "name": name, "cells": 0, "numbers": 0, "strings": 0, "bools": 0, "errors": 0,
             "blanks": 0, "not_covered": 0, "mismatch": 0, "examples": []}
    cell_ids = {pb.BLANK, pb.NUM, pb.BOOLERR, pb.BOOL, pb.FLOAT, pb.STRING, pb.FORMULA_STRING, pb.FORMULA_FLOAT,
                pb.FORMULA_BOOL, pb.FORMULA_BOOLERR}
    row = None
    seen = set()
    uncovered = {}

    def bad(msg):
        stats["mismatch"] += 1
        if len(stats["examples"]) < 5:
            stats["examples"].append(msg)

    with open(os.path.join(_ROOT, part), "rb") as fh:
        for recid, rec in BIFF12Reader(fp=fh):
            if recid == pb.ROW:
                row = rec.r
                continue
            if recid not in cell_ids:
                continue
            stats["cells"] += 1
            key = (row + 1, rec.c + 1)
            if key in seen:
                bad(f"pyxlsb yields cell {key} twice")
                continue
            seen.add(key)
            if key not in db_cells:
                bad(f"cell {key} seen by pyxlsb is missing from the database")
                continue
            vtype, value, fkind = db_cells[key]
            is_formula_record = recid in (pb.FORMULA_STRING, pb.FORMULA_FLOAT, pb.FORMULA_BOOL, pb.FORMULA_BOOLERR)
            if is_formula_record != (fkind is not None):
                bad(f"cell {key}: pyxlsb formula record={is_formula_record}, db fkind={fkind!r}")
            drow, dcol = key
            v = rec.v
            if recid in (pb.NUM, pb.FLOAT, pb.FORMULA_FLOAT):
                stats["numbers"] += 1
                if vtype != "n" or value is None or _bits(float(value)) != _bits(v):
                    bad(f"number at ({drow},{dcol}): db {value!r} ({vtype}) vs pyxlsb {v!r}")
                elif isinstance(value, int) and (float(value) != v or recid != pb.NUM):
                    bad(f"integer at ({drow},{dcol}) not exact")
            elif recid in (pb.STRING, pb.FORMULA_STRING):
                stats["strings"] += 1
                text = _STRINGS.get_string(v) if recid == pb.STRING else v
                if vtype != "s" or value != text:
                    bad(f"string at ({drow},{dcol}) differs (lengths {len(value or '')}/{len(text or '')})")
            elif recid in (pb.BOOL, pb.FORMULA_BOOL):
                stats["bools"] += 1
                if vtype != "b" or value != (1 if v else 0):
                    bad(f"bool at ({drow},{dcol}): db {value!r} vs pyxlsb {v!r}")
            elif recid in (pb.BOOLERR, pb.FORMULA_BOOLERR):
                stats["errors"] += 1
                if vtype != "e" or value != ERRORS.get(int(v, 16)):
                    bad(f"error at ({drow},{dcol}): db {value!r} vs pyxlsb {v!r}")
            else:
                stats["blanks"] += 1
                if vtype != "blank" or value is not None:
                    bad(f"blank at ({drow},{dcol}): db {value!r} ({vtype})")
    # Cells pyxlsb never yields: it has no handler for BrtCellSt (record 6,
    # inline string constant).  Anything else left over is a mismatch.
    for key, (vtype, value, fkind) in db_cells.items():
        if key not in seen:
            if vtype == "s" and fkind is None:
                stats["not_covered"] += 1
                uncovered[key] = value
            else:
                bad(f"cell {key} ({vtype}, fkind={fkind!r}) is in the database but pyxlsb did not yield it")
    if uncovered:
        # Second oracle for the inline strings only: pyxlsb2 does read BrtCellSt.
        from pyxlsb2 import recordtypes as rt2
        from pyxlsb2.recordreader import RecordReader as Reader2

        stats["inline_checked"] = 0
        with open(os.path.join(_ROOT, part), "rb") as fh:
            row = None
            for rectype, rec in Reader2(fh):
                if rectype == rt2.ROW_HDR:
                    row = rec.r
                elif rectype == rt2.CELL_ST:
                    key = (row + 1, rec.c + 1)
                    if key not in uncovered:
                        bad(f"pyxlsb2 inline string at {key} is not an uncovered string cell")
                    elif uncovered.pop(key) != rec.v:
                        bad(f"inline string at {key} differs from pyxlsb2")
                    else:
                        stats["inline_checked"] += 1
        if uncovered:
            bad(f"{len(uncovered)} string cells seen by neither pyxlsb nor pyxlsb2")
    return stats


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("root")
    parser.add_argument("db")
    parser.add_argument("--jobs", type=int, default=4)
    parser.add_argument("--sheets", help="comma-separated sheet names (default: all)")
    args = parser.parse_args()
    con = sqlite3.connect(args.db)
    jobs = con.execute("SELECT sheet_idx, name, part FROM sheets ORDER BY n_cells DESC").fetchall()
    con.close()
    if args.sheets:
        wanted = set(args.sheets.split(","))
        missing = wanted - {j[1] for j in jobs}
        if missing:
            print("unknown sheets:", sorted(missing))
            return 2
        jobs = [j for j in jobs if j[1] in wanted]
    total = {}
    bad_sheets = []
    with multiprocessing.Pool(args.jobs, initializer=_init, initargs=(args.root, args.db)) as pool:
        for stats in pool.imap_unordered(_check, jobs, chunksize=1):
            for key in ("cells", "numbers", "strings", "bools", "errors", "blanks", "not_covered", "inline_checked", "mismatch"):
                total[key] = total.get(key, 0) + stats.get(key, 0)
            if stats["mismatch"]:
                bad_sheets.append(stats)
    print(f"sheets compared: {len(jobs)}")
    for key in ("cells", "numbers", "strings", "bools", "errors", "blanks", "not_covered", "inline_checked", "mismatch"):
        print(f"{key:>12}: {total.get(key, 0)}")
    for stats in sorted(bad_sheets, key=lambda s: s["sheet_idx"]):
        print(f"MISMATCH sheet {stats['sheet_idx']}: {stats['mismatch']} cells")
        for line in stats["examples"]:
            print("    ", line)
    return 1 if total.get("mismatch") else 0


if __name__ == "__main__":
    sys.exit(main())
