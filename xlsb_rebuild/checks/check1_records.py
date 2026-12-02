"""Check 1 - record accounting.

Usage: python3 -I check1_records.py <unzipped_xlsb_dir> <model.sqlite>

Re-scans every worksheet part with an independent, minimal record-frame
walker (it shares no code with the extractor) and verifies that

* per sheet, the number of rows in ``cells`` equals the number of cell
  records in the stream (ids 1,2,3,4,5,6,7,8,9,10,11), per record id group;
* per sheet, cells appear in the database in stream order with the same
  (row, col) as the records;
* totals equal the expected inventory of the source workbook;
* every BrtShrFmla (427) and BrtArrFmla (426) is attached to cells;
* every spill / array-member cell lies inside the range of its master.

Exit status 0 when everything holds, 1 otherwise.
"""
from __future__ import annotations

import json
import os
import re
import sqlite3
import struct
import sys

#: Record inventory of the source workbook as counted before extraction.
EXPECTED_TOTALS = {
    0: 181426, 1: 307826, 2: 270308, 4: 3, 5: 69790, 6: 219, 7: 628583,
    8: 511399, 9: 486654, 10: 120, 11: 114, 49: 2190, 60: 2322, 64: 216,
    176: 15333, 426: 2160, 427: 6299, 461: 3349, 463: 5680, 494: 8859,
}
CELL_IDS = (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11)


def walk(data: bytes):
    """Independent BIFF12 frame walker: yields (id, offset, length)."""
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
    if pos != end:
        raise SystemExit("frame walker overran the part")


_A1 = re.compile(r"^([A-Z]+)([0-9]+)(?::([A-Z]+)([0-9]+))?$")


def _col(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def range_bounds(ref: str):
    m = _A1.match(ref)
    c1, r1 = _col(m.group(1)), int(m.group(2))
    if m.group(3):
        return r1, int(m.group(4)), c1, _col(m.group(3))
    return r1, r1, c1, c1


def main() -> int:
    root, db = sys.argv[1], sys.argv[2]
    con = sqlite3.connect(db)
    failures = []
    totals = {}
    n_sheets = 0
    kind_of_id = {1: "blank", 2: "n", 5: "n", 9: "n", 4: "b", 10: "b", 3: "e", 11: "e", 6: "s", 7: "s", 8: "s"}
    for sheet_idx, name, part, n_cells, n_formulas in con.execute(
        "SELECT sheet_idx, name, part, n_cells, n_formulas FROM sheets ORDER BY sheet_idx"
    ):
        n_sheets += 1
        with open(os.path.join(root, part), "rb") as fh:
            data = fh.read()
        counts = {}
        stream = []  # (row1, col1, vtype, is_formula)
        row = None
        for rid, off, size in walk(data):
            counts[rid] = counts.get(rid, 0) + 1
            if rid == 0:
                row = struct.unpack_from("<I", data, off)[0]
            elif rid in CELL_IDS:
                col = struct.unpack_from("<I", data, off)[0]
                stream.append((row + 1, col + 1, kind_of_id[rid], 1 if rid >= 8 else 0))
        for k, v in counts.items():
            totals[k] = totals.get(k, 0) + v
        db_rows = con.execute(
            "SELECT row, col, vtype, fkind IS NOT NULL FROM cells WHERE sheet_idx=? ORDER BY rowid", (sheet_idx,)
        ).fetchall()
        n_stream_formulas = sum(r[3] for r in stream)
        if len(db_rows) != len(stream) or n_cells != len(stream):
            failures.append(f"sheet {sheet_idx}: {len(stream)} cell records in stream, {len(db_rows)} rows in cells, sheets.n_cells={n_cells}")
        elif db_rows != stream:
            bad = next(i for i, (a, b) in enumerate(zip(db_rows, stream)) if a != b)
            failures.append(f"sheet {sheet_idx}: first differing cell at stream position {bad}: db={db_rows[bad]} stream={stream[bad]}")
        if n_formulas != n_stream_formulas:
            failures.append(f"sheet {sheet_idx}: sheets.n_formulas={n_formulas}, stream has {n_stream_formulas} formula records")
        # duplicate coordinates would break the (sheet,row,col) key
        if len(set((r[0], r[1]) for r in stream)) != len(stream):
            failures.append(f"sheet {sheet_idx}: duplicate cell coordinates in stream")
        # linked formulas
        n_shr = con.execute("SELECT COUNT(*), COALESCE(SUM(n_cells),0), COALESCE(SUM(n_cells=0),0) FROM shared_formulas WHERE sheet_idx=?", (sheet_idx,)).fetchone()
        n_arr = con.execute("SELECT COUNT(*) FROM array_formulas WHERE sheet_idx=?", (sheet_idx,)).fetchone()[0]
        n_shared_cells = con.execute("SELECT COUNT(*) FROM cells WHERE sheet_idx=? AND fkind='shared'", (sheet_idx,)).fetchone()[0]
        n_masters = con.execute("SELECT COUNT(*) FROM cells WHERE sheet_idx=? AND fkind IN ('array','dynamic')", (sheet_idx,)).fetchone()[0]
        if n_shr[0] != counts.get(427, 0):
            failures.append(f"sheet {sheet_idx}: {counts.get(427, 0)} BrtShrFmla records, {n_shr[0]} rows in shared_formulas")
        if n_shr[2]:
            failures.append(f"sheet {sheet_idx}: {n_shr[2]} shared formulas with no user cell")
        if n_shr[1] != n_shared_cells:
            failures.append(f"sheet {sheet_idx}: shared_formulas.n_cells sums to {n_shr[1]}, cells has {n_shared_cells} shared cells")
        if n_arr != counts.get(426, 0) or n_arr != n_masters:
            failures.append(f"sheet {sheet_idx}: {counts.get(426, 0)} BrtArrFmla records, {n_arr} rows in array_formulas, {n_masters} master cells")
        missing = con.execute(
            "SELECT COUNT(*) FROM array_formulas a WHERE a.sheet_idx=? AND NOT EXISTS (SELECT 1 FROM cells c WHERE c.sheet_idx=a.sheet_idx AND c.a1=a.master_a1 AND c.fkind IN ('array','dynamic') AND c.formula=a.formula AND c.fref=a.fref)",
            (sheet_idx,),
        ).fetchone()[0]
        if missing:
            failures.append(f"sheet {sheet_idx}: {missing} array formulas whose master cell row does not match")
        missing = con.execute(
            "SELECT COUNT(*) FROM cells c WHERE c.sheet_idx=? AND c.fkind='shared' AND NOT EXISTS (SELECT 1 FROM shared_formulas s WHERE s.sheet_idx=c.sheet_idx AND s.master_a1=c.shared_master AND s.fref=c.fref)",
            (sheet_idx,),
        ).fetchone()[0]
        if missing:
            failures.append(f"sheet {sheet_idx}: {missing} shared cells without a shared_formulas row")
        # members inside master range
        outside = 0
        for row1, col1, fref in con.execute(
            "SELECT row, col, fref FROM cells WHERE sheet_idx=? AND fkind IN ('spill','array-member','shared','array','dynamic')", (sheet_idx,)
        ):
            r1, r2, c1, c2 = range_bounds(fref)
            if not (r1 <= row1 <= r2 and c1 <= col1 <= c2):
                outside += 1
        if outside:
            failures.append(f"sheet {sheet_idx}: {outside} linked cells outside their fref range")
        # the extractor's own per-sheet record counts must match this independent scan
    meta_counts = json.loads(con.execute("SELECT value FROM meta WHERE key='record_counts_total'").fetchone()[0])
    if {int(k): v for k, v in meta_counts.items()} != totals:
        failures.append("meta.record_counts_total differs from the independent scan")
    for rid, want in sorted(EXPECTED_TOTALS.items()):
        got = totals.get(rid, 0)
        status = "ok" if got == want else "MISMATCH"
        if got != want:
            failures.append(f"record id {rid}: expected {want}, found {got}")
        print(f"record {rid:>4}: expected {want:>8}  stream {got:>8}  {status}")
    n_cell_records = sum(totals.get(i, 0) for i in CELL_IDS)
    n_db = con.execute("SELECT COUNT(*) FROM cells").fetchone()[0]
    n_formula_records = sum(totals.get(i, 0) for i in (8, 9, 10, 11))
    by_kind = dict(con.execute("SELECT COALESCE(fkind,'constant'), COUNT(*) FROM cells GROUP BY 1").fetchall())
    print(f"sheets checked: {n_sheets}")
    print(f"cell records in streams: {n_cell_records}; rows in cells: {n_db}")
    print(f"formula records in streams: {n_formula_records}; cells by fkind: {by_kind}")
    print(f"BrtShrFmla: {totals.get(427, 0)} records, {con.execute('SELECT COUNT(*) FROM shared_formulas').fetchone()[0]} attached; "
          f"BrtArrFmla: {totals.get(426, 0)} records, {con.execute('SELECT COUNT(*) FROM array_formulas').fetchone()[0]} attached")
    if n_cell_records != n_db:
        failures.append("total cell records != rows in cells")
    if n_formula_records != n_db - by_kind.get("constant", 0):
        failures.append("formula records != cells with a formula kind")
    # Sheet-scoped built-in names (print areas, filter ranges) refer to their own
    # sheet: an independent confirmation that BrtName.itab indexes the tab order.
    n_scoped = n_ok = 0
    sheet_names = dict(con.execute("SELECT sheet_idx, name FROM sheets").fetchall())
    for name, scope, formula in con.execute(
        "SELECT name, scope_sheet_idx, formula FROM names WHERE is_builtin=1 AND scope_sheet_idx IS NOT NULL AND formula IS NOT NULL"
    ):
        n_scoped += 1
        sheet = sheet_names.get(scope, "")
        quoted = "'" + sheet.replace("'", "''") + "'!"
        if formula.startswith(sheet + "!") or formula.startswith(quoted):
            n_ok += 1
        else:
            failures.append(f"built-in name {name} scoped to sheet {scope} does not refer to that sheet")
    print(f"sheet-scoped built-in names referring to their own sheet: {n_ok} of {n_scoped}")
    print(f"failures: {len(failures)}")
    for line in failures[:50]:
        print("  FAIL", line)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
