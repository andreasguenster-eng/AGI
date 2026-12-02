"""Extract an unzipped .xlsb workbook into a SQLite intermediate representation.

Usage::

    python3 -I extract.py <unzipped_xlsb_dir> <out_sqlite> [--jobs N] [--source FILE.xlsb]

``-I`` (isolated mode) is recommended because the input is untrusted data;
this script adds its own directory to ``sys.path`` so the sibling modules are
still importable.

Every worksheet part is parsed directly from its BIFF12 records by a pool of
worker processes.  Each worker writes one temporary SQLite file per sheet;
the parent merges them in tab order, so the result does not depend on the
number of jobs.  See README.md for the schema.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import multiprocessing
import os
import shutil
import sqlite3
import struct
import sys
import time
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from biff12 import (  # noqa: E402
    BRT_ARR_FMLA,
    BRT_BEGIN_SHEET_DATA,
    BRT_CELL_META,
    BRT_CELL_R_STRING,
    BRT_END_SHEET_DATA,
    BRT_SHR_FMLA,
    BRT_WS_DIM,
    ERROR_LITERALS,
    a1,
    decode_rk,
    iter_records,
    rfx_a1,
)
from formula import MODE_CELL, MODE_SHARED, FormulaContext, FormulaError, decode_formula, ptg_exp_target  # noqa: E402
from workbook import Workbook, load_shared_strings, load_workbook, sqlite_safe  # noqa: E402

EXTRACTOR_VERSION = "1.0.0"

SCHEMA = """
CREATE TABLE sheets(
    sheet_idx INTEGER PRIMARY KEY,   -- 1-based tab order
    name TEXT,
    state TEXT,                      -- visible / hidden / veryHidden
    part TEXT,                       -- e.g. xl/worksheets/sheet150.bin
    dim TEXT,                        -- A1-style used range from BrtWsDim
    n_cells INTEGER,
    n_formulas INTEGER
);
CREATE TABLE cells(
    sheet_idx INTEGER,
    row INTEGER,                     -- 1-based
    col INTEGER,                     -- 1-based
    a1 TEXT,
    vtype TEXT,                      -- 'n' number, 's' string, 'b' boolean, 'e' error, 'blank'
    value,                           -- cached value exactly as stored
    formula TEXT,                    -- canonical formula text, NULL for constants
    fkind TEXT,                      -- NULL | normal | shared | array | dynamic | spill | array-member
    fref TEXT,                       -- shared: BrtShrFmla range. array/dynamic/spill: array range
    shared_master TEXT,              -- shared: A1 of the master cell. spill/array-member: A1 of the array master
    style INTEGER,                   -- iStyleRef (cell XF index)
    cm INTEGER,                      -- cell metadata index from a preceding BrtCellMeta
    fflags INTEGER                   -- grbitFlags of the formula record
);
CREATE TABLE names(
    name_idx INTEGER PRIMARY KEY,    -- 1-based, BrtName order (PtgName indexes this)
    name TEXT,
    scope_sheet_idx INTEGER,         -- 1-based sheet_idx, NULL for workbook scope
    hidden INTEGER,
    is_func INTEGER,
    is_builtin INTEGER,
    formula TEXT,
    comment TEXT,
    raw_flags INTEGER
);
CREATE TABLE extern_sheets(
    xti INTEGER PRIMARY KEY,         -- 0-based index used by PtgRef3d / PtgArea3d / PtgNameX
    sup_index INTEGER,               -- 0-based supporting-link index
    sup_kind TEXT,
    first_sheet INTEGER,             -- 0-based tab index as stored; -1 deleted sheet, -2 workbook level
    last_sheet INTEGER
);
CREATE TABLE supporting_links(
    sup_index INTEGER PRIMARY KEY,
    kind TEXT,
    target TEXT
);
CREATE TABLE shared_formulas(
    sheet_idx INTEGER,
    fref TEXT,
    master_a1 TEXT,
    formula_at_master TEXT,
    n_cells INTEGER
);
CREATE TABLE array_formulas(
    sheet_idx INTEGER,
    fref TEXT,
    master_a1 TEXT,
    formula TEXT,
    dynamic INTEGER,
    always_calc INTEGER
);
CREATE TABLE decode_errors(
    sheet_idx INTEGER,
    a1 TEXT,
    where_ TEXT,
    message TEXT,
    rgce_hex TEXT
);
CREATE TABLE meta(
    key TEXT PRIMARY KEY,
    value TEXT
);
"""

#: Tables a worker fills for one sheet (same definitions as the final file).
_PER_SHEET_TABLES = ("cells", "shared_formulas", "array_formulas", "decode_errors")

_unpack_cell = struct.Struct("<II").unpack_from  # col, iStyleRef(24) | flags(8)
_u32 = struct.Struct("<I").unpack_from
_u16 = struct.Struct("<H").unpack_from
_f64 = struct.Struct("<d").unpack_from

# Worker-process globals, set once by _init_worker.
_G_ROOT = ""
_G_TMP = ""
_G_WB: Optional[Workbook] = None
_G_CTX: Optional[FormulaContext] = None
_G_SST: List[str] = []


def _init_worker(root: str, tmp_dir: str, workbook: Workbook) -> None:
    global _G_ROOT, _G_TMP, _G_WB, _G_CTX, _G_SST
    _G_ROOT = root
    _G_TMP = tmp_dir
    _G_WB = workbook
    _G_CTX = workbook.formula_context()
    _G_SST = [sqlite_safe(s) for s in load_shared_strings(root)[0]]


class _Linked:
    """A BrtShrFmla or BrtArrFmla record, keyed by the cell PtgExp points at."""

    __slots__ = ("rfx", "rgce", "rgcb", "always_calc", "users", "host", "master_cm")

    def __init__(self, rfx, rgce: bytes, rgcb: bytes, always_calc: int, host: Tuple[int, int]):
        self.rfx = rfx
        self.rgce = rgce
        self.rgcb = rgcb
        self.always_calc = always_calc
        self.users = 0
        self.host = host  # cell record the BrtShrFmla / BrtArrFmla followed
        self.master_cm: Optional[int] = None  # BrtCellMeta index of the master cell


def parse_sheet(
    data: bytes,
    sheet_idx: int,
    ctx: FormulaContext,
    sst: List[str],
    dynamic_cm: Dict[int, bool],
) -> Dict[str, Any]:
    """Parse one worksheet part.

    Returns a dict with the row tuples for the per-sheet tables plus
    accounting information.  ``sheet_idx`` is 1-based.
    """
    sheet0 = sheet_idx - 1
    cells: List[list] = []
    errors: List[Tuple[int, str, str, str, str]] = []
    counts: Dict[int, int] = {}
    shared: Dict[Tuple[int, int], _Linked] = {}
    arrays: Dict[Tuple[int, int], _Linked] = {}
    # (index into cells, PtgExp target, row0, col0) for cells awaiting their linked formula
    pending: List[Tuple[int, Tuple[int, int], int, int]] = []
    dim: Optional[str] = None
    row0 = -1
    pending_cm: Optional[int] = None
    last_cell: Optional[Tuple[int, int]] = None  # coordinates of the previous cell record
    last_target: Optional[Tuple[int, int]] = None  # its PtgExp target, if any
    n_formulas = 0
    in_sheet_data = False
    n_sst = len(sst)
    append = cells.append
    notes: List[str] = []  # filled by decode_formula when it had to repair a formula
    dynamic_ids = {cm for cm, flag in dynamic_cm.items() if flag}  # BrtCellMeta values meaning "dynamic array"

    for rid, off, length in iter_records(data):
        counts[rid] = counts.get(rid, 0) + 1
        if rid > 11:
            # ---------- non-cell records ----------
            if rid == BRT_SHR_FMLA or rid == BRT_ARR_FMLA:
                rfx = struct.unpack_from("<iiii", data, off)
                pos = off + 16
                always_calc = 0
                if rid == BRT_ARR_FMLA:  # one flag byte, bit 0 = fAlwaysCalc
                    always_calc = data[pos] & 1
                    pos += 1
                cce = _u32(data, pos)[0]
                pos += 4
                rgce = data[pos : pos + cce]
                pos += cce
                cb = _u32(data, pos)[0]
                pos += 4
                rgcb = data[pos : pos + cb]
                pos += cb
                where = "BrtShrFmla" if rid == BRT_SHR_FMLA else "BrtArrFmla"
                host = last_cell if last_cell is not None else (-1, -1)
                host_a1 = a1(*host) if last_cell is not None else "?"
                if pos != off + length:
                    errors.append((sheet_idx, host_a1, where, f"record length mismatch ({off + length - pos} bytes)", rgce.hex()))
                    continue
                if last_target is None:
                    errors.append((sheet_idx, host_a1, where, "record does not follow a formula cell holding PtgExp", rgce.hex()))
                    continue
                table = shared if rid == BRT_SHR_FMLA else arrays
                if last_target in shared or last_target in arrays:
                    errors.append((sheet_idx, host_a1, where, f"second linked formula for master {a1(*last_target)}", rgce.hex()))
                    continue
                table[last_target] = _Linked(rfx, rgce, rgcb, always_calc, host)
            elif rid == BRT_CELL_META:  # applies to the next cell record
                pending_cm = _u32(data, off)[0]
            elif rid == BRT_WS_DIM:
                dim = rfx_a1(struct.unpack_from("<iiii", data, off))
            elif rid == BRT_BEGIN_SHEET_DATA:
                in_sheet_data = True
            elif rid == BRT_END_SHEET_DATA:
                in_sheet_data = False
            elif rid == BRT_CELL_R_STRING:  # rich inline string cell: not supported, must not pass silently
                errors.append((sheet_idx, "?", "BrtCellRString", "rich inline string cell not supported", ""))
            continue

        if rid == 0:  # BrtRowHdr
            row0 = _u32(data, off)[0]
            continue

        # ---------- cell records (ids 1..11) ----------
        col0, style_word = _unpack_cell(data, off)
        style = style_word & 0xFFFFFF
        pos = off + 8
        formula = fkind = fref = master = fflags = None
        this_target = None
        if rid == 7:  # BrtCellIsst
            isst = _u32(data, pos)[0]
            if isst >= n_sst:
                errors.append((sheet_idx, a1(row0, col0), "BrtCellIsst", f"shared string index {isst} out of range", ""))
                vtype, value = "s", None
            else:
                vtype, value = "s", sst[isst]
        elif rid == 2:  # BrtCellRk
            vtype, value = "n", decode_rk(_u32(data, pos)[0])
        elif rid == 1:  # BrtCellBlank
            vtype, value = "blank", None
        elif rid == 5:  # BrtCellReal
            vtype, value = "n", _f64(data, pos)[0]
        else:
            if rid == 9:  # BrtFmlaNum
                vtype, value = "n", _f64(data, pos)[0]
                pos += 8
            elif rid == 8:  # BrtFmlaString
                cch = _u32(data, pos)[0]
                end = pos + 4 + 2 * cch
                vtype, value = "s", sqlite_safe(data[pos + 4 : end].decode("utf-16-le", "surrogatepass"))
                pos = end
            elif rid == 6:  # BrtCellSt (inline string constant)
                cch = _u32(data, pos)[0]
                end = pos + 4 + 2 * cch
                vtype, value = "s", sqlite_safe(data[pos + 4 : end].decode("utf-16-le", "surrogatepass"))
                pos = end
            elif rid == 4 or rid == 10:  # BrtCellBool / BrtFmlaBool
                vtype, value = "b", 1 if data[pos] else 0
                pos += 1
            else:  # 3 BrtCellError / 11 BrtFmlaError
                code = data[pos]
                vtype = "e"
                value = ERROR_LITERALS.get(code)
                if value is None:
                    errors.append((sheet_idx, a1(row0, col0), "cell", f"unknown error code 0x{code:02X}", ""))
                    value = f"#ERR{code}"
                pos += 1
            if rid >= 8:
                # GrbitFmla (u16) then CellParsedFormula: cce, rgce, cb, rgcb.
                n_formulas += 1
                fflags = _u16(data, pos)[0]
                cce = _u32(data, pos + 2)[0]
                pos += 6
                rgce = data[pos : pos + cce]
                pos += cce
                cb = _u32(data, pos)[0]
                pos += 4
                rgcb = data[pos : pos + cb]
                pos += cb
                if pos != off + length:
                    errors.append(
                        (sheet_idx, a1(row0, col0), "cell", f"formula record length mismatch ({off + length - pos} bytes)", rgce.hex())
                    )
                    fkind = "error"
                else:
                    try:
                        this_target = ptg_exp_target(rgce, rgcb)
                        if this_target is None:
                            formula = decode_formula(rgce, rgcb, ctx, row0, col0, sheet0, MODE_CELL, notes)
                            fkind = "normal"
                            if notes:
                                errors.append((sheet_idx, a1(row0, col0), "repaired", notes.pop(), rgce.hex()))
                        else:
                            pending.append((len(cells), this_target, row0, col0))
                    except FormulaError as exc:
                        errors.append((sheet_idx, a1(row0, col0), "cell", str(exc), rgce.hex()))
                        fkind = "error"
        if not in_sheet_data or row0 < 0:
            errors.append((sheet_idx, "?", "cell", f"cell record {rid} outside sheet data / before any row header", ""))
        append(
            [sheet_idx, row0 + 1, col0 + 1, a1(row0, col0), vtype, value, formula, fkind, fref, master, style, pending_cm, fflags]
        )
        pending_cm = None
        last_cell = (row0, col0)
        last_target = this_target

    # ---------- resolve PtgExp links now that every linked formula is known ----------
    n_array_members = 0
    n_spill = 0
    for index, target, r, c in pending:
        if (r, c) == target and target in arrays:
            arrays[target].master_cm = cells[index][11]
    for index, target, r, c in pending:
        cell = cells[index]
        link = shared.get(target)
        if link is not None:
            link.users += 1
            try:
                cell[6] = decode_formula(link.rgce, link.rgcb, ctx, r, c, sheet0, MODE_SHARED, notes)
                cell[7] = "shared"
                if notes:
                    errors.append((sheet_idx, cell[3], "repaired", notes.pop(), link.rgce.hex()))
            except FormulaError as exc:
                errors.append((sheet_idx, cell[3], "shared", str(exc), link.rgce.hex()))
                cell[7] = "error"
            cell[8] = rfx_a1(link.rfx)
            cell[9] = a1(*target)
            r1, r2, c1, c2 = link.rfx
            if not (r1 <= r <= r2 and c1 <= c <= c2):
                errors.append((sheet_idx, cell[3], "shared", f"cell lies outside the shared range {cell[8]}", ""))
            continue
        link = arrays.get(target)
        if link is not None:
            link.users += 1
            cell[8] = rfx_a1(link.rfx)
            if (r, c) == target:
                try:
                    cell[6] = decode_formula(link.rgce, link.rgcb, ctx, r, c, sheet0, MODE_SHARED, notes)
                    cell[7] = "dynamic" if link.master_cm in dynamic_ids else "array"
                    if notes:
                        errors.append((sheet_idx, cell[3], "repaired", notes.pop(), link.rgce.hex()))
                except FormulaError as exc:
                    errors.append((sheet_idx, cell[3], "array", str(exc), link.rgce.hex()))
                    cell[7] = "error"
            else:
                # Formula record (lone PtgExp) of a non-master cell of an
                # array range.  The text lives on the master only; this cell
                # just caches one element of the result.  'spill' when the
                # master is a dynamic array, 'array-member' for a legacy
                # multi-cell CSE array.
                if link.master_cm in dynamic_ids:
                    n_spill += 1
                    cell[7] = "spill"
                else:
                    n_array_members += 1
                    cell[7] = "array-member"
                cell[9] = a1(*target)
            continue
        errors.append((sheet_idx, cell[3], "cell", f"PtgExp points at {a1(*target)}, which has no BrtShrFmla/BrtArrFmla", ""))
        cell[7] = "error"

    shared_rows = []
    for target, link in shared.items():
        try:
            text = decode_formula(link.rgce, link.rgcb, ctx, target[0], target[1], sheet0, MODE_SHARED, [])
        except FormulaError as exc:
            text = None
            errors.append((sheet_idx, a1(*target), "shared-master", str(exc), link.rgce.hex()))
        if link.users == 0:
            errors.append((sheet_idx, a1(*target), "BrtShrFmla", "shared formula is not used by any cell", link.rgce.hex()))
        shared_rows.append((sheet_idx, rfx_a1(link.rfx), a1(*target), text, link.users))
    array_rows = []
    for target, link in arrays.items():
        try:
            text = decode_formula(link.rgce, link.rgcb, ctx, target[0], target[1], sheet0, MODE_SHARED, [])
        except FormulaError as exc:
            text = None  # already reported through the master cell
            if link.users == 0:
                errors.append((sheet_idx, a1(*target), "array", str(exc), link.rgce.hex()))
        if link.users == 0:
            errors.append((sheet_idx, a1(*target), "BrtArrFmla", "array formula is not attached to any cell", link.rgce.hex()))
        array_rows.append(
            (sheet_idx, rfx_a1(link.rfx), a1(*target), text, 1 if link.master_cm in dynamic_ids else 0, link.always_calc)
        )

    return {
        "cells": cells,
        "shared_formulas": shared_rows,
        "array_formulas": array_rows,
        "decode_errors": errors,
        "counts": counts,
        "dim": dim,
        "n_cells": len(cells),
        "n_formulas": n_formulas,
        "n_array_members": n_array_members,
        "n_spill": n_spill,
    }


def _work(job: Tuple[int, str]) -> Dict[str, Any]:
    """Worker entry point: parse one sheet and write its temporary database."""
    sheet_idx, part = job
    assert _G_WB is not None and _G_CTX is not None
    started = time.time()
    with open(os.path.join(_G_ROOT, part), "rb") as fh:
        data = fh.read()
    result = parse_sheet(data, sheet_idx, _G_CTX, _G_SST, _G_WB.dynamic_cm)
    tmp_path = os.path.join(_G_TMP, f"sheet_{sheet_idx:04d}.sqlite")
    if os.path.exists(tmp_path):
        os.remove(tmp_path)
    con = sqlite3.connect(tmp_path)
    try:
        con.execute("PRAGMA journal_mode=OFF")
        con.execute("PRAGMA synchronous=OFF")
        con.executescript(SCHEMA)  # same definitions as the final file
        con.executemany("INSERT INTO cells VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)", result["cells"])
        con.executemany("INSERT INTO shared_formulas VALUES (?,?,?,?,?)", result["shared_formulas"])
        con.executemany("INSERT INTO array_formulas VALUES (?,?,?,?,?,?)", result["array_formulas"])
        con.executemany("INSERT INTO decode_errors VALUES (?,?,?,?,?)", result["decode_errors"])
        con.commit()
    finally:
        con.close()
    return {
        "sheet_idx": sheet_idx,
        "tmp": tmp_path,
        "counts": result["counts"],
        "dim": result["dim"],
        "n_cells": result["n_cells"],
        "n_formulas": result["n_formulas"],
        "n_array_members": result["n_array_members"],
        "n_spill": result["n_spill"],
        "n_errors": len(result["decode_errors"]),
        "seconds": round(time.time() - started, 2),
        "bytes": len(data),
    }


def _sha256(path: str) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def extract(root: str, out_path: str, jobs: int = 4, source: Optional[str] = None) -> Dict[str, Any]:
    """Run the whole extraction; returns a small summary dict."""
    started = time.time()
    workbook = load_workbook(root)
    sst, sst_flags = load_shared_strings(root)

    out_dir = os.path.dirname(os.path.abspath(out_path))
    os.makedirs(out_dir, exist_ok=True)
    tmp_dir = os.path.join(out_dir, "_extract_tmp")
    shutil.rmtree(tmp_dir, ignore_errors=True)
    os.makedirs(tmp_dir)
    for suffix in ("", "-journal", "-wal", "-shm"):
        if os.path.exists(out_path + suffix):
            os.remove(out_path + suffix)

    todo = [(s.index, s.part) for s in workbook.sheets if s.part]
    # Largest parts first so the pool stays balanced.
    todo.sort(key=lambda job: -os.path.getsize(os.path.join(root, job[1])))
    results: Dict[int, Dict[str, Any]] = {}
    with multiprocessing.Pool(jobs, initializer=_init_worker, initargs=(root, tmp_dir, workbook)) as pool:
        for res in pool.imap_unordered(_work, todo, chunksize=1):
            results[int(res["sheet_idx"])] = res

    con = sqlite3.connect(out_path)
    try:
        con.execute("PRAGMA journal_mode=OFF")
        con.execute("PRAGMA synchronous=OFF")
        con.executescript(SCHEMA)
        for sheet in workbook.sheets:
            done = results.get(sheet.index)
            con.execute(
                "INSERT INTO sheets VALUES (?,?,?,?,?,?,?)",
                (
                    sheet.index,
                    sheet.name,
                    sheet.state,
                    sheet.part,
                    done["dim"] if done else None,
                    done["n_cells"] if done else 0,
                    done["n_formulas"] if done else 0,
                ),
            )
            if not done:
                con.execute(
                    "INSERT INTO decode_errors VALUES (?,?,?,?,?)",
                    (sheet.index, "", "sheet", "no worksheet part found for this sheet", ""),
                )
                continue
            con.execute("ATTACH DATABASE ? AS part", (done["tmp"],))
            for table in _PER_SHEET_TABLES:
                order = " ORDER BY rowid"
                con.execute(f"INSERT INTO main.{table} SELECT * FROM part.{table}{order}")
            con.commit()
            con.execute("DETACH DATABASE part")
        for nm in workbook.names:
            con.execute(
                "INSERT INTO names VALUES (?,?,?,?,?,?,?,?,?)",
                (
                    nm.index,
                    nm.name,
                    None if nm.scope is None else nm.scope + 1,
                    int(nm.hidden),
                    int(nm.is_func),
                    int(nm.is_builtin),
                    nm.formula,
                    nm.comment,
                    nm.flags,
                ),
            )
            if nm.error:
                con.execute(
                    "INSERT INTO decode_errors VALUES (?,?,?,?,?)",
                    (None, nm.name, "name", nm.error, nm.rgce.hex()),
                )
            for note in nm.notes:
                con.execute(
                    "INSERT INTO decode_errors VALUES (?,?,?,?,?)",
                    (None, nm.name, "repaired", note, nm.rgce.hex()),
                )
        for i, (sup_index, first, last) in enumerate(workbook.xti):
            kind = workbook.sups[sup_index].kind if sup_index < len(workbook.sups) else None
            con.execute("INSERT INTO extern_sheets VALUES (?,?,?,?,?)", (i, sup_index, kind, first, last))
        for i, sup in enumerate(workbook.sups):
            con.execute("INSERT INTO supporting_links VALUES (?,?,?)", (i, sup.kind, sup.target))

        totals: Dict[int, int] = {}
        per_sheet_counts = {}
        for idx in sorted(results):
            per_sheet_counts[str(idx)] = {str(k): v for k, v in sorted(results[idx]["counts"].items())}
            for k, v in results[idx]["counts"].items():
                totals[k] = totals.get(k, 0) + v
        meta = {
            "extractor_version": EXTRACTOR_VERSION,
            "source_dir": os.path.abspath(root),
            "source_file": os.path.abspath(source) if source else "",
            "source_sha256": _sha256(source) if source else "",
            "workbook_bin_sha256": _sha256(os.path.join(root, "xl/workbook.bin")),
            "calc_properties": json.dumps(workbook.calc_props),
            "workbook_properties": json.dumps(workbook.wb_props),
            "record_counts_per_sheet": json.dumps(per_sheet_counts),
            "record_counts_total": json.dumps({str(k): v for k, v in sorted(totals.items())}),
            "record_counts_workbook_bin": json.dumps({str(k): v for k, v in sorted(workbook.record_counts.items())}),
            "metadata_bin": json.dumps(workbook.metadata_summary),
            "dynamic_array_cm_indexes": json.dumps(sorted(k for k, v in workbook.dynamic_cm.items() if v)),
            "cm_index_base": "BrtCellMeta.icmb is stored one-based (block k of cell metadata is referenced as k+1), same as cm= in SpreadsheetML",
            "shared_strings": json.dumps(
                {
                    "count": len(sst),
                    "with_rich_runs": sum(1 for f in sst_flags if f & 1),
                    "with_phonetic": sum(1 for f in sst_flags if f & 2),
                }
            ),
            "spill_formula_records_per_sheet": json.dumps({str(i): r["n_spill"] for i, r in sorted(results.items()) if r["n_spill"]}),
            "array_member_formula_records_per_sheet": json.dumps(
                {str(i): r["n_array_members"] for i, r in sorted(results.items()) if r["n_array_members"]}
            ),
            "external_links": json.dumps(
                [
                    {"sup_index": i, "ext_index": s.ext_index, "target": s.target, "sheets": s.sheet_names, "names": s.names}
                    for i, s in enumerate(workbook.sups)
                    if s.kind == "book"
                ]
            ),
            "fkind_values": (
                "NULL = constant | normal | shared | array | dynamic | "
                "spill = formula record (lone PtgExp) of a non-master cell inside a dynamic-array range: formula is NULL, "
                "value is the cached element, fref is the array range, shared_master is the array master | "
                "array-member = same for a legacy multi-cell CSE array | error = see decode_errors"
            ),
            "jobs": str(jobs),
        }
        con.execute("CREATE INDEX cells_pos ON cells(sheet_idx,row,col)")
        con.execute("CREATE INDEX shared_formulas_pos ON shared_formulas(sheet_idx,master_a1)")
        con.execute("CREATE INDEX array_formulas_pos ON array_formulas(sheet_idx,master_a1)")
        meta["seconds_total"] = f"{time.time() - started:.1f}"
        con.executemany("INSERT INTO meta VALUES (?,?)", sorted(meta.items()))
        con.commit()
        n_err = con.execute("SELECT COUNT(*) FROM decode_errors").fetchone()[0]
        n_cells = con.execute("SELECT COUNT(*) FROM cells").fetchone()[0]
    finally:
        con.close()

    # Side file: shared-string flags (the main schema has no table for them).
    side = os.path.join(out_dir, "shared_strings.sqlite")
    if os.path.exists(side):
        os.remove(side)
    scon = sqlite3.connect(side)
    try:
        scon.execute("CREATE TABLE shared_strings(isst INTEGER PRIMARY KEY, text TEXT, has_rich_runs INTEGER, has_phonetic INTEGER)")
        scon.executemany(
            "INSERT INTO shared_strings VALUES (?,?,?,?)",
            ((i, sqlite_safe(s), f & 1, (f >> 1) & 1) for i, (s, f) in enumerate(zip(sst, sst_flags))),
        )
        scon.commit()
    finally:
        scon.close()

    shutil.rmtree(tmp_dir, ignore_errors=True)
    return {
        "sheets": len(workbook.sheets),
        "cells": n_cells,
        "decode_errors": n_err,
        "seconds": round(time.time() - started, 1),
        "slowest": sorted(((r["seconds"], i) for i, r in results.items()), reverse=True)[:5],
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("root", help="directory the .xlsb was unzipped into")
    parser.add_argument("out", help="SQLite file to create (overwritten)")
    parser.add_argument("--jobs", type=int, default=4, help="worker processes (default 4)")
    parser.add_argument("--source", help="the original .xlsb, only hashed (sha256) for provenance")
    args = parser.parse_args(argv)
    summary = extract(args.root, args.out, jobs=args.jobs, source=args.source)
    print(json.dumps(summary))
    return 0


if __name__ == "__main__":
    sys.exit(main())
