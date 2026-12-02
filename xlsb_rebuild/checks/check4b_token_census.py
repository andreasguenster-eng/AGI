"""Check 4b - independent token census with pyxlsb2 (supplements check 4).

Usage: python3 -I check4b_token_census.py <unzipped_xlsb_dir> <model.sqlite> [--jobs N]
                                          [--source original.xlsb] [--names-only]

The LibreOffice oracle of check 4 cannot confirm formulas that use defined
names, lambda parameters or the Smart View add-in call, because LibreOffice
wrote ``#NAME?`` or dropped arguments there.  This check closes that gap with
a second, independent reader: pyxlsb2's token reader, its own function-name
table and its own list of BrtName records.

For every stored token stream (ordinary cell formulas, BrtShrFmla bodies,
BrtArrFmla bodies) the raw ``rgce`` bytes are located with a minimal frame
walker local to this script, tokenised by pyxlsb2, and reduced to two
multisets:

* built-in functions called (PtgFunc / PtgFuncVar through pyxlsb2's table,
  PtgAttrSum counted as SUM);
* names referenced (PtgName through pyxlsb2's BrtName list, PtgNameX as the
  external name of the supporting link).

The same two multisets are computed from the text in the database (function
identifiers followed by ``(``, identifiers that are defined names) and must be
equal.  pyxlsb2 mis-sizes three BIFF12 tokens (PtgArray, PtgAttrChoose,
PtgMemArea); streams containing them, or anything pyxlsb2 reports as unknown,
are counted as "not tokenisable by pyxlsb2" and skipped.

With ``--source`` the definitions of the defined names are also compared with
pyxlsb2's own stringifier (see ``check_name_definitions``); the LibreOffice
oracle cannot do that because it lost every name definition.

pyxlsb2 is used ONLY here, as an oracle.  Exit status 0 when no mismatch.
"""
from __future__ import annotations

import argparse
import collections
import json
import multiprocessing
import os
import re
import sqlite3
import struct
import sys

_ROOT = _DB = ""
_NAMES2 = []  # BrtName names as read by pyxlsb2
_DB_NAMES = frozenset()
_EXTERN = {}  # xti -> (sup_kind, first_sheet)
_EXT_NAMES = {}

_STRING = re.compile(r'"(?:[^"]|"")*"')
_QUOTED = re.compile(r"'(?:[^']|'')*'")
_IDENT = re.compile(r"([A-Za-z_\\][A-Za-z0-9_.\\]*)(\(|!)?")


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


def _init(root: str, db: str) -> None:
    global _ROOT, _DB, _NAMES2, _DB_NAMES, _EXTERN, _EXT_NAMES
    from pyxlsb2 import recordtypes as rt
    from pyxlsb2.recordreader import RecordReader

    _ROOT, _DB = root, db
    with open(os.path.join(root, "xl/workbook.bin"), "rb") as fh:
        _NAMES2 = [rec.name for rectype, rec in RecordReader(fh) if rectype == rt.NAME]
    con = sqlite3.connect(db)
    _DB_NAMES = frozenset(n for (n,) in con.execute("SELECT name FROM names"))
    _EXTERN = {x: (k, f) for x, k, f in con.execute("SELECT xti, sup_kind, first_sheet FROM extern_sheets")}
    # external-link names -> their 1-based index (what PtgNameX stores); one external book assumed
    links = json.loads(con.execute("SELECT value FROM meta WHERE key='external_links'").fetchone()[0])
    _EXT_NAMES = {name: i + 1 for link in links for i, name in enumerate(link["names"])}
    con.close()


def census_tokens(rgce: bytes):
    """(functions, names) multisets from pyxlsb2's reading, or None if it cannot tokenise."""
    funcs = collections.Counter()
    names = collections.Counter()
    return (funcs, names) if _census_into(rgce, funcs, names) else None


def _census_into(rgce: bytes, funcs, names) -> bool:
    from pyxlsb2 import ptgs
    from pyxlsb2.formula import Formula

    try:
        tokens = Formula.parse(rgce)._tokens
    except Exception:
        return False
    for tok in tokens:
        kind = type(tok)
        if kind is ptgs.UnknownPtg or kind is ptgs.ArrayPtg or kind is ptgs.MemAreaPtg or kind is ptgs.ExpPtg:
            return False
        if kind is ptgs.AttrPtg:
            if tok.flags == 0x04:
                return False  # PtgAttrChoose: pyxlsb2 does not skip the jump table
            if tok.flags == 0x10:
                funcs["SUM"] += 1
        elif kind is ptgs.FuncPtg:
            funcs[ptgs.function_names[tok.idx][0]] += 1
        elif kind is ptgs.FuncVarPtg:
            if tok.idx != 255:
                funcs[ptgs.function_names[tok.idx][0]] += 1
        elif kind is ptgs.NamePtg:
            names[_NAMES2[tok.idx - 1]] += 1
        elif kind is ptgs.NameXPtg:
            names[("namex", tok.sheet_idx, tok.name_idx)] += 1
        elif kind is ptgs.MemFuncPtg or kind is ptgs.MemNoMemPtg:
            # pyxlsb2 keeps the sub-expression of a Mem token as opaque bytes;
            # tokenise those bytes with pyxlsb2 as well.
            if not _census_into(tok._subex, funcs, names):
                return False
    return True


def census_text(text: str):
    """The same two multisets from canonical formula text."""
    from pyxlsb2 import ptgs

    known = _FUNCTION_NAMES or _FUNCTION_NAMES.update(v[0] for v in ptgs.function_names.values()) or _FUNCTION_NAMES
    bare = _QUOTED.sub("Q", _STRING.sub('""', text))
    funcs = collections.Counter()
    names = collections.Counter()
    for m in _IDENT.finditer(bare):
        ident, follower = m.group(1), m.group(2)
        start = m.start()
        if follower == "!":
            continue  # sheet prefix
        prefix = bare[max(0, start - 5) : start]
        if prefix.endswith("]!"):
            # name reached through an external link: "[n]!Name"
            names[("external", ident)] += 1
        elif follower == "(" and ident in known and not (start and bare[start - 1] in "._"):
            funcs[ident] += 1
        elif ident in _DB_NAMES:
            names[ident] += 1
        elif ident.startswith("_xlnm.") and ident in _DB_NAMES:
            names[ident] += 1
    return funcs, names


_FUNCTION_NAMES = set()


def _norm_names(names):
    """Bring pyxlsb2's name keys and the text's name keys to a common form."""
    out = collections.Counter()
    for key, count in names.items():
        if isinstance(key, tuple) and key[0] == "namex":
            kind, first = _EXTERN.get(key[1], (None, None))
            out[("external" if kind == "book" else "self", key[2])] += count
        elif isinstance(key, tuple):
            out[("external", _EXT_NAMES.get(key[1], key[1]))] += count
        else:
            out[key if key in _DB_NAMES else "_xlnm." + key] += count
    return out


def _check(job):
    sheet_idx, name, part = job
    con = sqlite3.connect(_DB)
    cell_text = dict(con.execute("SELECT a1, formula FROM cells WHERE sheet_idx=? AND fkind='normal'", (sheet_idx,)))
    shared_text = dict(con.execute("SELECT master_a1, formula_at_master FROM shared_formulas WHERE sheet_idx=?", (sheet_idx,)))
    array_text = dict(con.execute("SELECT master_a1, formula FROM array_formulas WHERE sheet_idx=?", (sheet_idx,)))
    con.close()
    st = collections.Counter()
    examples = []
    with open(os.path.join(_ROOT, part), "rb") as fh:
        data = fh.read()
    row = None
    last = None
    last_target = None
    for rid, off, size in walk(data):
        if rid == 0:
            row = struct.unpack_from("<I", data, off)[0]
            continue
        if 1 <= rid <= 11:
            col = struct.unpack_from("<I", data, off)[0]
            last = f"{col_letters(col)}{row + 1}"
            last_target = None
            if rid < 8:
                continue
            pos = off + 8
            if rid == 8:
                pos += 4 + 2 * struct.unpack_from("<I", data, pos)[0]
            elif rid == 9:
                pos += 8
            else:
                pos += 1
            cce = struct.unpack_from("<I", data, pos + 2)[0]
            rgce = data[pos + 6 : pos + 6 + cce]
            if cce == 5 and rgce[0] == 1:
                trow = struct.unpack_from("<I", rgce, 1)[0]
                tcol = struct.unpack_from("<I", data, pos + 6 + cce + 4)[0]
                last_target = f"{col_letters(tcol)}{trow + 1}"
                continue
            source, text = "cell", cell_text.get(last)
        elif rid == 427 or rid == 426:
            pos = off + 16 + (1 if rid == 426 else 0)
            cce = struct.unpack_from("<I", data, pos)[0]
            rgce = data[pos + 4 : pos + 4 + cce]
            source = "shared" if rid == 427 else "array"
            text = (shared_text if rid == 427 else array_text).get(last_target)
        else:
            continue
        st[source + " streams"] += 1
        if text is None:
            st["MISMATCH"] += 1
            if len(examples) < 5:
                examples.append(f"{source} stream at {last}: no text in the database")
            continue
        got = census_tokens(rgce)
        if got is None:
            st["not tokenisable by pyxlsb2"] += 1
            continue
        want_funcs, want_names = got
        have_funcs, have_names = census_text(text)
        want_names, have_names = _norm_names(want_names), _norm_names(have_names)
        st["compared"] += 1
        if want_names:
            st["compared, with names"] += 1
        if any(isinstance(k, tuple) and k[0] == "external" for k in want_names):
            st["compared, with external add-in call"] += 1
        if any(isinstance(k, str) and k.startswith("_xlfn.") for k in want_names):
            st["compared, with _xlfn. function"] += 1
        if any(isinstance(k, str) and k.startswith("_xlpm.") for k in want_names):
            st["compared, with _xlpm. parameter"] += 1
        if any(isinstance(k, str) and not k.startswith("_xl") for k in want_names):
            st["compared, with user-defined name"] += 1
        if want_funcs == have_funcs and want_names == have_names:
            st["equal"] += 1
        else:
            st["MISMATCH"] += 1
            if len(examples) < 5:
                diff_f = (want_funcs - have_funcs) + (have_funcs - want_funcs)
                diff_n = (want_names - have_names) + (have_names - want_names)
                examples.append(f"{source} stream at {last}: functions differ by {dict(diff_f)}, names differ by {dict(diff_n)}")
    return name, sheet_idx, dict(st), examples


_WHOLE_COL = re.compile(r"(\$?[A-Z]{1,3})\$?1:(\$?[A-Z]{1,3})\$?1048576(?![0-9])")
_WHOLE_ROW = re.compile(r"(?<![A-Z$])\$?A(\$?[0-9]+):\$?XFD(\$?[0-9]+)")


def check_name_definitions(root: str, db: str, source: str) -> int:
    """Defined-name definitions against pyxlsb2's own stringifier.

    pyxlsb2 prints simple reference formulas correctly but differs in layout:
    it quotes every sheet name, puts a space after commas, writes ``-1.0`` for
    ``-1`` and spells whole columns / rows as ``$Z$1:$Z$1048576`` /
    ``$A$1:$XFD$4``.  Those
    differences are normalised away (check 4's normaliser plus one regex).
    Names it cannot print (``#PTG..`` / ``#UNK..`` markers or an exception)
    are counted, not compared.  Returns the number of mismatches.
    """
    import pyxlsb2
    from pyxlsb2 import recordtypes as rt
    from pyxlsb2.formula import Formula
    from pyxlsb2.recordreader import RecordReader

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from check4_formula_oracle import normalise

    workbook = pyxlsb2.open_workbook(source)
    con = sqlite3.connect(db)
    mine = con.execute("SELECT name, is_builtin, formula FROM names ORDER BY name_idx").fetchall()
    con.close()
    with open(os.path.join(root, "xl/workbook.bin"), "rb") as fh:
        records = [rec for rectype, rec in RecordReader(fh) if rectype == rt.NAME]
    st = collections.Counter()
    problems = []
    if len(records) != len(mine):
        problems.append(f"{len(records)} BrtName records seen by pyxlsb2, {len(mine)} rows in names")
    for rec, (name, is_builtin, formula) in zip(records, mine):
        if rec.name != (name[len("_xlnm."):] if is_builtin else name):
            problems.append(f"name #{st['names'] + 1}: pyxlsb2 reads a different name")
        st["names"] += 1
        try:
            theirs = Formula.parse(rec.formula_raw).stringify(workbook)
        except Exception:
            theirs = None
        if theirs is None or "#PTG" in theirs or "#UNK" in theirs:
            st["definition not printable by pyxlsb2"] += 1
            continue
        theirs = _WHOLE_ROW.sub(r"\1:\2", _WHOLE_COL.sub(r"\1:\2", theirs))
        if normalise(theirs) == normalise(formula or ""):
            st["definition equal"] += 1
        else:
            st["definition MISMATCH"] += 1
            problems.append(f"name #{st['names']}: definition differs from pyxlsb2")
    print("defined names against pyxlsb2:")
    for key in sorted(st):
        print(f"{key:>40}: {st[key]}")
    for line in problems[:20]:
        print("    ", line)
    return len(problems)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("root")
    parser.add_argument("db")
    parser.add_argument("--jobs", type=int, default=4)
    parser.add_argument("--source", help="the original .xlsb; enables the defined-name definition check")
    parser.add_argument("--names-only", action="store_true", help="skip the (slow) token census")
    args = parser.parse_args()
    name_failures = check_name_definitions(args.root, args.db, args.source) if args.source else 0
    if args.names_only:
        return 1 if name_failures else 0
    con = sqlite3.connect(args.db)
    jobs = con.execute("SELECT sheet_idx, name, part FROM sheets ORDER BY n_formulas DESC").fetchall()
    con.close()
    total = collections.Counter()
    problems = []
    with multiprocessing.Pool(args.jobs, initializer=_init, initargs=(args.root, args.db)) as pool:
        for name, sheet_idx, st, examples in pool.imap_unordered(_check, jobs, chunksize=1):
            total.update(st)
            if examples:
                problems.append((sheet_idx, name, examples))
    print(f"sheets: {len(jobs)}")
    for key in sorted(total):
        print(f"{key:>40}: {total[key]}")
    for sheet_idx, name, examples in sorted(problems):
        print(f"sheet {sheet_idx}:")
        for line in examples:
            print("    ", line)
    return 1 if (total.get("MISMATCH") or name_failures) else 0


if __name__ == "__main__":
    sys.exit(main())
