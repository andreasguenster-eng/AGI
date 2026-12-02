"""Check 4 - formula-text oracle against the LibreOffice-converted workbook.

Usage: python3 -I check4_formula_oracle.py <unzipped_oracle_xlsx_dir> <model.sqlite>
                                           [--report FILE] [--jobs N] [--examples N]

The LibreOffice conversion is lossy and is NOT a source of truth, but for the
formulas it did not mangle its ``<f>`` text is an independent rendering of the
same token streams.  This script compares, cell by cell, the text stored in
``cells.formula`` with the oracle's ``<f>`` text.

Excluded oracle formulas (counted and reported, never silently dropped)
-----------------------------------------------------------------------
* every formula of the sheets where the oracle was reported to have lost
  formulas (``LOSSY_SHEETS``): they are kept out of the main comparison and
  compared in a second, separately reported block;
* formulas containing ``#NAME?`` or ``#NAME!`` (LibreOffice could not resolve
  a name or a LAMBDA/MAP construct; ``#NAME!`` is not an Excel error literal
  at all and only appears where LibreOffice emitted a broken call);
* formulas containing ``_xlfn.SINGLE()`` (LibreOffice dropped the argument,
  an add-in call, of the implicit-intersection operator);
* formulas containing any other ``_xlfn.<NAME>()`` call with an empty
  argument list except SHEET/SHEETS (same damage: argument dropped).

Excluded formulas are still put through a weaker test that is reported but
is not part of the pass criteria: ``wildcard_consistent`` checks that all the
text LibreOffice did not damage is present, in order, in the database text
("excluded_but_consistent" / "excluded_not_consistent").

Oracle formulas on cells that hold no formula in the workbook
-------------------------------------------------------------
LibreOffice writes boolean constants as ``<f>TRUE()</f>`` / ``<f>FALSE()</f>``.
Such a cell is accepted (and counted) when the workbook cell is a boolean
constant of the same value; anything else one-sided is a failure.

Normalisation applied to BOTH sides before comparing
----------------------------------------------------
1. The text is split into string literals (``"..."``), quoted sheet names
   (``'...'``) and the rest.  String literals are never touched.
2. Quoted sheet names are unquoted (``'Tax Analysis'!A1`` -> ``Tax Analysis!A1``)
   because the two writers quote under different rules.
3. In the rest: all white space is removed (Excel keeps the author's spaces
   and line breaks, LibreOffice re-flows them); ``TRUE()`` / ``FALSE()`` are
   folded to ``TRUE`` / ``FALSE`` (LibreOffice writes the boolean literal
   token as a function call); numeric literals are re-rendered through
   ``float`` so ``1.0`` equals ``1`` and ``5.0E-2`` equals ``0.05``.
4. The ``aca`` attribute is ignored.  ``t="array"`` on the oracle side is
   compared separately with ``fkind`` (array/dynamic) and reported.
   LibreOffice writes shared formulas expanded, which is exactly how
   ``cells.formula`` stores them, so nothing has to be done for them.

Rewrites LibreOffice is known to make (classified, not counted as mismatch)
---------------------------------------------------------------------------
Each entry of ``KNOWN_REWRITES`` is a pair of regular-expression substitutions
applied to both sides only AFTER a plain mismatch; a pair that then compares
equal is counted under that rewrite's name.  The BIFF12 token stream is the
truth in each of them; see the comment next to each entry.

Everything else is a real mismatch: reported grouped by the pair of tokens at
the first difference (digits masked).  Exit status 0 when there is none.
"""
from __future__ import annotations

import argparse
import html
import multiprocessing
import os
import re
import sqlite3
import sys

LOSSY_SHEETS = ("ING_TB_USD", "ING_TB_LOC", "ING_ICP_USD")

_CELL = re.compile(r'<c r="([A-Z]+[0-9]+)"[^>]*><f([^>]*?)(?:/>|>([^<]*)</f>)')
_SEGMENTS = re.compile(r'"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'')
_WS = re.compile(r"\s+")
_BOOL_CALL = re.compile(r"\b(TRUE|FALSE)\(\)")
_NUMBER = re.compile(r"(?<![A-Za-z0-9_.$!:#])(\d+\.\d*(?:[Ee][+-]?\d+)?|\d+[Ee][+-]?\d+|\.\d+(?:[Ee][+-]?\d+)?)(?![A-Za-z0-9_(.])")
_TOKEN_CHARS = re.compile(r"[A-Za-z0-9_.$#?]")
#: An _xlfn function written with an empty argument list.  Only SHEET and
#: SHEETS can legitimately be called without arguments; for every other one
#: LibreOffice lost the argument (same damage as "_xlfn.SINGLE()").
_EMPTY_FUTURE_CALL = re.compile(r"_xlfn\.(?!SHEETS?\(\))[A-Za-z0-9_.]+\(\)")

#: (name, [(pattern, replacement), ...]) - see module docstring.
KNOWN_REWRITES = []


def _num(match: "re.Match[str]") -> str:
    x = float(match.group(1))
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    return repr(x).upper()


def normalise(text: str, ws: bool = True, bools: bool = True, quotes: bool = True, numbers: bool = True) -> str:
    """Apply the normalisation rules of the module docstring (each can be switched off)."""
    out = []
    pos = 0
    for m in _SEGMENTS.finditer(text):
        if m.start() > pos:
            out.append(_plain(text[pos : m.start()], ws, bools, numbers))
        seg = m.group(0)
        if seg[0] == "'" and quotes:
            out.append(seg[1:-1].replace("''", "'"))
        else:
            out.append(seg)
        pos = m.end()
    if pos < len(text):
        out.append(_plain(text[pos:], ws, bools, numbers))
    return "".join(out)


def _plain(text: str, ws: bool, bools: bool, numbers: bool) -> str:
    if ws:
        text = _WS.sub("", text)
    if bools:
        text = _BOOL_CALL.sub(r"\1", text)
    if numbers and ("." in text or "E" in text or "e" in text):
        text = _NUMBER.sub(_num, text)
    return text


_RULES = ("ws", "bools", "quotes", "numbers")


def rule_needed(otext: str, mtext: str) -> str:
    """Which single normalisation rule makes the two texts equal (or 'several rules')."""
    for rule in _RULES:
        flags = {r: r == rule for r in _RULES}
        if normalise(otext, **flags) == normalise(mtext, **flags):
            return rule
    return "several rules"


_IDENT = re.compile(r"[A-Za-z_\\][A-Za-z0-9_.\\]*")
_STRING = re.compile(r'"(?:[^"]|"")*"')
_WHOLE = re.compile(r"(?<![A-Za-z0-9_.])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![A-Za-z0-9_(])|(?<![A-Za-z0-9_.:])\$?[0-9]+:\$?[0-9]+(?![A-Za-z0-9_.:])")


def features(text: str, fkind: str, user_names: frozenset) -> list:
    """Coarse feature tags of a formula, used for the coverage table."""
    tags = [f"kind:{fkind}"]
    if '"' in text:
        tags.append("string literal")
        bare = _STRING.sub('""', text)
    else:
        bare = text
    if "!" in bare:
        tags.append("sheet-qualified reference")
    if "[" in bare:
        tags.append("external link [n]")
    if "_xlfn." in bare:
        tags.append("_xlfn. future function")
    if "_xlfn.SINGLE(" in bare:
        tags.append("_xlfn.SINGLE")
    if "_xlpm." in bare:
        tags.append("_xlpm. lambda parameter")
    if "{" in bare:
        tags.append("array constant")
    if ":" in bare and _WHOLE.search(bare):
        tags.append("whole column / row reference")
    if "#REF!" in bare:
        tags.append("#REF! reference")
    if "\n" in bare or "  " in bare or ", " in bare or " ," in bare:
        tags.append("author white space")
    if user_names and not user_names.isdisjoint(_IDENT.findall(bare)):
        tags.append("defined name")
    return tags


_WILDCARD = re.compile(r"#NAME[?!]|_xlfn\.SINGLE\(\)|_xlfn\.[A-Za-z0-9_.]+\(\)")
_NAME_GAP = re.compile(r"(?:[^!,()&=<>+*/^{};\"-]+!)?[A-Za-z_\\][A-Za-z0-9_.\\?]*")


def _balanced(text: str) -> bool:
    """True when parentheses outside string literals are balanced."""
    depth = 0
    in_string = False
    for ch in text:
        if ch == '"':
            in_string = not in_string
        elif not in_string:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth < 0:
                    return False
    return depth == 0 and not in_string


def wildcard_consistent(oracle_norm: str, db_norm: str) -> bool:
    """Compare a mangled oracle formula with the database text.

    Every piece of the oracle text that LibreOffice did not damage must be
    present in the database text, in order and with nothing else in between
    except: a defined name (optionally sheet-qualified) where the oracle
    shows ``#NAME?``, and a balanced argument list where the oracle shows an
    emptied ``_xlfn.X()`` call.  This validates everything around the damage.
    """
    pos = 0  # position in the database text
    last = 0
    pending = None  # wildcard kind waiting for its gap text
    for m in list(_WILDCARD.finditer(oracle_norm)) + [None]:
        literal = oracle_norm[last : m.start()] if m else oracle_norm[last:]
        if m is not None and m.group(0).endswith("()"):
            # keep "_xlfn.X(" and ")" as literals around the argument gap
            literal += m.group(0)[:-1]
        if pending is None:
            if not db_norm.startswith(literal, pos):
                return False
            pos += len(literal)
        else:
            if pending == "args":
                literal = ")" + literal
            if m is None:
                # the last literal must end the text
                if not db_norm.endswith(literal) or len(db_norm) - len(literal) < pos:
                    return False
                found = len(db_norm) - len(literal)
            else:
                found = db_norm.find(literal, pos) if literal else pos
                # an empty literal between two wildcards cannot be located
                if found < 0:
                    return False
            # choose the first position at which the gap is acceptable
            while True:
                gap = db_norm[pos:found]
                ok = bool(_NAME_GAP.fullmatch(gap)) if pending == "name" else _balanced(gap)
                if ok or m is None or not literal:
                    break
                found = db_norm.find(literal, found + 1)
                if found < 0:
                    return False
            if not ok:
                return False
            pos = found + len(literal)
        if m is None:
            break
        pending = "args" if m.group(0).endswith("()") else "name"
        last = m.end()
    return pos == len(db_norm)


def _token_at(text: str, i: int) -> str:
    """The identifier-like token around position i, digits masked."""
    if i >= len(text):
        return "<end>"
    a = i
    while a > 0 and _TOKEN_CHARS.match(text[a - 1]):
        a -= 1
    b = i
    while b < len(text) and _TOKEN_CHARS.match(text[b]):
        b += 1
    token = text[a:b] if b > a else text[i : i + 1]
    return re.sub(r"[0-9]+", "#", token)[:40]


_ROOT = _DB = ""
_NAMES: frozenset = frozenset()


def _init(root: str, db: str) -> None:
    global _ROOT, _DB, _NAMES
    _ROOT, _DB = root, db
    con = sqlite3.connect(db)
    _NAMES = frozenset(
        n for (n,) in con.execute("SELECT name FROM names WHERE is_builtin=0 AND name NOT LIKE '\\_xl%' ESCAPE '\\'")
    )
    con.close()


def _compare(job):
    sheet_idx, name, target = job
    with open(os.path.join(_ROOT, "xl", target), encoding="utf-8") as fh:
        data = fh.read()
    oracle = {}
    oracle_array = {}
    for m in _CELL.finditer(data):
        oracle[m.group(1)] = html.unescape(m.group(3) or "")
        if 't="array"' in m.group(2):
            ref = re.search(r'ref="([^"]*)"', m.group(2))
            oracle_array[m.group(1)] = ref.group(1) if ref else ""
    del data
    con = sqlite3.connect(_DB)
    mine = {}
    bool_constants = {}
    for a1, formula, fkind, fref, vtype, value in con.execute(
        "SELECT a1, formula, fkind, fref, vtype, value FROM cells WHERE sheet_idx=? AND (fkind IS NOT NULL OR vtype='b')",
        (sheet_idx,),
    ):
        if fkind is None:
            bool_constants[a1] = value
        else:
            mine[a1] = (formula, fkind, fref)
    con.close()
    lossy = name in LOSSY_SHEETS
    st = {
        "sheet_idx": sheet_idx, "name": name, "lossy": lossy,
        "oracle_formulas": len(oracle),
        "db_formulas": sum(1 for v in mine.values() if v[0] is not None),
        "db_spill": sum(1 for v in mine.values() if v[1] in ("spill", "array-member")),
        "excluded_name_error": 0, "excluded_single": 0, "excluded_empty_future_call": 0,
        "excluded_but_consistent": 0, "excluded_not_consistent": 0, "inconsistent_examples": [],
        "compared": 0, "equal_raw": 0, "equal_normalised": 0, "known_rewrite": {}, "mismatch": 0,
        "oracle_bool_constant_as_formula": 0, "oracle_formula_on_spill_cell": 0,
        "only_oracle": [], "only_db": 0, "only_db_examples": [], "patterns": {},
        "array_flag_diff": 0, "array_flag_examples": [], "rules": {}, "coverage": {},
    }
    verified = set()
    for a1, otext in oracle.items():
        entry = mine.get(a1)
        if entry is None or entry[0] is None:
            # The oracle has a formula where the workbook has none.
            if entry is None and a1 in bool_constants and otext in ("TRUE()", "FALSE()") and (otext == "TRUE()") == bool(bool_constants[a1]):
                st["oracle_bool_constant_as_formula"] += 1  # LibreOffice writes boolean constants as formulas
            elif entry is not None:
                st["oracle_formula_on_spill_cell"] += 1
                st["only_oracle"].append((a1, otext[:120], entry[1]))
            else:
                st["only_oracle"].append((a1, otext[:120], None))
            continue
        mtext, fkind, fref = entry
        excluded = None
        if "#NAME?" in otext or "#NAME!" in otext:
            excluded = "excluded_name_error"
        elif "_xlfn.SINGLE()" in otext:
            excluded = "excluded_single"
        elif _EMPTY_FUTURE_CALL.search(otext):
            excluded = "excluded_empty_future_call"
        if excluded:
            st[excluded] += 1
            # Not part of the pass criteria: is everything around the damage identical?
            if wildcard_consistent(normalise(otext), normalise(mtext)):
                st["excluded_but_consistent"] += 1
            else:
                st["excluded_not_consistent"] += 1
                if len(st["inconsistent_examples"]) < 3:
                    st["inconsistent_examples"].append((a1, otext[:300], mtext[:300]))
            continue
        st["compared"] += 1
        is_array_db = fkind in ("array", "dynamic")
        if (a1 in oracle_array) != is_array_db:
            st["array_flag_diff"] += 1
            if len(st["array_flag_examples"]) < 3:
                st["array_flag_examples"].append((a1, fkind, fref, oracle_array.get(a1)))
        if otext == mtext:
            st["equal_raw"] += 1
            verified.add(a1)
            continue
        on, mn = normalise(otext), normalise(mtext)
        if on == mn:
            st["equal_normalised"] += 1
            verified.add(a1)
            rule = rule_needed(otext, mtext)
            st["rules"][rule] = st["rules"].get(rule, 0) + 1
            continue
        for rname, subs in KNOWN_REWRITES:
            o2, m2 = on, mn
            for pattern, repl in subs:
                o2 = re.sub(pattern, repl, o2)
                m2 = re.sub(pattern, repl, m2)
            if o2 == m2:
                st["known_rewrite"][rname] = st["known_rewrite"].get(rname, 0) + 1
                break
        else:
            st["mismatch"] += 1
            i = 0
            limit = min(len(on), len(mn))
            while i < limit and on[i] == mn[i]:
                i += 1
            key = f"oracle {_token_at(on, i)!r} vs db {_token_at(mn, i)!r}"
            slot = st["patterns"].setdefault(key, [0, None])
            slot[0] += 1
            if slot[1] is None:
                slot[1] = (name, a1, on[max(0, i - 60) : i + 80], mn[max(0, i - 60) : i + 80])
    cover = st["coverage"]
    for a1, (mtext, fkind, fref) in mine.items():
        if mtext is None:
            continue
        if a1 not in oracle:
            st["only_db"] += 1
            if len(st["only_db_examples"]) < 3:
                st["only_db_examples"].append((a1, fkind, mtext[:100]))
        ok = a1 in verified
        for tag in features(mtext, fkind, _NAMES):
            slot = cover.setdefault(tag, [0, 0])
            slot[0] += 1
            if ok:
                slot[1] += 1
    return st


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("oracle_root")
    parser.add_argument("db")
    parser.add_argument("--report", help="write the full mismatch report (contains formula text) to this file")
    parser.add_argument("--jobs", type=int, default=4)
    parser.add_argument("--examples", type=int, default=40, help="patterns to print")
    args = parser.parse_args()

    root = args.oracle_root
    with open(os.path.join(root, "xl/workbook.xml"), encoding="utf-8") as fh:
        wbxml = fh.read()
    with open(os.path.join(root, "xl/_rels/workbook.xml.rels"), encoding="utf-8") as fh:
        rels = dict(re.findall(r'<Relationship Id="([^"]+)"[^>]*?Target="([^"]+)"', fh.read()))
    oracle_sheets = [
        (html.unescape(n), rels[r]) for n, r in re.findall(r'<sheet name="([^"]*)"[^>]*?r:id="([^"]+)"', wbxml)
    ]
    con = sqlite3.connect(args.db)
    db_sheets = dict(con.execute("SELECT name, sheet_idx FROM sheets").fetchall())
    con.close()
    missing = [n for n, _ in oracle_sheets if n not in db_sheets]
    extra = sorted(set(db_sheets) - {n for n, _ in oracle_sheets})
    order_same = [n for n, _ in oracle_sheets] == [n for n, _ in sorted(db_sheets.items(), key=lambda kv: kv[1])]
    jobs = [(db_sheets[n], n, t) for n, t in oracle_sheets if n in db_sheets]
    jobs.sort(key=lambda j: -os.path.getsize(os.path.join(root, "xl", j[2])))

    results = []
    with multiprocessing.Pool(args.jobs, initializer=_init, initargs=(root, args.db)) as pool:
        for st in pool.imap_unordered(_compare, jobs, chunksize=1):
            results.append(st)
    results.sort(key=lambda s: s["sheet_idx"])

    keys = ("oracle_formulas", "db_formulas", "db_spill", "excluded_name_error", "excluded_single",
            "excluded_empty_future_call", "excluded_but_consistent", "excluded_not_consistent", "compared", "equal_raw", "equal_normalised", "mismatch",
            "oracle_bool_constant_as_formula", "oracle_formula_on_spill_cell", "only_db", "array_flag_diff")
    lines = []
    out = lines.append
    out(f"sheets: oracle {len(oracle_sheets)}, database {len(db_sheets)}, same order: {order_same}, missing in db: {missing}, extra in db: {extra}")
    report_only = []
    failures = 0
    all_only_oracle = []
    for title, group in (
        ("MAIN COMPARISON (all sheets except the lossy ones)", [s for s in results if not s["lossy"]]),
        (f"LOSSY SHEETS {LOSSY_SHEETS} (excluded from the main comparison, compared here for information)", [s for s in results if s["lossy"]]),
    ):
        total = {k: sum(s[k] for s in group) for k in keys}
        rewrites = {}
        patterns = {}
        only_oracle = []
        for s in group:
            for k, v in s["known_rewrite"].items():
                rewrites[k] = rewrites.get(k, 0) + v
            for k, (count, example) in s["patterns"].items():
                slot = patterns.setdefault(k, [0, example])
                slot[0] += count
            only_oracle.extend((s["name"],) + tuple(x) for x in s["only_oracle"])
        all_only_oracle.extend(only_oracle)
        failures += total["mismatch"] + len(only_oracle) + total["only_db"]
        out("")
        out(title)
        for k in keys:
            out(f"{k:>32}: {total[k]}")
        out(f"{'known_rewrite':>32}: {sum(rewrites.values())}  {rewrites}")
        out(f"{'only_oracle (unexplained)':>32}: {len(only_oracle)}")
        accounted = (total["excluded_name_error"] + total["excluded_single"] + total["excluded_empty_future_call"] + total["compared"]
                     + total["oracle_bool_constant_as_formula"] + len(only_oracle))
        out(f"{'oracle formulas accounted for':>32}: {accounted} of {total['oracle_formulas']}")
        out(f"  mismatch patterns ({len(patterns)}), by first differing token:")
        for n, (key, (count, example)) in enumerate(sorted(patterns.items(), key=lambda kv: -kv[1][0])):
            line = f"  {count:>7}  {key}"
            if n < args.examples:
                out(line)
            report_only.append(line)
            report_only.append(f"           e.g. {example[0]}!{example[1]}\n             oracle: ...{example[2]!r}\n             db:     ...{example[3]!r}")
        rules = {}
        for s in group:
            for k, v in s["rules"].items():
                rules[k] = rules.get(k, 0) + v
        out(f"  equal only after normalisation, by the single rule that was needed: {dict(sorted(rules.items()))}")
        out("  sheets with any mismatch / one-sided formula / array-flag difference:")
        for s in group:
            if s["mismatch"] or s["only_oracle"] or s["only_db"] or s["array_flag_diff"]:
                out(f"    [{s['sheet_idx']:>3}] {s['name']}: compared {s['compared']}, mismatch {s['mismatch']}, "
                    f"only_oracle {len(s['only_oracle'])}, only_db {s['only_db']}, array_flag_diff {s['array_flag_diff']}")
    only_oracle = all_only_oracle
    # ---- defined names: the oracle's <definedName> entries against the names table
    con = sqlite3.connect(args.db)
    db_names = {}
    for name, scope, formula in con.execute("SELECT name, scope_sheet_idx, formula FROM names"):
        db_names[(name, scope)] = formula
    con.close()
    oracle_names = []
    for attrs, text in re.findall(r"<definedName([^>]*)>([^<]*)</definedName>", wbxml):
        nm = re.search(r'name="([^"]*)"', attrs)
        local = re.search(r'localSheetId="([0-9]+)"', attrs)
        oracle_names.append((html.unescape(nm.group(1)), int(local.group(1)) + 1 if local else None, html.unescape(text)))
    n_equal = n_norm = n_mangled = n_empty = 0
    name_problems = []
    for name, scope, text in oracle_names:
        mine = db_names.get((name, scope))
        if mine is None:
            name_problems.append(f"{name!r} (scope {scope}): not in the names table")
        elif text == "":
            n_empty += 1  # LibreOffice kept the name but lost its definition
        elif "#NAME" in text or "#REF!" in text and "#REF!" not in mine:
            n_mangled += 1
        elif text == mine:
            n_equal += 1
        elif normalise(text) == normalise(mine):
            n_norm += 1
        else:
            name_problems.append(f"{name!r} (scope {scope}): oracle {text[:80]!r} vs db {mine[:80]!r}")
    oracle_keys = {(n, sc) for n, sc, _ in oracle_names}
    not_in_oracle = sorted(k[0] for k in db_names if k not in oracle_keys)
    out("")
    out("DEFINED NAMES")
    out(f"  names table: {len(db_names)}, oracle <definedName>: {len(oracle_names)}")
    out(f"  same (name, scope) present in the names table: {len(oracle_names) - sum(1 for p in name_problems if 'not in the names table' in p)}")
    out(f"  definition text: equal {n_equal}, equal after normalisation {n_norm}, oracle definition EMPTY {n_empty}, "
        f"oracle text mangled (#NAME / #REF!) {n_mangled}, mismatch {len(name_problems)}")
    if n_empty:
        out("  (the oracle lost the definition text of those names, which is why it writes #NAME? wherever a name is used;")
        out("   name definitions are checked against pyxlsb2 in check4b instead)")
    hidden_future = sum(1 for n in not_in_oracle if n.startswith("_xlfn.") or n.startswith("_xlpm."))
    out(f"  in the names table but not written by the oracle: {len(not_in_oracle)} (of which _xlfn./_xlpm. placeholders: {hidden_future})")
    for line in name_problems[:20]:
        out("    NAME MISMATCH " + line)
    report_only.append("NAMES NOT WRITTEN BY THE ORACLE: " + repr(not_in_oracle))
    failures += len(name_problems)

    cover = {}
    for s in results:
        for tag, (n_all, n_ok) in s["coverage"].items():
            slot = cover.setdefault(tag, [0, 0])
            slot[0] += n_all
            slot[1] += n_ok
    out("")
    out("COVERAGE (all sheets): database formulas having a feature / of which confirmed equal by the oracle")
    for tag, (n_all, n_ok) in sorted(cover.items()):
        out(f"  {tag:<32} {n_all:>8} {n_ok:>8}  {100.0 * n_ok / n_all:5.1f}%")
    print("\n".join(lines))
    if args.report:
        with open(args.report, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n\nDETAIL\n" + "\n".join(report_only) + "\n\nONLY IN ORACLE\n")
            for row in only_oracle:
                fh.write(repr(row) + "\n")
            fh.write("\nONLY IN DB (examples) / ARRAY FLAG DIFFERENCES (examples)\n")
            for s in results:
                for row in s["only_db_examples"]:
                    fh.write(repr(("only_db", s["name"]) + tuple(row)) + "\n")
                for row in s["array_flag_examples"]:
                    fh.write(repr(("array_flag", s["name"]) + tuple(row)) + "\n")
            fh.write("\nEXCLUDED AND NOT WILDCARD-CONSISTENT (examples)\n")
            for s in results:
                for row in s["inconsistent_examples"]:
                    fh.write(repr((s["name"],) + tuple(row)) + "\n")
        print(f"\nfull report written to {args.report}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
