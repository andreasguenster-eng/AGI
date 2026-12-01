"""Check 2 - decode_errors must be empty (or every class explained).

Usage: python3 -I check2_errors.py <model.sqlite>

Prints the error classes grouped by (where_, message with digits masked) and
also verifies that no formula cell was left without text: every cell whose
fkind is normal/shared/array/dynamic has a non-empty formula, and no cell has
fkind 'error'.
"""
from __future__ import annotations

import re
import sqlite3
import sys


def main() -> int:
    con = sqlite3.connect(sys.argv[1])
    n = con.execute("SELECT COUNT(*) FROM decode_errors").fetchone()[0]
    print(f"decode_errors rows: {n}")
    classes = {}
    for where, message in con.execute("SELECT where_, message FROM decode_errors"):
        key = (where, re.sub(r"[0-9]+", "#", message))
        classes[key] = classes.get(key, 0) + 1
    for (where, message), count in sorted(classes.items(), key=lambda kv: -kv[1]):
        print(f"  {count:>8}  [{where}] {message}")
    no_text = con.execute(
        "SELECT COUNT(*) FROM cells WHERE fkind IN ('normal','shared','array','dynamic') AND (formula IS NULL OR formula='')"
    ).fetchone()[0]
    err_kind = con.execute("SELECT COUNT(*) FROM cells WHERE fkind='error'").fetchone()[0]
    stray = con.execute(
        "SELECT COUNT(*) FROM cells WHERE formula IS NOT NULL AND (fkind IS NULL OR fkind IN ('spill','array-member'))"
    ).fetchone()[0]
    names_no_text = con.execute("SELECT COUNT(*) FROM names WHERE formula IS NULL").fetchone()[0]
    print(f"formula cells without text: {no_text}")
    print(f"cells with fkind='error': {err_kind}")
    print(f"non-formula cells carrying text: {stray}")
    print(f"defined names without formula text: {names_no_text}")
    return 1 if (n or no_text or err_kind or stray) else 0


if __name__ == "__main__":
    sys.exit(main())
