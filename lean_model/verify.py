"""Verification harness for the lean workbook.

1. Recalculate the workbook with LibreOffice (independent of Excel and of the build code).
2. Fail on any formula error.
3. Compare every registered tie-out cell with the original workbook's cached value.
4. Read every registered in-workbook check and report its status.

Run:  python3 -m lean_model.verify <lean.xlsx> <ties.json> [--recalc-script PATH]
The ties file is written by the build (lean cell, original cell, expected value, tolerance).
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from typing import Any

from openpyxl import load_workbook

import glob
import os


def _find_recalc() -> str:
    """Locate the LibreOffice recalculation script: LEAN_RECALC_SCRIPT, else the installed spreadsheet skill."""
    env = os.environ.get("LEAN_RECALC_SCRIPT")
    if env:
        return env
    hits = sorted(glob.glob(os.path.expanduser("~/.claude/skills/**/xlsx/scripts/recalc.py"), recursive=True))
    return hits[0] if hits else "recalc.py"


DEFAULT_RECALC = _find_recalc()


def recalc(path: str, script: str = DEFAULT_RECALC, timeout: int = 900) -> dict[str, Any]:
    p = subprocess.run([sys.executable, script, path, str(timeout)], capture_output=True, text=True, timeout=timeout + 60)
    try:
        return json.loads(p.stdout)
    except json.JSONDecodeError:
        return {"error": f"recalc produced no JSON (exit {p.returncode}): {p.stdout[-400:]} {p.stderr[-400:]}"}


def _cell(wb, ref: str):
    sheet, addr = ref.rsplit("!", 1)
    return wb[sheet.strip("'").replace("''", "'")][addr.replace("$", "")].value


def compare(path: str, ties: list[dict[str, Any]], checks: list[dict[str, Any]]) -> dict[str, Any]:
    wb = load_workbook(path, data_only=True)
    rows = []
    for t in ties:
        got = _cell(wb, t["lean"])
        exp = t["expected"]
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            ok = isinstance(got, (int, float)) and abs(got - exp) <= t.get("tol", 0.005)
            diff = (got - exp) if isinstance(got, (int, float)) else None
        else:
            ok = (got == exp) or (got in (None, "") and exp in (None, ""))
            diff = None
        rows.append({**t, "got": got, "diff": diff, "ok": bool(ok)})
    chk = [{**c, "status": _cell(wb, c["ref"])} for c in checks]
    return {
        "ties_total": len(rows),
        "ties_ok": sum(r["ok"] for r in rows),
        "ties_failed": [r for r in rows if not r["ok"]],
        "ties": rows,
        "checks": chk,
        "checks_not_pass": [c for c in chk if c["status"] != "PASS"],
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook")
    ap.add_argument("ties")
    ap.add_argument("--recalc-script", default=DEFAULT_RECALC)
    ap.add_argument("--no-recalc", action="store_true")
    ap.add_argument("--report")
    a = ap.parse_args(argv)
    spec = json.load(open(a.ties))
    rc = {"status": "skipped"} if a.no_recalc else recalc(a.workbook, a.recalc_script)
    print("recalculation:", json.dumps({k: v for k, v in rc.items() if k != "error_summary"}))
    if rc.get("error") or rc.get("status") == "errors_found":
        print(json.dumps(rc.get("error_summary", rc), indent=1)[:4000])
    res = compare(a.workbook, spec.get("ties", []), spec.get("checks", []))
    print(f"tie-outs: {res['ties_ok']} of {res['ties_total']} agree with the original workbook")
    by_group: dict[str, list[int]] = {}
    for r in res["ties"]:
        g = by_group.setdefault(r.get("group") or "", [0, 0])
        g[0] += r["ok"]; g[1] += 1
    for g, (ok, n) in sorted(by_group.items()):
        print(f"   {g or '(ungrouped)':40} {ok:>5} / {n}")
    for r in res["ties_failed"][:60]:
        print(f"   DIFF {r['label'][:60]:60} lean {r['lean']} = {r['got']!r}   original {r['source']} = {r['expected']!r}   diff {r['diff']}")
    print(f"in-workbook checks: {len(res['checks']) - len(res['checks_not_pass'])} of {len(res['checks'])} read PASS")
    for c in res["checks_not_pass"][:60]:
        print(f"   {c['id']:14} {c['status']!s:10} {c['description'][:90]}")
    if a.report:
        json.dump({"recalc": rc, **res}, open(a.report, "w"), indent=1, default=str)
    clean = rc.get("status") in ("success", "skipped") and not res["ties_failed"]
    return 0 if clean else 1


if __name__ == "__main__":
    raise SystemExit(main())
