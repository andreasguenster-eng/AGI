"""Read-only access to the extracted original workbook (the SQLite model produced by xlsb_rebuild/extract.py).

The original workbook's cached values are the tie-out figures for the lean rebuild; nothing here writes to it.
"""
from __future__ import annotations

import re
import sqlite3
from functools import lru_cache
from typing import Any

from openpyxl.utils import column_index_from_string, get_column_letter

_A1 = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)")


class V27:
    def __init__(self, db_path: str):
        self.db = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
        self._idx = {n: i for i, n in self.db.execute("select sheet_idx,name from sheets")}

    def sheet_idx(self, sheet: str) -> int:
        try:
            return self._idx[sheet]
        except KeyError:
            raise KeyError(f"original workbook has no sheet {sheet!r}") from None

    @staticmethod
    def _rc(ref: str) -> tuple[int, int]:
        m = _A1.fullmatch(ref.strip())
        if not m:
            raise ValueError(f"bad cell reference {ref!r}")
        return int(m.group(2)), column_index_from_string(m.group(1).upper())

    def val(self, sheet: str, ref: str) -> Any:
        """Cached value of one cell (None when empty)."""
        r, c = self._rc(ref)
        row = self.db.execute("select value from cells where sheet_idx=? and row=? and col=?",
                              (self.sheet_idx(sheet), r, c)).fetchone()
        return row[0] if row else None

    def formula(self, sheet: str, ref: str) -> str | None:
        r, c = self._rc(ref)
        row = self.db.execute("select formula from cells where sheet_idx=? and row=? and col=?",
                              (self.sheet_idx(sheet), r, c)).fetchone()
        return row[0] if row else None

    def block(self, sheet: str, rng: str) -> list[list[Any]]:
        """Cached values of a rectangular range as a row-major list of lists (None for empty cells)."""
        a, b = rng.split(":")
        r1, c1 = self._rc(a)
        r2, c2 = self._rc(b)
        out = [[None] * (c2 - c1 + 1) for _ in range(r2 - r1 + 1)]
        for r, c, v in self.db.execute(
                "select row,col,value from cells where sheet_idx=? and row between ? and ? and col between ? and ?",
                (self.sheet_idx(sheet), r1, r2, c1, c2)):
            out[r - r1][c - c1] = v
        return out

    def column(self, sheet: str, col: str, r1: int, r2: int) -> dict[int, Any]:
        c = column_index_from_string(col)
        return dict(self.db.execute(
            "select row,value from cells where sheet_idx=? and col=? and row between ? and ?",
            (self.sheet_idx(sheet), c, r1, r2)))

    def row(self, sheet: str, row: int, c1: str, c2: str) -> dict[str, Any]:
        a, b = column_index_from_string(c1), column_index_from_string(c2)
        return {get_column_letter(c): v for c, v in self.db.execute(
            "select col,value from cells where sheet_idx=? and row=? and col between ? and ?",
            (self.sheet_idx(sheet), row, a, b))}
