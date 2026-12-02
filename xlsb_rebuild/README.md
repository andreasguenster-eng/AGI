# xlsb_rebuild

Faithful, Excel-free extraction of an `.xlsb` workbook (BIFF12 records inside a
zip) into a SQLite intermediate representation: every cell record with its
cached value, every formula as canonical SpreadsheetML text, defined names,
the extern-sheet table and supporting links.

The extractor uses the Python standard library only (Python 3.13).  The
optional checks use `pyxlsb` and `pyxlsb2` purely as independent oracles.

No workbook content lives in this directory: only code.

## Running

The input is the directory a `.xlsb` was unzipped into.  The workbook is
untrusted data, so run Python in isolated mode and pass paths as arguments:

```
python3 -I extract.py <unzipped_xlsb_dir> <out.sqlite> [--jobs N] [--source original.xlsb]
```

`--source` is only hashed (sha256) for provenance.  Worksheets are parsed in
parallel (`--jobs`, default 4); the output does not depend on the job count.
A side file `shared_strings.sqlite` (table `shared_strings(isst, text,
has_rich_runs, has_phonetic)`) is written next to the output.

## Modules

| file | purpose |
| --- | --- |
| `biff12.py` | Record framing (`iter_records`), primitive readers (XLWideString, RkNumber, Xnum, UncheckedRfX), A1 helpers. |
| `ftab.py` | Built-in function index table (`iftab` -> name, fixed argument count), generated from [MS-XLSB] 2.5.98.10. |
| `formula.py` | `rgce`/`rgcb` token decoder -> canonical formula text (`decode_formula`), `FormulaContext` for names and 3-D references. |
| `workbook.py` | `workbook.bin` (sheets, defined names, extern sheets, supporting links, calc properties), `sharedStrings.bin`, `metadata.bin`, external-link parts. |
| `extract.py` | Command line: parses every sheet with a process pool and writes the database. |
| `checks/` | Re-runnable verification scripts (see below). |

### Formula text

Text is what Excel writes inside `<f>`: no leading `=`, English function
names, `,` separators, `_xlfn.` / `_xlfn._xlws.` / `_xlpm.` prefixes kept,
sheet names quoted when needed, `$` markers from the relative flags,
whole-column / whole-row references in short form (`$D:$D`, `8:8`), array
constants as `{1,2;3,4}`, the author's spaces and line breaks reproduced from
`PtgAttrSpace`, parentheses reproduced from `PtgParen`.

* A call whose `iftab` is `0x00FF` takes its callee from the first operand:
  a `PtgName` (`_xlfn.LET`, `_xlfn.SINGLE`, ...) or a `PtgNameX` (add-in
  function reached through an external link, written `[n]!Name`).
* Shared formulas: a cell that holds a lone `PtgExp` is linked to the
  `BrtShrFmla` keyed by the cell `PtgExp` points at; the shared body is decoded
  once per cell, with `PtgRefN` / `PtgAreaN` offsets resolved against that cell
  (wrapping at the sheet edge).
* Defined names: relative components are offsets from the using cell and are
  resolved against A1, as in `<definedName>`.
* A sheet-scoped name used on its own sheet is written unqualified (as Excel
  does); seen from anywhere else it is qualified with its sheet.
* Numbers are written in the shortest form that round-trips the stored double.
* Anything not fully understood raises `FormulaError`; the extractor then
  records the cell in `decode_errors` instead of emitting text.  This includes
  `PtgList` (structured references), `PtgTbl` (data tables), `PtgSxName` and
  command-equivalent (macro sheet) functions, which are recognised but not
  implemented.

### Displaced future-function names

Excel has been observed to write the `PtgName` of an `_xlfn.` call late,
immediately before a `PtgMemFunc` inside the first argument.  A strict stack
reading then yields text that is not a formula.  `decode_formula` detects this
(a future-function name that does not end up as the callee of a call), decodes
again treating such names as call markers, validates argument counts, and
reports the repair.  The extractor stores the repaired text and adds a
`decode_errors` row with `where_ = 'repaired'` so every such cell is visible.

## Database schema

```
sheets(sheet_idx PK, name, state, part, dim, n_cells, n_formulas)
cells(sheet_idx, row, col, a1, vtype, value, formula, fkind, fref,
      shared_master, style, cm, fflags)          -- index on (sheet_idx,row,col)
names(name_idx PK, name, scope_sheet_idx, hidden, is_func, is_builtin,
      formula, comment, raw_flags)
extern_sheets(xti PK, sup_index, sup_kind, first_sheet, last_sheet)
supporting_links(sup_index PK, kind, target)
shared_formulas(sheet_idx, fref, master_a1, formula_at_master, n_cells)
array_formulas(sheet_idx, fref, master_a1, formula, dynamic, always_calc)
decode_errors(sheet_idx, a1, where_, message, rgce_hex)
meta(key PK, value)
```

Conventions:

* `sheet_idx`, `row`, `col`, `name_idx` are 1-based.  `names.name_idx` is the
  index stored by `PtgName`.  `extern_sheets.xti` and `sup_index` are 0-based
  as stored; `first_sheet` / `last_sheet` are 0-based tab indexes as stored
  (`-1` deleted sheet, `-2` workbook level).
* `cells` has one row per cell record, in stream order (`rowid` order).
  `n_cells` counts all cell records, `n_formulas` all formula records
  (`BrtFmlaString/Num/Bool/Error`).
* `vtype` / `value`: `n` number (INTEGER for an integer-typed RK that is not
  divided by 100, otherwise REAL), `s` string, `b` boolean (0/1), `e` error
  literal, `blank` (NULL).
* `fkind`:
  * `NULL` constant;
  * `normal` formula stored in the cell record;
  * `shared` text expanded from a `BrtShrFmla` (`fref` = shared range,
    `shared_master` = the cell `PtgExp` points at);
  * `array` legacy array-formula master, `dynamic` dynamic-array master
    (`fref` = array range);
  * `spill` a formula record that is only a `PtgExp` link to a dynamic-array
    master elsewhere: Excel stores every cell of a spill range this way.
    `formula` is NULL, `value` is the cached element, `fref` the array range
    and `shared_master` the master cell.  `array-member` is the same for a
    legacy multi-cell array;
  * `error` the formula could not be decoded (see `decode_errors`).
* `cm` is the raw `BrtCellMeta` index (one-based index of the cell-metadata
  block, same number as `cm=` in SpreadsheetML).  `meta.dynamic_array_cm_indexes`
  lists the values that mean "dynamic array" (block of type `XLDAPR` whose
  `fDynamic` flag is set in `metadata.bin`).
* `fflags` is the formula record's `grbitFlags`; bit 1 (value 2) is
  `fAlwaysCalc`.
* `names.name` carries the `_xlnm.` prefix for built-in names
  (`_xlnm.Print_Area`), as in SpreadsheetML.
* `meta` holds the extractor version, source hashes, calc and workbook
  properties, record counts per sheet and in total (JSON keyed by record id),
  the decoded `metadata.bin` summary, external-link details and the number of
  spill records per sheet.

Not extracted (present in the parts, outside this schema): styles, column
info, merged cells, conditional formatting, data validations, hyperlinks,
comments, drawings and charts, and the formulas inside conditional-format and
data-validation rules.

## Checks

All scripts take paths as arguments and exit non-zero on failure.

| script | what it verifies |
| --- | --- |
| `checks/check1_records.py <unz> <db>` | Record accounting with an independent frame walker: cells per sheet, stream order and coordinates, expected totals, every `BrtShrFmla` / `BrtArrFmla` attached, linked cells inside their range. |
| `checks/check2_errors.py <db>` | `decode_errors` classes; no formula cell without text.  `repaired` rows are listed, not failed. |
| `checks/check3_values.py <unz> <db>` | Cached values of every cell against `pyxlsb` (numbers bit-for-bit); inline strings against `pyxlsb2`. |
| `checks/check4_formula_oracle.py <oracle_xlsx_dir> <db> [--report F]` | Formula text against a LibreOffice-converted copy, with documented normalisation, exclusions and a coverage table. |
| `checks/check4b_token_census.py <unz> <db>` | Functions and names of every token stream against `pyxlsb2`'s tokenizer, function table and name list (covers names and add-in calls that LibreOffice cannot confirm).  Slow: several minutes. |
| `checks/check5_spot.py <unz> <db>` | Prints hard formulas next to a flat disassembly of their tokens for review by eye.  Output contains workbook content. |
