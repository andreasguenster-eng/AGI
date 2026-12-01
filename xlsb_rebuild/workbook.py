"""Workbook-level parts: workbook.bin, sharedStrings.bin, metadata.bin, externalLinks.

Everything a worksheet parser needs to print formulas (sheet names, defined
names, the extern-sheet table, supporting links) is gathered into a
:class:`Workbook`, which is cheap to pickle to worker processes.
"""
from __future__ import annotations

import os
import re
import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree

import biff12
from biff12 import iter_records, read_nullable_wide_string, read_u32, read_wide_string
from formula import MODE_NAME, FormulaContext, FormulaError, SupLink, decode_formula

# Record ids local to this module ([MS-XLSB] 2.3.2 record enumeration).
_BRT_SST_ITEM = 19
_BRT_NAME = 39
_BRT_MDB = 51
_BRT_BEGIN_FMD = 52
_BRT_WB_PROP = 153
_BRT_BUNDLE_SH = 156
_BRT_CALC_PROP = 157
_BRT_BEGIN_ESMDTINFO = 334
_BRT_MDTINFO = 335
_BRT_BEGIN_ESMDB = 337
_BRT_BEGIN_ESFMD = 339
_BRT_BEGIN_EXTERNALS = 353
_BRT_END_EXTERNALS = 354
_BRT_SUP_BOOK_SRC = 355
_BRT_SUP_SELF = 357
_BRT_SUP_SAME = 358
_BRT_SUP_TABS = 359
_BRT_BEGIN_SUP_BOOK = 360
_BRT_PLACEHOLDER_NAME = 361
_BRT_EXTERN_SHEET = 362
_BRT_SUP_NAME_START = 577
_BRT_SUP_ADDIN = 667
_BRT_DYNAMIC_ARRAY_PR = 4097  # BrtEndDynamicArrayPr carries the flags

_SHEET_STATES = {0: "visible", 1: "hidden", 2: "veryHidden"}

_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


@dataclass
class SheetInfo:
    index: int  # 1-based tab order
    name: str
    state: str
    tab_id: int
    rel_id: str
    part: str  # e.g. xl/worksheets/sheet150.bin


@dataclass
class DefinedName:
    index: int  # 1-based, BrtName order (what PtgName stores)
    name: str  # as written in <definedName>; built-ins carry the _xlnm. prefix
    scope: Optional[int]  # zero-based sheet index, None = workbook scope
    flags: int
    hidden: bool
    is_func: bool
    is_builtin: bool
    is_future_function: bool  # hidden _xlfn.* function name (fFutureFunction and fFunc)
    comment: Optional[str]
    rgce: bytes
    rgcb: bytes
    formula: Optional[str] = None
    error: Optional[str] = None
    notes: List[str] = field(default_factory=list)  # repairs applied while decoding


@dataclass
class Workbook:
    sheets: List[SheetInfo]
    names: List[DefinedName]
    xti: List[Tuple[int, int, int]]
    sups: List[SupLink]
    calc_props: Dict[str, object]
    wb_props: Dict[str, object]
    #: raw BrtCellMeta index -> True when that metadata block marks a dynamic array
    dynamic_cm: Dict[int, bool] = field(default_factory=dict)
    metadata_summary: Dict[str, object] = field(default_factory=dict)
    record_counts: Dict[int, int] = field(default_factory=dict)

    def formula_context(self) -> FormulaContext:
        return FormulaContext(
            sheet_names=[s.name for s in self.sheets],
            names=[(n.name, n.scope, n.is_future_function) for n in self.names],
            xti=list(self.xti),
            sups=list(self.sups),
        )


def read_relationships(rels_path: str) -> Dict[str, Tuple[str, str, str]]:
    """Parse an OPC ``.rels`` file -> {Id: (Type, Target, TargetMode)}."""
    out: Dict[str, Tuple[str, str, str]] = {}
    if not os.path.exists(rels_path):
        return out
    # The file is untrusted: ElementTree does not resolve external entities.
    root = ElementTree.parse(rels_path).getroot()
    for rel in root.iter(_REL_NS + "Relationship"):
        out[rel.get("Id", "")] = (rel.get("Type", ""), rel.get("Target", ""), rel.get("TargetMode", "Internal"))
    return out


def _part_path(base_part: str, target: str) -> str:
    """Resolve a relationship target relative to the part that owns it."""
    if target.startswith("/"):
        return target.lstrip("/")
    return os.path.normpath(os.path.join(os.path.dirname(base_part), target)).replace(os.sep, "/")


# --------------------------------------------------------------------------
# BrtName
# --------------------------------------------------------------------------
def _parse_name(index: int, buf: bytes) -> DefinedName:
    """BrtName ([MS-XLSB] 2.4.711).

    flags (u32): bit0 fHidden, bit1 fFunc, bit2 fOB, bit3 fProc, bit4 fCalcExp,
    bit5 fBuiltin, bits6-14 fgrp, bit15 fPublished, bit16 fWorkbookParam,
    bit17 fFutureFunction.  Then chKey (u8), itab (u32, 0xFFFFFFFF = workbook
    scope), name, NameParsedFormula (cce, rgce, cb, rgcb), comment and, when
    fProc is set, four more nullable strings.  The record length is checked.
    """
    flags = read_u32(buf, 0)
    itab = read_u32(buf, 5)
    name, pos = read_wide_string(buf, 9)
    cce = read_u32(buf, pos)
    pos += 4
    rgce = bytes(buf[pos : pos + cce])
    pos += cce
    cb = read_u32(buf, pos)
    pos += 4
    rgcb = bytes(buf[pos : pos + cb])
    pos += cb
    comment, pos = read_nullable_wide_string(buf, pos)
    if flags & 0x08:  # fProc: unusedstring1, description, helpTopic, unusedstring2
        for _ in range(4):
            _, pos = read_nullable_wide_string(buf, pos)
    if pos != len(buf):
        raise biff12.Biff12Error(f"BrtName #{index}: {len(buf) - pos} unparsed bytes")
    is_builtin = bool(flags & 0x20)
    return DefinedName(
        index=index,
        name=("_xlnm." + name) if is_builtin else name,
        scope=None if itab == 0xFFFFFFFF else itab,
        flags=flags,
        hidden=bool(flags & 0x01),
        is_func=bool(flags & 0x02),
        is_builtin=is_builtin,
        is_future_function=bool(flags & 0x20000) and bool(flags & 0x02),
        comment=comment,
        rgce=rgce,
        rgcb=rgcb,
    )


# --------------------------------------------------------------------------
# externalLinkN.bin
# --------------------------------------------------------------------------
def _parse_external_link(path: str) -> Tuple[List[str], List[str]]:
    """Return (sheet names, defined names) of an external book part."""
    with open(path, "rb") as fh:
        data = fh.read()
    sheet_names: List[str] = []
    names: List[str] = []
    for rid, off, length in iter_records(data):
        if rid == _BRT_SUP_TABS:
            count = read_u32(data, off)
            pos = off + 4
            for _ in range(count):
                text, pos = read_wide_string(data, pos)
                sheet_names.append(text)
        elif rid == _BRT_SUP_NAME_START:
            text, _ = read_wide_string(data, off)
            names.append(text)
    return sheet_names, names


# --------------------------------------------------------------------------
# metadata.bin
# --------------------------------------------------------------------------
def parse_metadata(path: str) -> Tuple[Dict[int, bool], Dict[str, object]]:
    """Decode metadata.bin far enough to tell which cell-metadata blocks mean
    "dynamic array".

    Layout (the binary twin of xl/metadata.xml):

    * BrtMdtinfo (335) per metadata type; the name is the trailing string.
      Dynamic arrays use the type ``XLDAPR``.
    * BrtBeginEsfmd (339) names a future-metadata list; each BrtBeginFmd (52)
      inside it is one entry; for XLDAPR the entry holds a
      BrtEndDynamicArrayPr (4097) record whose flag bit 0 is fDynamic and
      bit 1 fCollapsed.
    * BrtBeginEsmdb (337) starts a block list (second field 1 = cell
      metadata, 0 = value metadata); each BrtMdb (51) is one block: a count
      then (type index 1-based, value index 0-based) pairs.

    A cell's ``BrtCellMeta`` stores the block index.  Returns
    ``({cm_raw_index: is_dynamic}, summary)`` with both the zero-based and the
    one-based reading noted in the summary; see README for which one the file
    was found to use.
    """
    summary: Dict[str, object] = {"present": os.path.exists(path)}
    if not os.path.exists(path):
        return {}, summary
    with open(path, "rb") as fh:
        data = fh.read()
    types: List[str] = []
    future: Dict[str, List[Dict[str, int]]] = {}
    cell_blocks: List[List[Tuple[int, int]]] = []
    value_blocks: List[List[Tuple[int, int]]] = []
    cur_future: Optional[str] = None
    cur_blocks: Optional[List[List[Tuple[int, int]]]] = None
    for rid, off, length in iter_records(data):
        if rid == _BRT_MDTINFO:
            text, _ = read_wide_string(data, off + 8)
            types.append(text)
        elif rid == _BRT_BEGIN_ESFMD:
            cur_future, _ = read_wide_string(data, off + 4)
            future[cur_future] = []
        elif rid == _BRT_BEGIN_FMD and cur_future is not None:
            future[cur_future].append({})
        elif rid == _BRT_DYNAMIC_ARRAY_PR and cur_future is not None and future[cur_future]:
            flags = struct.unpack_from("<H", data, off)[0]
            future[cur_future][-1].update(fDynamic=flags & 1, fCollapsed=(flags >> 1) & 1)
        elif rid == _BRT_BEGIN_ESMDB:
            is_cell = read_u32(data, off + 4)
            cur_blocks = cell_blocks if is_cell else value_blocks
        elif rid == _BRT_MDB and cur_blocks is not None:
            count = read_u32(data, off)
            pairs = [struct.unpack_from("<II", data, off + 4 + 8 * i) for i in range(count)]
            cur_blocks.append([(int(a), int(b)) for a, b in pairs])
    block_dynamic: List[bool] = []
    for block in cell_blocks:
        dyn = False
        for type_index, value_index in block:
            tname = types[type_index - 1] if 1 <= type_index <= len(types) else None
            if tname == "XLDAPR":
                entries = future.get("XLDAPR", [])
                if value_index < len(entries) and entries[value_index].get("fDynamic"):
                    dyn = True
        block_dynamic.append(dyn)
    summary.update(
        metadata_types=types,
        future_metadata=future,
        cell_metadata_blocks=cell_blocks,
        value_metadata_blocks=value_blocks,
        cell_block_is_dynamic=block_dynamic,
    )
    # BrtCellMeta.icmb is one-based in this producer's files (the same number
    # as the cm="…" attribute of SpreadsheetML): block k is referenced as k+1.
    return {i + 1: flag for i, flag in enumerate(block_dynamic)}, summary


# --------------------------------------------------------------------------
# workbook.bin
# --------------------------------------------------------------------------
def load_workbook(root: str) -> Workbook:
    """Parse ``xl/workbook.bin`` and the parts it depends on.

    ``root`` is the directory the .xlsb zip was extracted into.
    """
    wb_part = "xl/workbook.bin"
    with open(os.path.join(root, wb_part), "rb") as fh:
        data = fh.read()
    rels = read_relationships(os.path.join(root, "xl/_rels/workbook.bin.rels"))

    sheets: List[SheetInfo] = []
    names: List[DefinedName] = []
    xti: List[Tuple[int, int, int]] = []
    sups: List[SupLink] = []
    calc_props: Dict[str, object] = {}
    wb_props: Dict[str, object] = {}
    counts: Dict[int, int] = {}
    in_externals = False
    ext_counter = 0

    for rid, off, length in iter_records(data):
        counts[rid] = counts.get(rid, 0) + 1
        if rid == _BRT_BUNDLE_SH:
            state, tab_id = struct.unpack_from("<II", data, off)
            rel_id, pos = read_nullable_wide_string(data, off + 8)
            name, pos = read_wide_string(data, pos)
            if pos != off + length:
                raise biff12.Biff12Error("BrtBundleSh: unparsed bytes")
            target = rels.get(rel_id or "", ("", "", ""))[1]
            sheets.append(
                SheetInfo(
                    index=len(sheets) + 1,
                    name=name,
                    state=_SHEET_STATES.get(state, f"unknown({state})"),
                    tab_id=tab_id,
                    rel_id=rel_id or "",
                    part=_part_path(wb_part, target) if target else "",
                )
            )
        elif rid == _BRT_NAME:
            names.append(_parse_name(len(names) + 1, data[off : off + length]))
        elif rid == _BRT_BEGIN_EXTERNALS:
            in_externals = True
        elif rid == _BRT_END_EXTERNALS:
            in_externals = False
        elif in_externals and rid == _BRT_SUP_SELF:
            sups.append(SupLink(kind="self"))
        elif in_externals and rid == _BRT_SUP_SAME:
            sups.append(SupLink(kind="same"))
        elif in_externals and rid == _BRT_SUP_BOOK_SRC:
            rel_id, _ = read_nullable_wide_string(data, off)
            ext_counter += 1
            link = SupLink(kind="book", ext_index=ext_counter)
            rel = rels.get(rel_id or "")
            if rel:
                part = _part_path(wb_part, rel[1])
                link.sheet_names, link.names = _parse_external_link(os.path.join(root, part))
                part_rels = read_relationships(
                    os.path.join(root, os.path.dirname(part), "_rels", os.path.basename(part) + ".rels")
                )
                targets = sorted({t for (_, t, _) in part_rels.values()})
                link.target = "; ".join(targets) if targets else part
            sups.append(link)
        elif in_externals and rid == _BRT_EXTERN_SHEET:
            count = read_u32(data, off)
            if 4 + 12 * count != length:
                raise biff12.Biff12Error("BrtExternSheet: length does not match cXti")
            for i in range(count):
                xti.append(struct.unpack_from("<Iii", data, off + 4 + 12 * i))
        elif in_externals and rid not in (35, 36, 37, 38):
            # Any other supporting-link kind (DDE, OLE, add-in XLL, ...) still
            # occupies a slot that BrtExternSheet indexes.
            ext_counter += 1
            sups.append(SupLink(kind=f"record{rid}", ext_index=ext_counter))
        elif rid == _BRT_CALC_PROP:
            recalc_id, calc_mode, calc_count = struct.unpack_from("<III", data, off)
            delta = struct.unpack_from("<d", data, off + 12)[0]
            threads = struct.unpack_from("<i", data, off + 20)[0]
            flags = struct.unpack_from("<H", data, off + 24)[0]
            calc_props = {
                "recalcID": recalc_id,
                "calcMode": {0: "manual", 1: "auto", 2: "autoNoTable"}.get(calc_mode, calc_mode),
                "iterateCount": calc_count,
                "iterateDelta": delta,
                "threadCount": threads,
                "flags_raw": flags,
                "fullCalcOnLoad": bool(flags & 0x01),
                "refModeA1": bool(flags & 0x02),
                "iterate": bool(flags & 0x04),
                "fullPrecision": bool(flags & 0x08),
                "someUncalced": bool(flags & 0x10),
                "calcOnSave": bool(flags & 0x20),
                "concurrentCalc": bool(flags & 0x40),
                "concurrentManualCount": bool(flags & 0x80),
                "forceFullCalc": bool(flags & 0x100),
            }
        elif rid == _BRT_WB_PROP:
            flags = read_u32(data, off)
            wb_props = {
                "flags_raw": flags,
                "date1904": bool(flags & 0x01),
                "defaultThemeVersion": read_u32(data, off + 4),
            }

    workbook = Workbook(
        sheets=sheets,
        names=names,
        xti=xti,
        sups=sups,
        calc_props=calc_props,
        wb_props=wb_props,
        record_counts=counts,
    )
    workbook.dynamic_cm, workbook.metadata_summary = parse_metadata(os.path.join(root, "xl/metadata.bin"))

    # Names can refer to each other, so decode only after all are known.
    ctx = workbook.formula_context()
    for nm in names:
        if not nm.rgce:
            nm.formula = None
            continue
        try:
            notes: List[str] = []
            nm.formula = decode_formula(nm.rgce, nm.rgcb, ctx, 0, 0, nm.scope, MODE_NAME, notes)
            nm.notes = notes
        except FormulaError as exc:
            nm.error = str(exc)
    return workbook


# --------------------------------------------------------------------------
# sharedStrings.bin
# --------------------------------------------------------------------------
def load_shared_strings(root: str) -> Tuple[List[str], List[int]]:
    """Read xl/sharedStrings.bin.

    Returns ``(strings, flags)`` where ``flags[i]`` has bit 0 set when item
    ``i`` carries rich-text runs and bit 1 set when it carries phonetic
    (furigana) data.  Only the plain text of each BrtSSTItem (RichStr,
    [MS-XLSB] 2.5.127) is kept.
    """
    path = os.path.join(root, "xl/sharedStrings.bin")
    strings: List[str] = []
    flags: List[int] = []
    if not os.path.exists(path):
        return strings, flags
    with open(path, "rb") as fh:
        data = fh.read()
    unpack_u32 = struct.Struct("<I").unpack_from
    for rid, off, length in iter_records(data):
        if rid != _BRT_SST_ITEM:
            continue
        cch = unpack_u32(data, off + 1)[0]
        end = off + 5 + 2 * cch
        if end > off + length:
            raise biff12.Biff12Error(f"BrtSSTItem #{len(strings)}: text runs past the record")
        strings.append(data[off + 5 : end].decode("utf-16-le", "surrogatepass"))
        flags.append(data[off] & 0x03)
    return strings, flags


_INVALID_XML = re.compile("[\ud800-\udfff]")


def sqlite_safe(text: str) -> str:
    """SQLite text must be valid UTF-8: replace lone surrogates with U+FFFD."""
    if _INVALID_XML.search(text):
        return _INVALID_XML.sub("�", text)
    return text
