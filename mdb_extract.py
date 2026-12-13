#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""Inspect a Jet 1.x/2.0, Jet 3 (2 KB-page), or Jet 4 (4 KB-page) Microsoft Access .mdb file and export to CSV or SQLite."""

import argparse
import csv
import datetime
import re
import sqlite3
import struct
from collections import Counter
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

PAGE_TYPES = {
    0x00: "DB_DEF (Header)",
    0x01: "DATA",
    0x02: "TDEF (Table Def)",
    0x03: "IDX_INTERMEDIATE",
    0x04: "IDX_LEAF",
    0x05: "USAGE_BITMAP",
}

JET12_PAGE_TYPES = {
    0x00: "FREE",
    0x01: "USAGE_BITMAP (Header)",
    0x02: "IDX_INTERMEDIATE",
    0x03: "IDX_ROOT",
    0x04: "IDX_LEAF",
    0x05: "TDEF (Table Def)",
    0x06: "DATA",
    0x07: "EXT_USAGE_BITMAP",
    0x08: "IDX_OVERFLOW",
}

MSYS_OBJ_TYPES = {
    1: "Local Table",
    2: "Database",
    3: "Container",
    4: "ODBC Linked Table",
    5: "Query",
    6: "Linked Table",
    8: "Relationship",
    -32768: "Form",
    -32766: "Macro",
    -32764: "Report",
    -32761: "Module",
    -32760: "Table Datasheet",
}

COL_TYPES = {
    0x01: "BOOL",
    0x02: "BYTE",
    0x03: "INT16",
    0x04: "INT32",
    0x05: "MONEY",
    0x06: "FLOAT32",
    0x07: "DOUBLE",
    0x08: "DATETIME",
    0x09: "BINARY",
    0x0A: "TEXT",
    0x0B: "OLE",
    0x0C: "MEMO",
}

SQLITE_TYPES = {
    0x01: "INTEGER",
    0x02: "INTEGER",
    0x03: "INTEGER",
    0x04: "INTEGER",
    0x05: "REAL",
    0x06: "REAL",
    0x07: "REAL",
    0x08: "TEXT",
    0x09: "BLOB",
    0x0A: "TEXT",
    0x0B: "BLOB",
    0x0C: "TEXT",
}

OLE_EPOCH = datetime.datetime(1899, 12, 30)
INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1F]')


@dataclass(frozen=True)
class JetFormat:
    version: int
    name: str
    is_jet4: bool
    page_size: int
    row_count_offset: int
    row_table_offset: int
    row_offset_mask: int
    fixed_start: int
    is_jet12: bool = False
    data_page_type: int = 0x01
    tdef_page_type: int = 0x02
    msys_objects_tdef: int = 2


JET10 = JetFormat(
    version=7,
    name="Jet 1.0 / Access 1.0 (2 KB pages)",
    is_jet4=False,
    page_size=0x800,
    row_count_offset=0x08,
    row_table_offset=0x14,
    row_offset_mask=0x07FF,
    fixed_start=4,
    is_jet12=True,
    data_page_type=0x06,
    tdef_page_type=0x05,
    msys_objects_tdef=3,
)

JET11 = replace(JET10, version=8, name="Jet 1.1 / Access 1.1 (2 KB pages)")
JET20 = replace(JET10, version=9, name="Jet 2.0 / Access 2.0 (2 KB pages)")

JET3 = JetFormat(
    version=0,
    name="Jet 3 (2 KB pages)",
    is_jet4=False,
    page_size=0x800,
    row_count_offset=0x08,
    row_table_offset=0x0A,
    row_offset_mask=0x0FFF,
    fixed_start=1,
)

JET4 = JetFormat(
    version=1,
    name="Jet 4 (4 KB pages)",
    is_jet4=True,
    page_size=0x1000,
    row_count_offset=0x0C,
    row_table_offset=0x0E,
    row_offset_mask=0x1FFF,
    fixed_start=2,
)


def page_type_map(fmt: JetFormat) -> dict[int, str]:
    return JET12_PAGE_TYPES if fmt.is_jet12 else PAGE_TYPES


def detect_jet_format(data: bytes) -> JetFormat:
    """Auto-detect Jet 1.x/2.0 (2 KB), Jet 3 (2 KB), or Jet 4/ACE (4 KB)."""
    if len(data) < 0x18:
        raise ValueError("File is too small to contain a Jet header.")
    if len(data) >= 0x410 and data[0] == 0x01 and data[0x406:0x40A] == b"Rich":
        ver12 = struct.unpack_from("<I", data, 0x40A)[0]
        if ver12 == 7:
            return JET10
        if ver12 == 8:
            return JET11
        if ver12 == 9:
            return JET20
        return replace(JET10, version=ver12, name=f"Jet 1.x/2.0 v{ver12} (2 KB pages)")
    ver = struct.unpack_from("<I", data, 0x14)[0]
    if ver == 0:
        return JET3
    if ver == 1:
        return JET4
    if ver >= 2:
        return JetFormat(
            version=ver,
            name=f"Jet/ACE v{ver} (4 KB pages)",
            is_jet4=True,
            page_size=0x1000,
            row_count_offset=0x0C,
            row_table_offset=0x0E,
            row_offset_mask=0x1FFF,
            fixed_start=2,
        )
    return JET3


def resolve_jet_format(
    data: bytes,
    force_jet12: bool = False,
    force_jet3: bool = False,
    page_size: int | None = None,
) -> JetFormat:
    """Resolve the active JetFormat, applying any CLI overrides."""
    if force_jet12:
        fmt = replace(JET10, name="Jet 1.x/2.0 (forced)")
    elif force_jet3:
        fmt = replace(JET3, name="Jet 3 (forced)")
    else:
        fmt = detect_jet_format(data)

    if page_size is not None:
        if page_size < 0x100 or page_size > 0x4000:
            raise ValueError(f"Unsupported --page-size {page_size} (expected between 256 and 16384).")
        mask = min(0x3FFF, (1 << (page_size - 1).bit_length()) - 1)
        fmt = replace(
            fmt,
            page_size=page_size,
            row_offset_mask=mask,
            name=f"{fmt.name} [page_size=0x{page_size:X}]",
        )

    return fmt


@dataclass
class ColumnDef:
    name: str
    col_type: int
    col_id: int
    var_col_num: int
    col_num: int
    flags: int
    fixed_offset: int
    col_size: int

    @property
    def is_fixed(self) -> bool:
        return bool(self.flags & 0x01)

    @property
    def type_name(self) -> str:
        return COL_TYPES.get(self.col_type, f"0x{self.col_type:02X}")

    @property
    def sqlite_type(self) -> str:
        return SQLITE_TYPES.get(self.col_type, "BLOB")


def hexdump(data: bytes, base_offset: int = 0, width: int = 16) -> str:
    lines = []
    for i in range(0, len(data), width):
        chunk = data[i : i + width]
        hex_part = " ".join(f"{b:02X}" for b in chunk)
        ascii_part = "".join(chr(b) if 32 <= b < 127 else "." for b in chunk)
        lines.append(f"  {base_offset + i:04X}: {hex_part:<{width * 3 - 1}}  |{ascii_part}|")
    return "\n".join(lines)


def dump_page(data: bytes, page_num: int, fmt: JetFormat) -> None:
    """Hex-dump a single page by page number."""
    num_pages = len(data) // fmt.page_size
    if page_num < 0 or page_num >= num_pages:
        raise SystemExit(f"Error: Page {page_num} out of range (0..{num_pages - 1}).")

    offset = page_num * fmt.page_size
    page = data[offset : offset + fmt.page_size]
    b0, b1 = page[0], page[1]
    label = page_type_map(fmt).get(b0, f"UNKNOWN (0x{b0:02X})")

    print(
        f"\n=== Page {page_num} (file offset 0x{offset:06X}, "
        f"size=0x{fmt.page_size:X}, type=0x{b0:02X} 0x{b1:02X} [{label}]) ==="
    )
    print(hexdump(page, base_offset=0))


def diff_pages(
    path_a: Path,
    data_a: bytes,
    path_b: Path,
    data_b: bytes,
    page_num: int,
    fmt: JetFormat,
    width: int = 16,
) -> None:
    """Compare the same page number across two .mdb files and highlight byte differences."""
    pages_a = len(data_a) // fmt.page_size
    pages_b = len(data_b) // fmt.page_size
    if page_num < 0 or page_num >= pages_a:
        raise SystemExit(f"Error: Page {page_num} out of range for {path_a} (0..{pages_a - 1}).")
    if page_num >= pages_b:
        raise SystemExit(f"Error: Page {page_num} out of range for {path_b} (0..{pages_b - 1}).")

    offset = page_num * fmt.page_size
    page_a = data_a[offset : offset + fmt.page_size]
    page_b = data_b[offset : offset + fmt.page_size]

    diff_indices = [i for i in range(fmt.page_size) if page_a[i] != page_b[i]]
    print(f"\n=== Diff Page {page_num} (file offset 0x{offset:06X}, size=0x{fmt.page_size:X}) ===")
    print(f"  A: {path_a}")
    print(f"  B: {path_b}")

    if not diff_indices:
        print("  Pages are identical (0 differing bytes).")
        return

    # Group contiguous differing offsets into ranges for a quick summary.
    ranges: list[tuple[int, int]] = []
    start = prev = diff_indices[0]
    for idx in diff_indices[1:]:
        if idx == prev + 1:
            prev = idx
        else:
            ranges.append((start, prev))
            start = prev = idx
    ranges.append((start, prev))

    range_str = ", ".join(
        f"0x{s:03X}" if s == e else f"0x{s:03X}..0x{e:03X} ({e - s + 1}B)" for s, e in ranges
    )
    print(f"  Differing bytes: {len(diff_indices)} / {fmt.page_size} | Ranges: {range_str}\n")

    for i in range(0, fmt.page_size, width):
        chunk_a = page_a[i : i + width]
        chunk_b = page_b[i : i + width]
        if chunk_a == chunk_b:
            continue

        hex_a = " ".join(f"{b:02X}" for b in chunk_a)
        hex_b = " ".join(f"{b:02X}" for b in chunk_b)
        asc_a = "".join(chr(b) if 32 <= b < 127 else "." for b in chunk_a)
        asc_b = "".join(chr(b) if 32 <= b < 127 else "." for b in chunk_b)
        hex_mark = " ".join("^^" if a != b else "  " for a, b in zip(chunk_a, chunk_b))
        asc_mark = "".join("^" if a != b else " " for a, b in zip(chunk_a, chunk_b))

        pad = width * 3 - 1
        print(f"  {i:04X} A: {hex_a:<{pad}}  |{asc_a}|")
        print(f"  {i:04X} B: {hex_b:<{pad}}  |{asc_b}|")
        print(f"  diff  : {hex_mark:<{pad}}  |{asc_mark}|")


def sanitize_filename(name: str) -> str:
    cleaned = INVALID_FILENAME_RE.sub("_", name).strip(" .")
    return cleaned or "unnamed_table"


def quote_ident(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def decode_jet_text(raw: bytes, fmt: JetFormat) -> str:
    """Decode Jet 3 cp1252 or Jet 4 UTF-16LE / compressed Unicode (0xFF 0xFE)."""
    if not raw:
        return ""
    if not fmt.is_jet4:
        return raw.decode("cp1252", errors="replace")

    if len(raw) >= 2 and raw[0] == 0xFF and raw[1] == 0xFE:
        out: list[str] = []
        compressed = True
        i = 2
        n = len(raw)
        while i < n:
            if raw[i] == 0x00:
                compressed = not compressed
                i += 1
                continue
            if compressed:
                out.append(chr(raw[i]))
                i += 1
            else:
                if i + 1 < n:
                    out.append(raw[i : i + 2].decode("utf-16-le", errors="replace"))
                    i += 2
                else:
                    break
        return "".join(out)

    return raw.decode("utf-16-le", errors="replace")


def read_tdef_blob(data: bytes, start_page: int, fmt: JetFormat) -> bytes:
    """Concatenate a TDEF page chain (skipping the 8-byte page header on continuation pages)."""
    num_pages = len(data) // fmt.page_size
    chunks: list[bytes] = []
    visited: set[int] = set()
    pg = start_page

    while pg != 0 and pg < num_pages and pg not in visited:
        visited.add(pg)
        page = data[pg * fmt.page_size : (pg + 1) * fmt.page_size]
        if page[0] != 0x02:
            break
        next_pg = struct.unpack_from("<I", page, 0x04)[0]
        chunks.append(page if pg == start_page else page[8:])
        pg = next_pg

    return b"".join(chunks)


def iter_jet12_table_pages(data: bytes, tdef_page: int, fmt: JetFormat) -> list[int]:
    """Walk the Jet 1.x/2.0 0x05 TDEF -> 0x06 DATA page linked list."""
    num_pages = len(data) // fmt.page_size
    if tdef_page <= 0 or tdef_page >= num_pages:
        return []
    tpage = data[tdef_page * fmt.page_size : (tdef_page + 1) * fmt.page_size]
    if tpage[0] != 0x05 or struct.unpack_from("<I", tpage, 0x04)[0] != tdef_page:
        return []

    pages: list[int] = []
    visited: set[int] = set()
    cur = struct.unpack_from("<I", tpage, 0x0C)[0]
    while cur != 0 and cur < num_pages and cur not in visited:
        visited.add(cur)
        dp = data[cur * fmt.page_size : (cur + 1) * fmt.page_size]
        if dp[0] != 0x06 or struct.unpack_from("<I", dp, 0x04)[0] != tdef_page:
            break
        pages.append(cur)
        cur = struct.unpack_from("<I", dp, 0x0C)[0]
    return pages


def parse_tdef_jet12(data: bytes, tdef_page: int, fmt: JetFormat) -> tuple[dict, list[ColumnDef]]:
    """Parse Jet 1.0/1.1/2.0 table schema from MSysColumns (table ID 4) and 0x05 TDEF page."""
    num_pages = len(data) // fmt.page_size
    if tdef_page <= 0 or tdef_page >= num_pages:
        raise ValueError(f"Page {tdef_page} out of range (0..{num_pages - 1}).")
    tpage = data[tdef_page * fmt.page_size : (tdef_page + 1) * fmt.page_size]
    if tpage[0] != 0x05:
        raise ValueError(
            f"Page {tdef_page} is not a valid Jet 1.x/2.0 TDEF (0x05) page (found 0x{tpage[0]:02X})."
        )

    raw_defs: list[tuple[tuple[int, int, int], ColumnDef]] = []
    seq = 0
    for p in iter_jet12_table_pages(data, 4, fmt):
        page = data[p * fmt.page_size : (p + 1) * fmt.page_size]
        for _idx, _start, _end, _raw, is_deleted, is_overflow, row in iter_data_rows(page, fmt):
            if is_deleted or is_overflow or row is None or len(row) < 13:
                continue
            if struct.unpack_from("<i", row, 4)[0] != tdef_page:
                continue

            rmeta, var_vals, err = parse_var_cols(row, fmt)
            if err or rmeta is None:
                continue

            w0, b2, b3 = struct.unpack_from("<HBB", row, 8)
            col_type = row[12]
            name = decode_jet_text(var_vals[0], fmt) if (var_vals and var_vals[0]) else f"col_{seq}"

            if w0 >= 0x07D5:
                is_fixed = True
                fixed_idx = b2
                fixed_offset = (w0 - 0x07D1) - fmt.fixed_start
                var_col_num = 0
                flags = 0x01
            else:
                is_fixed = False
                fixed_idx = 0
                fixed_offset = 0
                var_col_num = 0x07D0 - w0
                flags = 0x00

            # PresentationOrder is fixed column index 10 at row offset 19 (int16) in MSysColumns
            null_mask = rmeta["null_mask"]
            po_byte = len(null_mask) - 1 - (10 // 8)
            has_po = 0 <= po_byte < len(null_mask) and bool(null_mask[po_byte] & (1 << (10 % 8)))
            if has_po and len(row) >= 21:
                pres_order = struct.unpack_from("<h", row, 19)[0]
                sort_key = (0, pres_order, seq)
            else:
                sort_key = (1, 0, seq)

            col = ColumnDef(
                name=name,
                col_type=col_type,
                col_id=fixed_idx if is_fixed else var_col_num,
                var_col_num=var_col_num,
                col_num=seq,
                flags=flags,
                fixed_offset=fixed_offset,
                col_size=b3,
            )
            raw_defs.append((sort_key, col))
            seq += 1

    raw_defs.sort(key=lambda item: item[0])
    columns: list[ColumnDef] = []
    for display_idx, (_key, col) in enumerate(raw_defs):
        col.col_num = display_idx
        columns.append(col)

    num_rows = 0
    for p in iter_jet12_table_pages(data, tdef_page, fmt):
        page = data[p * fmt.page_size : (p + 1) * fmt.page_size]
        for _idx, _start, _end, _raw, is_deleted, is_overflow, row in iter_data_rows(page, fmt):
            if not is_deleted and not is_overflow and row is not None:
                num_rows += 1

    num_idxs = 0
    for p in iter_jet12_table_pages(data, 5, fmt):
        page = data[p * fmt.page_size : (p + 1) * fmt.page_size]
        for _idx, _start, _end, _raw, is_deleted, is_overflow, row in iter_data_rows(page, fmt):
            if not is_deleted and not is_overflow and row is not None and len(row) >= 8:
                if struct.unpack_from("<i", row, 4)[0] == tdef_page:
                    num_idxs += 1

    num_var_cols = sum(1 for c in columns if not c.is_fixed)
    meta = {
        "tdef_page": tdef_page,
        "tdef_len": fmt.page_size,
        "num_rows": num_rows,
        "autonum": 0,
        "table_type": tpage[0],
        "max_cols": len(columns),
        "num_var_cols": num_var_cols,
        "num_cols": len(columns),
        "num_idxs": num_idxs,
        "num_real_idxs": num_idxs,
    }
    return meta, columns


def parse_tdef(data: bytes, tdef_page: int, fmt: JetFormat) -> tuple[dict, list[ColumnDef]]:
    """Parse Jet 1.x/2.0, Jet 3, or Jet 4 TDEF header, column definitions, and column names."""
    if fmt.is_jet12:
        return parse_tdef_jet12(data, tdef_page, fmt)

    blob = read_tdef_blob(data, tdef_page, fmt)

    if fmt.is_jet4:
        if len(blob) < 0x3F:
            raise ValueError(f"Page {tdef_page} is not a valid Jet 4 TDEF page (too short: {len(blob)} bytes).")
        tdef_len = struct.unpack_from("<I", blob, 0x08)[0]
        num_rows, autonum = struct.unpack_from("<II", blob, 0x10)
        table_type = blob[0x28]
        max_cols, num_var_cols, num_cols = struct.unpack_from("<HHH", blob, 0x29)
        num_idxs, num_real_idxs = struct.unpack_from("<II", blob, 0x2F)
        pos = 0x3F + num_real_idxs * 12
        col_stride = 25
    else:
        if len(blob) < 0x2B:
            raise ValueError(f"Page {tdef_page} is not a valid Jet 3 TDEF page (too short: {len(blob)} bytes).")
        tdef_len, num_rows, autonum, table_type = struct.unpack_from("<IIIB", blob, 0x08)
        max_cols, num_var_cols, num_cols = struct.unpack_from("<HHH", blob, 0x15)
        num_idxs, num_real_idxs = struct.unpack_from("<II", blob, 0x1B)
        pos = 0x2B + num_real_idxs * 8
        col_stride = 18

    meta = {
        "tdef_page": tdef_page,
        "tdef_len": tdef_len,
        "num_rows": num_rows,
        "autonum": autonum,
        "table_type": table_type,
        "max_cols": max_cols,
        "num_var_cols": num_var_cols,
        "num_cols": num_cols,
        "num_idxs": num_idxs,
        "num_real_idxs": num_real_idxs,
    }

    raw_cols: list[tuple[int, int, int, int, int, int, int]] = []
    for _ in range(num_cols):
        if pos + col_stride > len(blob):
            raise ValueError(f"TDEF truncated while reading column definitions at offset 0x{pos:X}.")
        col_type = blob[pos]
        if fmt.is_jet4:
            col_id, var_col_num, col_num = struct.unpack_from("<HHH", blob, pos + 5)
            flags = blob[pos + 15]
            fixed_offset, col_size = struct.unpack_from("<HH", blob, pos + 21)
        else:
            col_id, var_col_num, col_num = struct.unpack_from("<HHH", blob, pos + 1)
            flags = blob[pos + 13]
            fixed_offset, col_size = struct.unpack_from("<HH", blob, pos + 14)
        raw_cols.append((col_type, col_id, var_col_num, col_num, flags, fixed_offset, col_size))
        pos += col_stride

    columns: list[ColumnDef] = []
    for col_type, col_id, var_col_num, col_num, flags, fixed_offset, col_size in raw_cols:
        if fmt.is_jet4:
            if pos + 2 > len(blob):
                name = f"col_{col_num}"
            else:
                name_len = struct.unpack_from("<H", blob, pos)[0]
                pos += 2
                name = blob[pos : pos + name_len].decode("utf-16-le", errors="replace")
                pos += name_len
        else:
            if pos >= len(blob):
                name = f"col_{col_num}"
            else:
                name_len = blob[pos]
                pos += 1
                name = blob[pos : pos + name_len].decode("cp1252", errors="replace")
                pos += name_len

        columns.append(
            ColumnDef(
                name=name,
                col_type=col_type,
                col_id=col_id,
                var_col_num=var_col_num,
                col_num=col_num,
                flags=flags,
                fixed_offset=fixed_offset,
                col_size=col_size,
            )
        )

    columns.sort(key=lambda c: c.col_num)
    return meta, columns


def parse_var_cols(row: bytes, fmt: JetFormat) -> tuple[dict | None, list[bytes | None], str | None]:
    """Parse the variable-length column table at the end of a Jet 1.x/2.0, Jet 3, or Jet 4 row."""
    row_len = len(row)
    min_row = 6 if fmt.is_jet12 else (5 if fmt.is_jet4 else 3)
    if row_len < min_row:
        return None, [], "Row too short to decode."

    if fmt.is_jet12:
        num_fixed = row[2]
        var_col_count = row[3]
        num_cols = num_fixed + var_col_count
        bitmask_sz = (num_fixed + 7) // 8
        num_jumps = (row_len - 1) // 256
        jump_start = row_len - bitmask_sz - num_jumps
        var_count_pos = jump_start - 1
        table_len = var_col_count + 1
        table_start = var_count_pos - table_len
        if var_count_pos < 4 or table_start < 4:
            return None, [], f"Trailer exceeds row bounds (nf={num_fixed}, nv={var_col_count}, len={row_len})."

        null_mask = row[row_len - bitmask_sz :]
        jumps = row[jump_start : row_len - bitmask_sz] if num_jumps > 0 else b""
        rev_offsets = [row[var_count_pos - 1 - i] for i in range(table_len)]

        # Jet 1.x/2.0 stores jump indices right-to-left (highest boundary first)
        jumps_fwd = list(reversed(jumps))
        adj_offsets = []
        j_idx = 0
        for i in range(var_col_count):
            while j_idx < num_jumps and i >= jumps_fwd[j_idx]:
                j_idx += 1
            adj_offsets.append(rev_offsets[i] + j_idx * 256)
        adj_offsets.append(table_start)
    elif fmt.is_jet4:
        num_cols = struct.unpack_from("<H", row, 0)[0]
        bitmask_sz = (num_cols + 7) // 8
        var_count_pos = row_len - bitmask_sz - 2
        if var_count_pos < 2:
            return None, [], f"Implausible num_cols={num_cols} for row_len={row_len}."

        null_mask = row[row_len - bitmask_sz :]
        var_col_count = struct.unpack_from("<H", row, var_count_pos)[0]
        table_len = var_col_count + 1
        table_start = var_count_pos - table_len * 2
        if table_start < 2:
            return None, [], f"Trailer exceeds row bounds (num_cols={num_cols}, var_cols={var_col_count})."

        rev_offsets = [struct.unpack_from("<H", row, var_count_pos - 2 * (i + 1))[0] for i in range(table_len)]
        adj_offsets = list(reversed(rev_offsets))
        jumps = b""
    else:
        num_cols = row[0]
        bitmask_sz = (num_cols + 7) // 8
        var_count_pos = row_len - bitmask_sz - 1
        if var_count_pos < 1:
            return None, [], f"Implausible num_cols={num_cols} for row_len={row_len}."

        null_mask = row[row_len - bitmask_sz :]
        var_col_count = row[var_count_pos]

        num_jumps = (row_len - 1) // 256
        jump_start = var_count_pos - num_jumps
        jumps = row[jump_start:var_count_pos] if num_jumps > 0 else b""

        table_len = var_col_count + 1
        table_start = jump_start - table_len
        if table_start < 1:
            return None, [], f"Trailer exceeds row bounds (num_cols={num_cols}, var_cols={var_col_count})."

        rev_offsets = [row[jump_start - 1 - i] for i in range(table_len)]
        raw_offsets = list(reversed(rev_offsets))

        adj_offsets = []
        jump_idx = 0
        for i, off in enumerate(raw_offsets):
            while jump_idx < num_jumps and i >= jumps[jump_idx]:
                jump_idx += 1
            adj_offsets.append(off + jump_idx * 256)

    values: list[bytes | None] = []
    slices: list[tuple[int, int]] = []
    for i in range(var_col_count):
        start = adj_offsets[i]
        end = adj_offsets[i + 1]
        slices.append((start, end))
        if start > end or end > table_start:
            values.append(None)
        else:
            values.append(row[start:end])

    meta = {
        "num_cols": num_cols,
        "var_cols": var_col_count,
        "null_mask": null_mask,
        "jumps": jumps,
        "table_start": table_start,
        "slices": slices,
    }
    return meta, values, None


def read_page_row(data: bytes, page_num: int, row_num: int, fmt: JetFormat) -> bytes | None:
    """Fetch a single raw row by (page_num, row_num) from a DATA/LVAL page."""
    num_pages = len(data) // fmt.page_size
    if page_num <= 0 or page_num >= num_pages:
        return None

    page = data[page_num * fmt.page_size : (page_num + 1) * fmt.page_size]
    if page[0] != fmt.data_page_type:
        return None

    num_rows = struct.unpack_from("<H", page, fmt.row_count_offset)[0]
    table_end = fmt.row_table_offset + num_rows * 2
    if row_num >= num_rows or table_end > fmt.page_size:
        return None

    raw_offsets = struct.unpack_from(f"<{num_rows}H", page, fmt.row_table_offset)
    if fmt.is_jet12:
        raw_off = raw_offsets[row_num]
        if (raw_off & 0x1000) == 0:
            return None
        row_start = raw_off & fmt.row_offset_mask
        if row_start < table_end or row_start + 2 > fmt.page_size:
            return None
        rlen = struct.unpack_from("<H", page, row_start)[0]
        row_end = row_start + rlen
        if rlen < 2 or row_end > fmt.page_size:
            return None
        return page[row_start:row_end]

    row_start = raw_offsets[row_num] & fmt.row_offset_mask
    row_end = fmt.page_size if row_num == 0 else (raw_offsets[row_num - 1] & fmt.row_offset_mask)

    if row_start >= row_end or row_start < table_end:
        return None
    return page[row_start:row_end]


def resolve_lval(data: bytes, raw: bytes, fmt: JetFormat) -> bytes | None:
    """Resolve a Jet 1.x/2.0 or Jet 3/4 LVAL (Memo/OLE) descriptor."""
    if fmt.is_jet12:
        if len(raw) < 4:
            return None
        if raw[3] & 0x80:
            return raw[4:]
        if len(raw) < 8:
            return None
        expected_len = struct.unpack_from("<I", raw, 0)[0] & 0x3FFFFFFF
        cur_row = raw[4]
        cur_page = int.from_bytes(raw[5:8], "little")
        parts: list[bytes] = []
        visited: set[tuple[int, int]] = set()

        while cur_page != 0 and (cur_page, cur_row) not in visited:
            visited.add((cur_page, cur_row))
            chunk = read_page_row(data, cur_page, cur_row, fmt)
            if chunk is None or len(chunk) < 10:
                break
            next_row = chunk[2]
            next_page = int.from_bytes(chunk[3:6], "little")
            parts.append(chunk[10:])
            cur_page, cur_row = next_page, next_row

        if not parts:
            return None
        combined = b"".join(parts)
        return combined[:expected_len] if expected_len else combined

    if len(raw) < 12:
        return None

    expected_len = int.from_bytes(raw[0:3], "little")
    lval_type = raw[3] & 0xC0

    if lval_type == 0x80:
        return raw[12 : 12 + expected_len] if expected_len else raw[12:]

    row_num = raw[4]
    page_num = int.from_bytes(raw[5:8], "little")

    if lval_type == 0x40:
        chunk = read_page_row(data, page_num, row_num, fmt)
        if chunk is None:
            return None
        return chunk[:expected_len] if expected_len else chunk

    if lval_type == 0x00:
        parts: list[bytes] = []
        visited: set[tuple[int, int]] = set()
        cur_page, cur_row = page_num, row_num

        while cur_page != 0 and (cur_page, cur_row) not in visited:
            visited.add((cur_page, cur_row))
            chunk = read_page_row(data, cur_page, cur_row, fmt)
            if chunk is None or len(chunk) < 4:
                break
            next_row = chunk[0]
            next_page = int.from_bytes(chunk[1:4], "little")
            parts.append(chunk[4:])
            cur_page, cur_row = next_page, next_row

        if not parts:
            return None
        combined = b"".join(parts)
        return combined[:expected_len] if expected_len else combined

    return None


def iter_data_rows(page: bytes, fmt: JetFormat):
    """Yield (row_idx, row_start, prev_end, raw_off, is_deleted, is_overflow, row_bytes) for a DATA page."""
    num_rows = struct.unpack_from("<H", page, fmt.row_count_offset)[0]
    table_end = fmt.row_table_offset + num_rows * 2
    if num_rows == 0 or table_end > fmt.page_size:
        return

    raw_offsets = struct.unpack_from(f"<{num_rows}H", page, fmt.row_table_offset)

    if fmt.is_jet12:
        for idx, raw_off in enumerate(raw_offsets):
            flags = raw_off & 0xF800
            is_live = bool(raw_off & 0x1000)
            is_overflow = flags == 0x2000
            is_deleted = not is_live and not is_overflow
            row_start = raw_off & fmt.row_offset_mask

            if not is_live or row_start < table_end or row_start + 2 > fmt.page_size:
                yield idx, row_start, row_start, raw_off, is_deleted, is_overflow, None
                continue

            rlen = struct.unpack_from("<H", page, row_start)[0]
            row_end = row_start + rlen
            if rlen < 4 or row_end > fmt.page_size:
                yield idx, row_start, row_end, raw_off, is_deleted, is_overflow, None
                continue

            yield idx, row_start, row_end, raw_off, False, False, page[row_start:row_end]
        return

    prev_end = fmt.page_size

    for idx, raw_off in enumerate(raw_offsets):
        is_overflow = bool(raw_off & 0x8000)
        is_deleted = bool(raw_off & 0x4000)
        row_start = raw_off & fmt.row_offset_mask

        if row_start >= prev_end or row_start < table_end:
            yield idx, row_start, prev_end, raw_off, is_deleted, is_overflow, None
            continue

        row_bytes = page[row_start:prev_end]
        yield idx, row_start, prev_end, raw_off, is_deleted, is_overflow, row_bytes
        prev_end = row_start


def decode_field_native(col: ColumnDef, raw: bytes, data: bytes, fmt: JetFormat) -> Any:
    """Decode raw bytes for a single Jet column into a native Python type."""
    t = col.col_type
    try:
        if t == 0x02 and len(raw) >= 1:
            return int(raw[0])
        if t == 0x03 and len(raw) >= 2:
            return struct.unpack_from("<h", raw, 0)[0]
        if t == 0x04 and len(raw) >= 4:
            return struct.unpack_from("<i", raw, 0)[0]
        if t == 0x05 and len(raw) >= 8:
            return round(struct.unpack_from("<q", raw, 0)[0] / 10000.0, 4)
        if t == 0x06 and len(raw) >= 4:
            return struct.unpack_from("<f", raw, 0)[0]
        if t == 0x07 and len(raw) >= 8:
            return struct.unpack_from("<d", raw, 0)[0]
        if t == 0x08 and len(raw) >= 8:
            days = struct.unpack_from("<d", raw, 0)[0]
            if days == 0.0:
                return None
            return (OLE_EPOCH + datetime.timedelta(days=days)).isoformat(sep=" ")
        if t == 0x09:
            return raw
        if t == 0x0A:
            return decode_jet_text(raw, fmt)
        if t == 0x0C:
            resolved = resolve_lval(data, raw, fmt)
            if resolved is not None:
                return decode_jet_text(resolved, fmt)
            return f"<UNRESOLVED_LVAL:{raw.hex().upper()}>"
        if t == 0x0B:
            resolved = resolve_lval(data, raw, fmt)
            return resolved if resolved is not None else raw
    except Exception:
        pass
    return raw


def iter_decoded_table_rows(
    data: bytes,
    data_pages: list[int],
    tdef_page: int,
    columns: list[ColumnDef],
    fmt: JetFormat,
):
    """Yield decoded rows as lists of native Python values."""
    if fmt.is_jet12:
        pages_to_scan = iter_jet12_table_pages(data, tdef_page, fmt)
    else:
        pages_to_scan = [
            p for p in data_pages if struct.unpack_from("<I", data, p * fmt.page_size + 0x04)[0] == tdef_page
        ]

    for p in pages_to_scan:
        offset = p * fmt.page_size
        page = data[offset : offset + fmt.page_size]

        for _idx, _start, _end, _raw, is_deleted, is_overflow, row in iter_data_rows(page, fmt):
            if is_deleted or is_overflow or row is None:
                continue

            rmeta, var_vals, err = parse_var_cols(row, fmt)
            if err or rmeta is None:
                continue

            null_mask = rmeta["null_mask"]
            out_row: list[Any] = []

            for c in columns:
                if fmt.is_jet12:
                    if c.is_fixed:
                        byte_idx = len(null_mask) - 1 - (c.col_id // 8)
                        bit_idx = c.col_id % 8
                        bit_set = bool(null_mask[byte_idx] & (1 << bit_idx)) if 0 <= byte_idx < len(null_mask) else False
                        if c.col_type == 0x01:
                            out_row.append(bit_set)
                            continue
                        if not bit_set:
                            out_row.append(None)
                            continue
                        start = fmt.fixed_start + c.fixed_offset
                        end = start + c.col_size
                        raw = row[start:end] if end <= len(row) else b""
                        out_row.append(decode_field_native(c, raw, data, fmt))
                    else:
                        val = var_vals[c.var_col_num] if c.var_col_num < len(var_vals) else None
                        out_row.append(None if not val else decode_field_native(c, val, data, fmt))
                    continue

                byte_idx = c.col_num // 8
                bit_idx = c.col_num % 8
                bit_set = bool(null_mask[byte_idx] & (1 << bit_idx)) if byte_idx < len(null_mask) else False

                if c.col_type == 0x01:
                    out_row.append(bit_set)
                    continue

                if not bit_set:
                    out_row.append(None)
                    continue

                if c.is_fixed:
                    start = fmt.fixed_start + c.fixed_offset
                    end = start + c.col_size
                    raw = row[start:end] if end <= len(row) else b""
                    out_row.append(decode_field_native(c, raw, data, fmt))
                else:
                    val = var_vals[c.var_col_num] if c.var_col_num < len(var_vals) else None
                    out_row.append(None if not val else decode_field_native(c, val, data, fmt))

            yield out_row


def format_csv_cell(col: ColumnDef, value: Any) -> str:
    if value is None:
        return ""
    if col.col_type == 0x01:
        return "True" if value else "False"
    if col.col_type == 0x05 and isinstance(value, float):
        return f"{value:.4f}"
    if isinstance(value, bytes):
        return value.hex().upper()
    return str(value)


def print_schema(meta: dict, columns: list[ColumnDef]) -> None:
    print(
        f"\n=== TDEF Page {meta['tdef_page']} Schema "
        f"(rows={meta['num_rows']}, cols={meta['num_cols']}, var_cols={meta['num_var_cols']}, "
        f"real_idxs={meta['num_real_idxs']}) ==="
    )
    print(f"  {'#':>3}  {'Name':<28}  {'Type':<10}  {'Kind':<5}  {'FixOff':>6}  {'VarIdx':>6}  {'Size':>4}  Flags")
    print("  " + "-" * 80)
    for c in columns:
        kind = "FIXED" if c.is_fixed else "VAR"
        print(
            f"  {c.col_num:3d}  {c.name:<28}  {c.type_name:<10}  {kind:<5}  "
            f"0x{c.fixed_offset:04X}  {c.var_col_num:6d}  {c.col_size:4d}  0x{c.flags:02X}"
        )


def export_table_csv(
    data: bytes,
    data_pages: list[int],
    tdef_page: int,
    out_path: Path,
    fmt: JetFormat,
    verbose: bool = True,
) -> int:
    meta, columns = parse_tdef(data, tdef_page, fmt)
    if verbose:
        print_schema(meta, columns)

    exported = 0
    with out_path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow([c.name for c in columns])
        for row in iter_decoded_table_rows(data, data_pages, tdef_page, columns, fmt):
            writer.writerow([format_csv_cell(c, v) for c, v in zip(columns, row)])
            exported += 1

    if verbose:
        print(f"\nExported {exported} rows from TDEF page {tdef_page} -> {out_path}")
    return exported


def get_msys_entries(data: bytes, data_pages: list[int], fmt: JetFormat) -> list[tuple[int, int, int, str, int]]:
    """Return list of (obj_id, parent_id, obj_type, name, src_page) from MSysObjects."""
    entries: list[tuple[int, int, int, str, int]] = []
    min_len = fmt.fixed_start + 10

    if fmt.is_jet12:
        pages_to_scan = iter_jet12_table_pages(data, fmt.msys_objects_tdef, fmt)
    else:
        pages_to_scan = [
            p
            for p in data_pages
            if struct.unpack_from("<I", data, p * fmt.page_size + 0x04)[0] == fmt.msys_objects_tdef
        ]

    for p in pages_to_scan:
        offset = p * fmt.page_size
        page = data[offset : offset + fmt.page_size]

        for _idx, _start, _end, _raw, is_deleted, is_overflow, row in iter_data_rows(page, fmt):
            if is_deleted or is_overflow or row is None or len(row) < min_len:
                continue

            obj_id, parent_id, obj_type = struct.unpack_from("<iih", row, fmt.fixed_start)
            _meta, values, err = parse_var_cols(row, fmt)
            name = decode_jet_text(values[0], fmt) if (not err and values and values[0]) else "<unparsed>"
            entries.append((obj_id, parent_id, obj_type, name, p))

    entries.sort(key=lambda e: (e[2], e[0]))
    return entries


def get_local_tables(
    data: bytes,
    data_pages: list[int],
    fmt: JetFormat,
    include_system: bool = False,
) -> list[tuple[int, str]]:
    tables = []
    for obj_id, _parent_id, obj_type, name, _src_pg in get_msys_entries(data, data_pages, fmt):
        if obj_type != 1:
            continue
        if not include_system and name.startswith(("MSys", "~TMP")):
            continue
        tables.append((obj_id, name))
    return tables


def dump_msys_catalog(data: bytes, data_pages: list[int], fmt: JetFormat, tables_only: bool = False) -> None:
    entries = get_msys_entries(data, data_pages, fmt)
    if tables_only:
        entries = [e for e in entries if e[2] in (1, 4, 6)]

    heading = "MSysObjects Tables" if tables_only else "MSysObjects Catalog"
    print(f"\n=== {heading} ({len(entries)} entries) ===")
    print(f"  {'Id / TDEF':>10}  {'ParentId':>10}  {'Type':>6}  {'Kind':<18}  {'Name':<32}  SrcPg")
    print("  " + "-" * 90)
    for obj_id, parent_id, obj_type, name, src_pg in entries:
        kind = MSYS_OBJ_TYPES.get(obj_type, f"Type({obj_type})")
        id_col = f"{obj_id} (TDEF)" if obj_type == 1 else str(obj_id)
        print(f"  {id_col:>10}  {parent_id:>10}  {obj_type:>6}  {kind:<18}  {name:<32}  {src_pg}")


def export_all_tables(
    data: bytes,
    data_pages: list[int],
    out_dir: Path,
    fmt: JetFormat,
    include_system: bool = False,
) -> None:
    """Batch-export every local table from MSysObjects to CSV files in out_dir."""
    out_dir.mkdir(parents=True, exist_ok=True)
    local_tables = get_local_tables(data, data_pages, fmt, include_system=include_system)

    print(f"\n=== Batch CSV Export ({len(local_tables)} tables -> {out_dir}) ===")
    exported_tables = 0
    total_rows = 0

    for tdef_page, name in local_tables:
        out_path = out_dir / f"{sanitize_filename(name)}.csv"
        try:
            rows = export_table_csv(data, data_pages, tdef_page, out_path, fmt, verbose=False)
            print(f"  [OK]   TDEF {tdef_page:>4}  {name:<32} -> {out_path.name} ({rows} rows)")
            exported_tables += 1
            total_rows += rows
        except Exception as exc:
            print(f"  [FAIL] TDEF {tdef_page:>4}  {name:<32} -> {exc}")

    print(f"\nDone: {exported_tables}/{len(local_tables)} tables exported ({total_rows} total rows).")


def export_all_sqlite(
    data: bytes,
    data_pages: list[int],
    out_path: Path,
    fmt: JetFormat,
    include_system: bool = False,
) -> None:
    """Export all local tables from MSysObjects into a single SQLite database."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    local_tables = get_local_tables(data, data_pages, fmt, include_system=include_system)

    print(f"\n=== SQLite Export ({len(local_tables)} tables -> {out_path}) ===")
    exported_tables = 0
    total_rows = 0

    conn = sqlite3.connect(out_path)
    try:
        cur = conn.cursor()
        for tdef_page, name in local_tables:
            try:
                _meta, columns = parse_tdef(data, tdef_page, fmt)
                if not columns:
                    raise ValueError("Table has 0 columns.")

                q_table = quote_ident(name)
                col_defs = ", ".join(f"{quote_ident(c.name)} {c.sqlite_type}" for c in columns)
                placeholders = ", ".join("?" for _ in columns)

                cur.execute(f"DROP TABLE IF EXISTS {q_table}")
                cur.execute(f"CREATE TABLE {q_table} ({col_defs})")

                batch = []
                row_count = 0
                for row in iter_decoded_table_rows(data, data_pages, tdef_page, columns, fmt):
                    sqlite_row = [int(v) if isinstance(v, bool) else v for v in row]
                    batch.append(sqlite_row)
                    row_count += 1
                    if len(batch) >= 1000:
                        cur.executemany(f"INSERT INTO {q_table} VALUES ({placeholders})", batch)
                        batch.clear()

                if batch:
                    cur.executemany(f"INSERT INTO {q_table} VALUES ({placeholders})", batch)

                conn.commit()
                print(f"  [OK]   TDEF {tdef_page:>4}  {name:<32} ({len(columns)} cols, {row_count} rows)")
                exported_tables += 1
                total_rows += row_count
            except Exception as exc:
                conn.rollback()
                print(f"  [FAIL] TDEF {tdef_page:>4}  {name:<32} -> {exc}")
    finally:
        conn.close()

    print(f"\nDone: {exported_tables}/{len(local_tables)} tables written to {out_path} ({total_rows} total rows).")


def inspect_mdb(args: argparse.Namespace) -> None:
    data = args.file.read_bytes()
    size = len(data)
    fmt = resolve_jet_format(
        data,
        force_jet12=args.force_jet12,
        force_jet3=args.force_jet3,
        page_size=args.page_size,
    )
    num_pages, remainder = divmod(size, fmt.page_size)

    print(
        f"File: {args.file} ({size:,} bytes | {fmt.name} | "
        f"{num_pages} pages of 0x{fmt.page_size:X}, remainder={remainder})"
    )
    if size < fmt.page_size:
        print("File is smaller than a single page.")
        return

    if args.diff_page is not None or args.diff_with is not None:
        if args.diff_with is None:
            raise SystemExit("Error: --diff-page requires --diff-with <other.mdb>.")
        page_num = 0 if args.diff_page is None else args.diff_page
        data_b = args.diff_with.read_bytes()
        diff_pages(args.file, data, args.diff_with, data_b, page_num, fmt)
        return

    if args.dump_page is not None:
        dump_page(data, args.dump_page, fmt)
        return

    counts: Counter[int] = Counter()
    data_pages: list[int] = []

    for p in range(num_pages):
        b0 = data[p * fmt.page_size]
        counts[b0] += 1
        if b0 == fmt.data_page_type:
            data_pages.append(p)

    if args.export_sqlite:
        export_all_sqlite(data, data_pages, args.export_sqlite, fmt, include_system=args.include_system)
        return

    if args.export_all:
        export_all_tables(data, data_pages, args.export_all, fmt, include_system=args.include_system)
        return

    if args.export_csv:
        if args.tdef is None:
            raise SystemExit("Error: --export-csv requires --tdef <page_number>.")
        export_table_csv(data, data_pages, args.tdef, args.export_csv, fmt)
        return

    if args.schema:
        if args.tdef is None:
            raise SystemExit("Error: --schema requires --tdef <page_number>.")
        meta, columns = parse_tdef(data, args.tdef, fmt)
        print_schema(meta, columns)
        return

    if args.catalog or args.tables:
        dump_msys_catalog(data, data_pages, fmt, tables_only=args.tables)
        return

    page0 = data[: fmt.page_size]
    print("\n=== Page 0 Header ===")
    if fmt.is_jet12:
        print(f"  Page0 Type (0x00..0x03): {page0[0x00:0x04].hex(' ').upper()}")
        sig = page0[0x406:0x40A]
        ver12 = struct.unpack_from("<I", page0, 0x40A)[0]
        lcid, cp = struct.unpack_from("<HH", page0, 0x412)
        sys_pgs = struct.unpack_from("<6I", page0, 0x418)
        print(f"  Sig        (0x406..0x409): {sig!r}")
        print(f"  Ver        (0x40A..0x40D): {page0[0x40A:0x40E].hex(' ').upper()} (uint32 LE: {ver12} / 0x{ver12:02X})")
        print(f"  LCID / CP  (0x412..0x415): 0x{lcid:04X} / cp{cp}")
        print(f"  Sys TDEFs  (0x418..0x42F): {list(sys_pgs)}")
        print("\n  Jet 1.x/2.0 Header Block (0x400..0x430):")
        print(hexdump(page0[0x400:0x430], base_offset=0x400))
    else:
        print(f"  Magic (0x00..0x03):   {page0[0x00:0x04].hex(' ').upper()}")
        print(f"  Sig   (0x04..0x13):   {page0[0x04:0x14]!r}")
        ver = struct.unpack_from("<I", page0, 0x14)[0]
        print(f"  Ver   (0x14..0x17):   {page0[0x14:0x18].hex(' ').upper()} (uint32 LE: 0x{ver:08X})")
        print("\n  First 0xA0 bytes of Page 0:")
        print(hexdump(page0[:0xA0], base_offset=0))

    ptypes = page_type_map(fmt)
    print("\n=== Summary by Page Type ===")
    for ptype, count in sorted(counts.items()):
        print(f"  0x{ptype:02X} ({ptypes.get(ptype, f'UNKNOWN (0x{ptype:02X})')}): {count}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Inspect a Jet 1.x/2.0, Jet 3 (2 KB), or Jet 4 (4 KB) Microsoft Access .mdb file."
    )
    parser.add_argument("file", type=Path, help="Path to the .mdb file")
    parser.add_argument("--force-jet12", action="store_true", help="Force Jet 1.x/2.0 layout regardless of header bytes")
    parser.add_argument("--force-jet3", action="store_true", help="Force Jet 3 layout regardless of version bytes at 0x14")
    parser.add_argument(
        "--page-size",
        type=lambda s: int(s, 0),
        default=None,
        help="Override page size in bytes (decimal or hex, e.g., 2048 or 0x800)",
    )
    parser.add_argument("--dump-page", type=int, default=None, help="Hex-dump a single page by page number (e.g., --dump-page 2)")
    parser.add_argument("--diff-page", type=int, default=None, help="Compare a page number against --diff-with (defaults to 0 if omitted)")
    parser.add_argument("--diff-with", type=Path, default=None, help="Second .mdb file to compare against for --diff-page")
    parser.add_argument("--catalog", action="store_true", help="Print decoded MSysObjects catalog")
    parser.add_argument("--tables", action="store_true", help="Print tables and their TDEF page numbers")
    parser.add_argument("--tdef", type=int, default=None, help="Target TDEF page number (e.g., --tdef 14)")
    parser.add_argument("--schema", action="store_true", help="Parse and print column definitions for --tdef")
    parser.add_argument("--export-csv", type=Path, default=None, help="Export --tdef table rows to CSV")
    parser.add_argument("--export-all", type=Path, default=None, help="Export all local user tables to CSVs in a directory")
    parser.add_argument("--export-sqlite", type=Path, default=None, help="Export all local user tables into a single SQLite database")
    parser.add_argument("--include-system", action="store_true", help="Include MSys* system tables in batch exports")
    return parser.parse_args()


# ---------------------------------------------------------------------------------------------------------------------
# Library API (pip install .; import mdb_extract). Thin wrappers around the functions above; the CLI is unchanged.
__version__ = "0.1.0"


def _open(path, force_jet12: bool = False, force_jet3: bool = False, page_size: int | None = None):
    """(data, fmt, data_pages) for a database file"""
    data = Path(path).read_bytes()
    fmt = resolve_jet_format(data, force_jet12=force_jet12, force_jet3=force_jet3, page_size=page_size)
    data_pages = [p for p in range(len(data) // fmt.page_size) if data[p * fmt.page_size] == fmt.data_page_type]
    return data, fmt, data_pages


def detect_format(path) -> dict:
    """Jet / ACE format from the page-0 header only: {'name', 'version', 'page_size', 'is_jet12', 'is_jet4'}"""
    with open(path, "rb") as fh:
        head = fh.read(0x1000)
    fmt = detect_jet_format(head)
    return {"name": fmt.name, "version": fmt.version, "page_size": fmt.page_size,
            "is_jet12": bool(getattr(fmt, "is_jet12", False)), "is_jet4": bool(getattr(fmt, "is_jet4", False))}


def list_tables(path, include_system: bool = False) -> list[str]:
    """names of the local tables (MSysObjects type 1); system tables only with include_system"""
    data, fmt, pages = _open(path)
    return [name for _tdef, name in get_local_tables(data, pages, fmt, include_system=include_system)]


def iter_table(path, name: str):
    """(columns, row iterator) for one table; rows are lists of native Python values (streamed)"""
    data, fmt, pages = _open(path)
    tdef = {n: t for t, n in get_local_tables(data, pages, fmt, include_system=True)}.get(name)
    if tdef is None:
        raise KeyError(f"no table {name!r} in {path}")
    _meta, columns = parse_tdef(data, tdef, fmt)
    return [c.name for c in columns], iter_decoded_table_rows(data, pages, tdef, columns, fmt)


def read_table(path, name: str) -> tuple[list[str], list[list[Any]]]:
    """(columns, rows) for one table, all rows in memory"""
    cols, rows = iter_table(path, name)
    return cols, list(rows)


def export_all(path, out_dir, include_system: bool = False) -> None:
    """every local table to <out_dir>/<table>.csv (as --export-all)"""
    data, fmt, pages = _open(path)
    export_all_tables(data, pages, Path(out_dir), fmt, include_system=include_system)


def main() -> None:
    """command-line entry point (the mdb-extract script)"""
    inspect_mdb(parse_args())


if __name__ == "__main__":
    main()