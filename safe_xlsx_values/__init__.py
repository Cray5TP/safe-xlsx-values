"""Read cached cell values from an untrusted .xlsx. No formulas evaluated, no macros, bounded size."""
from __future__ import annotations

import io
import re
import zipfile
import zlib
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import PurePosixPath

import openpyxl

__all__ = ["Limits", "Rejected", "read_values"]


class Rejected(ValueError):
    """The file was refused. `reason` is a short stable code, str(exc) is the human message."""

    def __init__(self, reason: str, message: str):
        super().__init__(message)
        self.reason = reason


@dataclass(frozen=True)
class Limits:
    max_bytes: int = 5 * 1024 * 1024          # size of the .xlsx file itself
    max_unzipped: int = 50 * 1024 * 1024      # sum of declared uncompressed member sizes
    max_members: int = 2000
    max_xml_member: int = 16 * 1024 * 1024    # largest single XML part (a sheet or the shared strings)
    max_cells: int = 250_000                  # <c> elements over all sheets (5000 rows x 50 columns)
    max_strings: int = 300_000                # entries in the shared-strings table
    max_rows: int = 5000                      # data rows below the header
    max_cols: int = 40
    max_cell: int = 200                       # characters kept per cell


def _check(data: bytes, lim: Limits) -> None:
    if len(data) > lim.max_bytes:
        raise Rejected("too_big", f"file is larger than {lim.max_bytes} bytes")
    if data[:4] != b"PK\x03\x04":
        raise Rejected("not_xlsx", "not a zip/.xlsx file")
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise Rejected("bad_zip", "broken zip container") from None
    with z:
        infos = z.infolist()
        if len(infos) > lim.max_members:
            raise Rejected("too_many_members", f"more than {lim.max_members} zip members")
        if sum(i.file_size for i in infos) > lim.max_unzipped:
            raise Rejected("zip_bomb", f"declared uncompressed size is over {lim.max_unzipped} bytes")
        names = {i.filename.lower() for i in infos}
        if "xl/workbook.xml" not in names:
            raise Rejected("not_xlsx", "no xl/workbook.xml, not a workbook")
        if "xl/vbaproject.bin" in names:
            raise Rejected("macros", "macro-enabled workbooks are refused; re-save as plain .xlsx")
        cells = 0
        for i in infos:
            n = i.filename.replace("\\", "/")
            if n.startswith("/") or ".." in PurePosixPath(n).parts or re.match(r"^[a-zA-Z]:", n):
                raise Rejected("bad_path", f"unsafe member path: {i.filename!r}")
            if not n.lower().endswith((".xml", ".rels")):
                continue
            if i.file_size > lim.max_xml_member:
                raise Rejected("xml_too_big", f"{i.filename!r} is over {lim.max_xml_member} bytes uncompressed")
            try:
                body = z.read(i)
            except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError):   # bad CRC, truncated or odd compression
                raise Rejected("bad_zip", f"cannot decompress {i.filename!r}") from None
            # entity tricks need a DOCTYPE, which must come before the root element; Office never writes one
            if re.search(rb"<!(DOCTYPE|ENTITY)", body[:4096], re.I):
                raise Rejected("xml_entities", f"DOCTYPE/ENTITY in {i.filename!r}")
            # openpyxl materializes a whole row and the whole string table, so count before it does
            if n.lower().startswith("xl/worksheets/"):
                cells += sum(1 for _ in re.finditer(rb"<(?:\w+:)?c[\s>/]", body))   # finditer: no list of matches
                if cells > lim.max_cells:
                    raise Rejected("too_many_cells", f"more than {lim.max_cells} cells")
            elif n.lower() == "xl/sharedstrings.xml" and sum(1 for _ in re.finditer(rb"<(?:\w+:)?si[\s>/]", body)) > lim.max_strings:
                raise Rejected("too_many_strings", f"more than {lim.max_strings} shared strings")


def _cell(v, max_cell: int) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime) and v.time() == time():   # Excel date cells arrive as midnight datetimes
        v = v.date()
    if isinstance(v, (datetime, date, time)):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()[:max_cell]


def _key(s: str) -> str:
    return re.sub(r"\s+", "", s).lower()


def read_values(source, prefer: tuple[str, ...] = (), limits: Limits = Limits()) -> tuple[list[str], list[list[str]]]:
    """Return (header, rows) of one sheet as strings. `source` is bytes or a path.

    The first sheet is used unless one of the names in `prefer` exists (case and spaces ignored).
    Raises Rejected for anything unsafe or unreadable.
    """
    if not isinstance(source, (bytes, bytearray)):
        with open(source, "rb") as f:
            source = f.read(limits.max_bytes + 1)   # never read more than the cap
    data = bytes(source)
    _check(data, limits)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True, keep_links=False)
        try:
            names = {_key(n): n for n in wb.sheetnames}
            ws = wb[next((names[k] for p in prefer if (k := _key(p)) in names), wb.sheetnames[0])]
            ws.reset_dimensions()   # else a sheet without <dimension> is scanned to the end before the first row
            head, rows = None, []
            for row in ws.iter_rows(values_only=True, max_col=limits.max_cols):
                cells = [_cell(v, limits.max_cell) for v in row]
                while cells and not cells[-1]:       # read_only pads empty cells up to max_col
                    cells.pop()
                if head is None:
                    if any(cells):
                        head = cells
                    continue
                rows.append(cells)
                if len(rows) > limits.max_rows:
                    raise Rejected("too_many_rows", f"more than {limits.max_rows} data rows")
            if head is None:
                raise Rejected("empty", "the sheet has no header row")
            return head, rows
        finally:
            wb.close()
    except (MemoryError, Rejected):
        raise
    except Exception:   # broken XML or any openpyxl error: one clean refusal
        raise Rejected("unreadable", "could not read the workbook (broken XML or unsupported file)") from None
