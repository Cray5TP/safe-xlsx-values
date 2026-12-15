"""Builds the hostile + clean .xlsx corpus into a directory. Sizes are capped so the PC stays safe.

Usage: python analysis/corpus.py OUT_DIR   (prints name,kind one per line)
"""
import io
import os
import sys
import zipfile

import openpyxl

MB = 1024 * 1024


def clean_book(rows=100) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["title", "views", "date"])
    for i in range(rows):
        ws.append([f"post {i}", i * 3, "2026-01-02"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def rewrite(data: bytes, mutate) -> bytes:
    """Open a clean book, let `mutate(members: dict)` change it, zip it again."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        m = {i.filename: z.read(i) for i in z.infolist()}
    mutate(m)
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in m.items():
            z.writestr(k, v)
    return b.getvalue()


def sheet_xml(rows_xml: bytes) -> bytes:
    return (b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b"<sheetData>" + rows_xml + b"</sheetData></worksheet>")


def big_sheet(book: bytes, body_iter_mb: int, tall: bool) -> bytes:
    """Replace sheet1 with ~body_iter_mb MB of valid cells (compresses ~1000:1). tall = many rows, else one wide row."""
    unit = b'<row><c t="n"><v>1</v></c><c t="n"><v>2</v></c></row>' if tall else b'<c t="n"><v>1</v></c>'
    n = body_iter_mb * MB // len(unit)
    head = b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
    tail = b"</sheetData></worksheet>"

    def mut(m):
        m["xl/worksheets/sheet1.xml"] = head + (b"" if tall else b"<row>") + unit * n + (b"" if tall else b"</row>") + tail
    return rewrite(book, mut)


def shared_strings_book(book: bytes, entries: bytes) -> bytes:
    """A book whose sheet really uses sharedStrings.xml (made of `entries`, raw <si> elements)."""
    sst = b'<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + entries + b"</sst>"
    sheet = sheet_xml(b'<row><c t="s"><v>0</v></c><c t="s"><v>0</v></c></row><row><c t="s"><v>0</v></c><c t="n"><v>1</v></c></row>')

    def mut(m):
        m.update({"xl/sharedStrings.xml": sst, "xl/worksheets/sheet1.xml": sheet})
        m["xl/_rels/workbook.xml.rels"] = m["xl/_rels/workbook.xml.rels"].replace(
            b"</Relationships>", b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
        m["[Content_Types].xml"] = m["[Content_Types].xml"].replace(
            b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    return rewrite(book, mut)


ACCEPT = {"external_link_unc.xlsx", "formula_only_cells.xlsx"}   # hostile-looking but harmless when only values are read


def build(out: str) -> list[tuple[str, str]]:
    os.makedirs(out, exist_ok=True)
    clean = clean_book()
    cases: dict[str, tuple[str, bytes]] = {}
    cases["clean_100_rows.xlsx"] = ("clean", clean)
    cases["clean_5000_rows.xlsx"] = ("clean", clean_book(5000))
    wide = b"<row>" + b'<c t="n"><v>123456.789</v></c>' * 50 + b"</row>"   # exactly at the default caps: 5000 rows x 50 cells
    cases["clean_at_caps_5000x50.xlsx"] = ("clean", rewrite(clean, lambda m: m.update({"xl/worksheets/sheet1.xml": sheet_xml(wide * 5000)})))

    cases["zip_bomb_60mb_sheet.xlsx"] = ("hostile", big_sheet(clean, 60, tall=True))
    cases["bomb_45mb_tall.xlsx"] = ("hostile", big_sheet(clean, 45, tall=True))
    cases["bomb_45mb_wide_row.xlsx"] = ("hostile", big_sheet(clean, 45, tall=False))
    cases["bomb_15mb_tall.xlsx"] = ("hostile", big_sheet(clean, 15, tall=True))
    cases["bomb_15mb_wide_row.xlsx"] = ("hostile", big_sheet(clean, 15, tall=False))
    cases["oversize_file_6mb.xlsx"] = ("hostile", rewrite(clean, lambda m: m.update({"xl/media/x.bin": os.urandom(6 * MB)})))
    cases["many_members_3000.xlsx"] = ("hostile", rewrite(clean, lambda m: m.update({f"xl/x/{i}.txt": b"x" for i in range(3000)})))
    cases["too_many_rows_20000.xlsx"] = ("hostile", clean_book(20000))
    cases["macro_vbaProject.xlsm"] = ("hostile", rewrite(clean, lambda m: m.update({"xl/vbaProject.bin": b"\xd0\xcf\x11\xe0" + b"\0" * 64})))

    def strings(mb, many):   # one huge string, or millions of tiny ones
        return shared_strings_book(clean, b"<si><t>x</t></si>" * (mb * MB // 16) if many else b"<si><t>" + b"A" * (mb * MB) + b"</t></si>")
    for mb in (40, 15):
        cases[f"shared_strings_one_{mb}mb.xlsx"] = ("hostile", strings(mb, False))
        cases[f"shared_strings_{mb}mb_tiny_entries.xlsx"] = ("hostile", strings(mb, True))

    ext = (b'<?xml version="1.0"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           b'<externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></externalLink>')
    rels = (b'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
            b'Target="file:///\\\\attacker.invalid\\share\\x.xlsx" TargetMode="External"/></Relationships>')
    cases["external_link_unc.xlsx"] = ("hostile", rewrite(clean, lambda m: m.update({
        "xl/externalLinks/externalLink1.xml": ext, "xl/externalLinks/_rels/externalLink1.xml.rels": rels})))

    def formula_only(m):  # formulas with no cached <v>, like a file written by a script and never opened in Excel
        s = m["xl/worksheets/sheet1.xml"].decode()
        m["xl/worksheets/sheet1.xml"] = s.replace('<c r="B2" t="n"><v>0</v></c>', '<c r="B2"><f>1+1</f></c>').encode()
    cases["formula_only_cells.xlsx"] = ("hostile", rewrite(clean, formula_only))

    laughs = b'<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY a "aaaaaaaaaa">' + b"".join(
        b'<!ENTITY %c "&%c;&%c;&%c;&%c;&%c;&%c;&%c;&%c;&%c;&%c;">' % ((ord("b") + i,) + (ord("a") + i,) * 10) for i in range(8)) + b"]>"
    cases["xml_billion_laughs_sheet.xlsx"] = ("hostile", rewrite(clean, lambda m: m.update({
        "xl/worksheets/sheet1.xml": laughs + b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c t="inlineStr"><is><t>&i;</t></is></c></row></sheetData></worksheet>'})))
    cases["xml_external_entity_file.xlsx"] = ("hostile", rewrite(clean, lambda m: m.update({
        "xl/worksheets/sheet1.xml": b'<?xml version="1.0"?><!DOCTYPE x [<!ENTITY e SYSTEM "file:///C:/Windows/win.ini">]>'
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c t="inlineStr"><is><t>&e;</t></is></c></row></sheetData></worksheet>'})))

    for tag, bad in (("dotdot", "../../evil.txt"), ("absolute", "/abs/evil.txt"), ("drive", "C:\\evil.txt")):
        cases[f"path_traversal_{tag}.xlsx"] = ("hostile", rewrite(clean, lambda m, b=bad: m.update({b: b"x"})))
    cases["malformed_truncated.xlsx"] = ("hostile", clean[: len(clean) // 2])
    cases["malformed_pk_garbage.xlsx"] = ("hostile", b"PK\x03\x04" + os.urandom(2000))
    cases["empty_file.xlsx"] = ("hostile", b"")
    cases["csv_renamed.xlsx"] = ("hostile", b"a,b\n1,2\n")
    cases["zip_not_a_workbook.xlsx"] = ("hostile", rewrite(clean, lambda m: m.pop("xl/workbook.xml")))

    for name, (_, data) in cases.items():
        with open(os.path.join(out, name), "wb") as f:
            f.write(data)
    return [(n, "clean" if k == "clean" else ("harmless" if n in ACCEPT else "hostile")) for n, (k, _) in cases.items()]


if __name__ == "__main__":
    for n, k in build(sys.argv[1]):
        print(n, k)
