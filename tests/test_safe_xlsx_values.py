import io
import json
import os
import subprocess
import sys
import zipfile
from datetime import date

import openpyxl
import pytest

from safe_xlsx_values import Limits, Rejected, read_values

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path.insert(0, os.path.join(ROOT, "analysis"))
import corpus  # noqa: E402


def book(rows, title="Sheet1", extra=None) -> bytes:
    wb = openpyxl.Workbook()
    wb.active.title = title
    for r in rows:
        wb.active.append(r)
    for name, rr in (extra or {}).items():
        ws = wb.create_sheet(name)
        for r in rr:
            ws.append(r)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def zipped(members: dict) -> bytes:
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in members.items():
            z.writestr(k, v)
    return b.getvalue()


def reason(data, **limits):
    with pytest.raises(Rejected) as e:
        read_values(data, limits=Limits(**limits))
    return e.value.reason


def test_clean_values_and_types():
    head, rows = read_values(book([[], ["a", "b", "c", "d"], ["x" * 300, date(2026, 1, 2), 12.0, 1.5]]))
    assert head == ["a", "b", "c", "d"]
    assert rows == [["x" * 200, "2026-01-02", "12", "1.5"]]


def test_prefers_named_sheet():
    data = book([["q"]], title="Queries", extra={"Pages": [["p"], [1]]})
    assert read_values(data, prefer=("pages",))[0] == ["p"]
    assert read_values(data)[0] == ["q"]


def test_path_and_bytes_agree(tmp_path):
    data = book([["h"], [1]])
    f = tmp_path / "a.xlsx"
    f.write_bytes(data)
    assert read_values(f) == read_values(data) == (["h"], [["1"]])


def test_formulas_are_not_evaluated():
    # a script-written file has formulas and no cached values: we return blanks, never a computed result
    data = corpus.rewrite(corpus.clean_book(3), lambda m: m.update(
        {"xl/worksheets/sheet1.xml": m["xl/worksheets/sheet1.xml"].replace(b"<v>0</v>", b"<f>1+1</f>", 1)}))
    assert read_values(data)[1][0][1] == ""


@pytest.mark.parametrize("data,why", [
    (b"a,b\n1,2\n", "not_xlsx"),
    (b"", "not_xlsx"),
    (b"PK\x03\x04" + b"junk" * 50, "bad_zip"),
    (zipped({"other": "x"}), "not_xlsx"),
    (zipped({"xl/workbook.xml": "x", "xl/vbaProject.bin": "x"}), "macros"),
    (zipped({"xl/workbook.xml": "x", "xl/VBAProject.BIN": "x"}), "macros"),
    (zipped({"xl/workbook.xml": "x", "../../evil.txt": "x"}), "bad_path"),
    (zipped({"xl/workbook.xml": "x", "/abs.txt": "x"}), "bad_path"),
    (zipped({"xl/workbook.xml": "x", "C:\\evil.txt": "x"}), "bad_path"),
    (zipped({"xl/workbook.xml": "x", **{f"f{i}": "x" for i in range(2001)}}), "too_many_members"),
    (zipped({"xl/workbook.xml": "x", "big": b"\0" * (51 * 2**20)}), "zip_bomb"),
    (zipped({"xl/workbook.xml": "x", "xl/worksheets/sheet1.xml": b"\0" * (17 * 2**20)}), "xml_too_big"),
    (zipped({"xl/workbook.xml": '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "b">]><x/>'}), "xml_entities"),
])
def test_rejections(data, why):
    assert reason(data) == why


def test_oversize_file_and_rows():
    assert reason(b"PK\x03\x04" + b"0" * (5 * 2**20)) == "too_big"
    assert reason(book([["h"]] + [[1]] * 21), max_rows=20) == "too_many_rows"
    assert read_values(book([["h"]] + [[1]] * 20), limits=Limits(max_rows=20))[1] == [["1"]] * 20


def test_cell_and_string_caps():
    assert reason(book([["h", "i"]] + [[1, 2]] * 10), max_cells=20) == "too_many_cells"
    assert read_values(book([["h", "i"]] + [[1, 2]] * 8), limits=Limits(max_cells=20))[0] == ["h", "i"]
    many = corpus.shared_strings_book(corpus.clean_book(3), b"<si><t>x</t></si>" * 10)
    assert reason(many, max_strings=5) == "too_many_strings"
    assert read_values(many, limits=Limits(max_strings=10))[1] == [["x", "1"]]


def test_corrupt_member_is_a_rejection_not_a_crash():
    data = bytearray(zipped({"xl/workbook.xml": "x" * 5000, "xl/worksheets/sheet1.xml": "y" * 5000}))
    data[data.index(b"xl/worksheets/sheet1.xml") + 40] ^= 0xFF   # flip a byte inside the deflate stream
    assert reason(bytes(data)) == "bad_zip"


def test_empty_sheet_is_rejected():
    assert reason(book([[], []])) == "empty"


def test_truncated_real_workbook():
    data = book([["h"], [1]])
    assert reason(data[: len(data) // 2]) == "bad_zip"


def test_error_message_is_english():
    with pytest.raises(Rejected, match="macro-enabled"):
        read_values(zipped({"xl/workbook.xml": "x", "xl/vbaProject.bin": "x"}))


def test_cli(tmp_path):
    good, bad = tmp_path / "g.xlsx", tmp_path / "b.xlsx"
    good.write_bytes(book([["h"], [1]]))
    bad.write_bytes(b"nope")
    run = lambda *a: subprocess.run([sys.executable, "-m", "safe_xlsx_values", *a], capture_output=True, text=True, cwd=ROOT)  # noqa: E731
    r = run(str(good))
    assert r.returncode == 0 and json.loads(r.stdout) == {"header": ["h"], "rows": [["1"]]}
    assert run(str(good), "--format", "csv").stdout.splitlines() == ["h", "1"]
    r = run(str(bad))
    assert r.returncode == 1 and "REJECTED (not_xlsx)" in r.stderr
    assert run(str(tmp_path / "missing.xlsx")).returncode == 2
