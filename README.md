<p align="center"><img src="assets/hero.png" alt="Read the values of an untrusted .xlsx. 22 of 23 hostile files refused, measured." width="100%"></p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-191919?style=flat-square" alt="MIT"></a>
  <img src="https://img.shields.io/badge/python-3.9%2B-338ced?style=flat-square" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/dependencies-openpyxl-00a888?style=flat-square" alt="one dependency: openpyxl">
  <img src="https://img.shields.io/badge/tests-24_passing-00a888?style=flat-square" alt="24 tests passing">
  <img src="https://img.shields.io/badge/hostile_files_refused-22%2F23_measured-e76624?style=flat-square" alt="22 of 23 measured">
</p>

<h1 align="center">🛡️ 22 of 23 hostile .xlsx files refused.<br>A plain openpyxl load took up to 1.4 GB and 51 s on them.</h1>

<h3 align="center">Read only the cached cell values of an uploaded spreadsheet. No formulas evaluated, no macros, no zip bombs, no entity tricks.<br>One small function and a CLI on top of openpyxl. Measured on a generated corpus, each file in its own process with a memory guard.</h3>

<br>

<table align="center"><tr>
<td align="center" width="33%"><h2>🚫 22 / 23</h2><b>hostile files refused</b><br><sub>plain <code>load_workbook()</code> loaded 15 of them</sub></td>
<td align="center" width="33%"><h2>🧠 32 MB</h2><b>worst peak above idle</b><br><sub>plain loader: 1,414 MB on the same corpus</sub></td>
<td align="center" width="33%"><h2>⏱️ 0.8 s</h2><b>slowest verdict on a hostile file</b><br><sub>plain loader: 51 s on a 188 KB file</sub></td>
</tr></table>

<p align="center"><a href="#-install">🚀 Install</a> · <a href="#-results">📊 Results</a> · <a href="#%EF%B8%8F-how-it-works">⚙️ How it works</a> · <a href="#%EF%B8%8F-limits">⚠️ Limits</a> · <a href="README.ko.md">🇰🇷 한국어</a></p>

<p align="center"><img src="assets/results.png" alt="Per file: verdict, peak memory and time, safe-xlsx-values vs plain openpyxl" width="100%"></p>

## 🙋 New here?

If your website or app lets people upload an Excel file, you are opening a file from a stranger. Some files are booby-trapped: a tiny file that unpacks into gigabytes and freezes your server (a "zip bomb"), a hidden macro, or tricky text inside that fools the reader. The usual way to read Excel files in Python just opens them without asking questions. `safe-xlsx-values` puts a gatekeeper in front: it checks the file's size and contents first, refuses anything suspicious with a clear reason, and otherwise returns only the plain values from the cells as text. It is for developers who accept spreadsheets from users. The headline "22 of 23 hostile files refused" means that in a test with 23 deliberately nasty files, the gatekeeper turned away 22, and the normal approach would have opened 15 of them, using up to 1.4 GB of memory.

### 📖 Words used here

- **.xlsx / spreadsheet**: the Excel file type. Inside, it is a zip folder full of small text files (XML).
- **openpyxl**: a popular free Python library that reads and writes .xlsx files.
- **Zip / zip bomb**: a zip is a compressed folder. A zip bomb is a tiny file that expands into a huge amount of data to overload your computer.
- **XML part / member**: one of the small text files inside the zip folder.
- **Macro / `vbaProject.bin`**: a small program stored inside an Excel file that can run by itself. This tool refuses files that contain one.
- **Entity / DOCTYPE (`<!ENTITY`)**: a trick in XML text that can make a reader load huge amounts of data or read other files. The tool refuses any file that uses it.
- **Path trick (`..`, leading `/`, drive letter)**: file names inside the zip that try to write or point outside the intended folder.
- **Cached value**: the last result an Excel formula showed, saved in the file. The tool reads this and never runs the formula.
- **Shared strings**: the common list where Excel stores the text of cells.
- **External link / UNC path**: a link from the spreadsheet to another file or a network location. The tool notes it but never follows it.
- **Header row / data rows / cap (limit)**: the first row with column names, the rows below, and the maximum the tool will accept.
- **MiB / MB / KB**: units of size. MiB is about a million bytes.
- **Peak memory / idle**: the most memory used while working, and what an empty program already uses.
- **Process / worker / request thread**: a separate running program; a background helper; the part of your server that answers a visitor.
- **Reason code / `Rejected` / exception**: a short fixed label for why a file was refused, the error type you catch in Python, and a Python error in general.
- **CLI / exit code**: a program run by typing a command, and the small number it returns (0 ok, 1 refused, 2 file error).
- **CSV / JSON**: two plain text formats for tables and data.
- **CSV injection**: text starting with `=`, `+`, `-` or `@` can be run as a formula when opened in Excel, so you must escape it.
- **defusedxml**: a safer XML reader that openpyxl uses if it is installed.
- **Antivirus / sandbox**: virus scanning software; a locked-down box for running risky things. This tool is neither.
- **pip / pytest**: Python's installer and its automatic test runner.

## 🤔 Why

Anyone who lets users upload a spreadsheet ends up calling `openpyxl.load_workbook()` on a stranger's file. That call has no size policy: a 188 KB upload can declare 60 MB of XML and keep a process busy for 30 to 51 s and ~1 GB before it fails. And a file with a macro part or odd zip member names loads without a word. This package puts a small, explicit gate in front of openpyxl and returns plain strings.

| Refused (with a stable `reason` code) | Allowed |
|---|---|
| file over 5 MiB, not a zip, broken zip (`too_big`, `not_xlsx`, `bad_zip`) | cached values of one sheet, as strings |
| more than 2000 members, over 50 MiB declared, any XML part over 16 MiB (`too_many_members`, `zip_bomb`, `xml_too_big`) | external links: present in the file, never followed |
| more than 250k cells or 300k shared strings (`too_many_cells`, `too_many_strings`) | formula cells: their cached value, or `""` if there is none |
| `vbaProject.bin` (`macros`) | dates as ISO text, whole floats as ints, cells cut to 200 characters |
| member names with `..`, a leading `/` or a drive letter (`bad_path`) | up to 5000 data rows and 40 columns |
| `<!DOCTYPE` or `<!ENTITY` in any XML part (`xml_entities`) | |
| more than 5000 data rows, no header row, unreadable XML (`too_many_rows`, `empty`, `unreadable`) | |

## 🚀 Install

<p align="center"><img src="assets/terminal.gif" alt="pip install, then the CLI on a clean file, a macro file, a zip bomb, an entity file and a path-trick file" width="88%"></p>

```sh
git clone https://github.com/Cray5TP/safe-xlsx-values
cd safe-xlsx-values
pip install .        # Python 3.9+, pulls openpyxl
```

```python
from safe_xlsx_values import read_values, Limits, Rejected

try:
    header, rows = read_values("upload.xlsx", prefer=("Pages", "Sheet1"))   # bytes or a path
except Rejected as e:
    print(e.reason, e)           # e.g. macros, zip_bomb, xml_entities; str(e) is a readable message
```

`read_values(source, prefer=(), limits=Limits())` returns `(header, rows)`, both lists of strings. `prefer` picks the first matching sheet name (case and spaces ignored), else the first sheet. `Rejected` subclasses `ValueError`.

CLI (exit code 0 = ok, 1 = refused, 2 = file error):

```sh
safe-xlsx-values upload.xlsx                      # JSON {"header": [...], "rows": [...]}
safe-xlsx-values upload.xlsx --format csv --sheet Pages
safe-xlsx-values big.xlsx --max-rows 20000 --max-mb 10
```

| `Limits` field | Default |
|---|---|
| `max_bytes` / `max_unzipped` / `max_members` | 5 MiB / 50 MiB / 2000 |
| `max_xml_member` | 16 MiB (any single XML part) |
| `max_cells` / `max_strings` | 250,000 / 300,000 |
| `max_rows` / `max_cols` / `max_cell` | 5000 / 40 / 200 characters |

Tests: `pip install ".[test]" && pytest` (24 tests, about 10 s, offline).

## 📊 Results

<table align="center">
<tr>
<td align="center" width="50%"><img src="assets/fig-memory.png" alt="Peak memory, worst six hostile files"><br><sub><b>Fig. 1</b> Plain load: up to 1,414 MB. This package: 5 to 32 MB on the same files.</sub></td>
<td align="center" width="50%"><img src="assets/fig-time.png" alt="Wall time, slowest six hostile files"><br><sub><b>Fig. 2</b> The 60 MB bomb: 51 s to fail with the plain loader, 0.01 s here.</sub></td>
</tr>
<tr>
<td align="center" width="50%"><img src="assets/fig-verdict.png" alt="Outcome counts"><br><sub><b>Fig. 3</b> 22 refused, 1 accepted. Plain loader: 15 loaded, 8 exceptions.</sub></td>
<td align="center" width="50%"><img src="assets/fig-limits.png" alt="What it does not do"><br><sub><b>Fig. 4</b> The limits, listed next to the numbers.</sub></td>
</tr>
</table>

How measured: `python analysis/bench.py` builds 28 files with code (3 clean, 2 harmless-by-design, 23 hostile), then loads each one in a fresh Python process with `safe_xlsx_values.read_values` and with `openpyxl.load_workbook(path)` plus reading every row. A parent process polls the child's memory and kills it past 1,500 MB or 60 s (no run hit either). Peak memory is the child's peak working set minus an idle interpreter with openpyxl imported (41 MB). Clean files: median of 5 runs; hostile files: one run. Other jobs were running on the PC, and the same bomb took 30, 33, 38 and 51 s with the plain loader in four runs, so read the seconds as rough; the memory numbers moved by under 1%. Windows 11, Python 3.12.8, openpyxl 3.1.5, 2026-12-16. Raw numbers: [analysis/results.json](analysis/results.json).

The one hostile file that is accepted is a single 15 MB shared string (inside every cap): the values come back cut to 200 characters, 31 MB, 0.1 s. Two files that look hostile are accepted on purpose: an external link to a UNC path (never followed, values read normally) and formula cells without cached values (read as `""`). On clean files the cost is about the same as plain openpyxl (5000 rows x 3 columns: 0.32 s vs 0.28 s). A file exactly at the default caps (5000 rows x 50 cells) takes 2.4 s and 16 MB here.

**How to read the numbers.** Hostile files refused: higher is better, and the one accepted file is explained above (it is within every limit, and its values are just cut to 200 characters). Peak memory above idle: lower is better; a few tens of MB is safe for a server, while 1.4 GB can crash a small one. Time to a verdict: lower is better; refusing a bomb in well under a second saves you from being stuck for 30 to 51 seconds. The seconds vary from run to run on a busy PC, so read them as rough. On clean files the cost is about the same as plain openpyxl, so the safety does not slow normal uploads.

## ⚙️ How it works

1. `_check` looks at the zip without parsing any sheet: size, signature, member count, declared sizes, `workbook.xml` present, no `vbaProject.bin`, member names, then each XML part is decompressed once (at most 16 MiB) to look for `<!DOCTYPE`/`<!ENTITY` in the first 4 KB and to count `<c>` cells and shared strings with a regex.
2. Only then `openpyxl.load_workbook(read_only=True, data_only=True, keep_links=False)`. Reading stops at 5000 rows; `ws.reset_dimensions()` stops openpyxl from scanning a sheet without a `<dimension>` tag to the end first.
3. Any other exception from the parser becomes `Rejected("unreadable")`, so callers handle one exception type.

The cell and string counts exist because the size caps alone were not enough: in my first run a 15 MB wide row passed the size cap and cost 476 MB and 7 s. Counting `<c>` before parsing turned that into a refusal in 0.2 to 0.8 s (it varied between runs).

## ⚠️ Limits

- It still parses what it accepts. A file at the default caps (250k cells) took 2.4 s and 16 MB above idle; the heaviest accepted hostile file used 31 MB. Budget a few seconds per upload and run it in a worker, not on your request thread.
- Cached values only. A script-written file with formulas and no cached values yields empty strings.
- Text that starts with `=`, `+`, `-` or `@` comes back as text; escape it yourself before writing CSV or Excel.
- The entity check bans every DOCTYPE in every XML part. Excel never writes one; some other tool might.
- The caps are my defaults, not a standard. The corpus is hostile files I wrote from known patterns, not a sample of real attacks, and results are from one PC. In this environment defusedxml was installed, so plain openpyxl already refuses entity files; without it that row may differ.
- No antivirus, no content checks, no sandbox. Run it in a process with a memory limit if the files are truly untrusted.

## ⭐ If this helped

A star helps others find it. Issues with a file that should have been refused (or was refused wrongly) are the most useful feedback.

## 📄 License

[MIT](LICENSE) © Cray5TP. See [CREDITS.md](CREDITS.md).
