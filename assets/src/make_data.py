"""Builds data.js for the HTML figures from analysis/results.json and from real runs of the CLI.
Run from anywhere; uses examples/ (made by analysis/corpus.py)."""
import json, pathlib, subprocess, sys

ROOT = pathlib.Path(__file__).resolve().parents[2]
R = json.loads((ROOT / "analysis" / "results.json").read_text(encoding="utf-8"))
F = R["files"]
H = {k: v for k, v in F.items() if v["kind"] == "hostile"}


def cli(*args):
    p = subprocess.run([sys.executable, "-m", "safe_xlsx_values", *args], cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    return (p.stdout + p.stderr).rstrip()


count = lambda mode, st: sum(v[mode]["status"] == st for v in H.values())  # noqa: E731
S = {
    "total": len(F), "hostile": len(H),
    "safe_rejected": count("safe", "rejected"), "safe_accepted": count("safe", "accepted"),
    "naive_accepted": count("naive", "accepted"), "naive_error": count("naive", "error") + count("naive", "killed"),
    "naive_worst_mb": max(v["naive"]["extra_mb"] for v in H.values()), "naive_worst_s": max(v["naive"]["seconds"] for v in H.values()),
    "safe_worst_mb": max(v["safe"]["extra_mb"] for v in H.values()), "safe_worst_s": max(v["safe"]["seconds"] for v in H.values()),
    "safe_accepted_worst_s": max(v["safe"]["seconds"] for v in F.values() if v["safe"]["status"] == "accepted"),
    "safe_accepted_worst_mb": max(v["safe"]["extra_mb"] for v in F.values() if v["safe"]["status"] == "accepted"),
    "by_mem": sorted(H, key=lambda k: -H[k]["naive"]["extra_mb"]), "by_time": sorted(H, key=lambda k: -H[k]["naive"]["seconds"]),
    "show": ["zip_bomb_60mb_sheet.xlsx", "bomb_45mb_wide_row.xlsx", "bomb_45mb_tall.xlsx", "bomb_15mb_wide_row.xlsx",
             "shared_strings_40mb_tiny_entries.xlsx", "shared_strings_15mb_tiny_entries.xlsx", "too_many_rows_20000.xlsx",
             "xml_billion_laughs_sheet.xlsx", "macro_vbaProject.xlsm", "path_traversal_dotdot.xlsx", "oversize_file_6mb.xlsx",
             "malformed_truncated.xlsx", "external_link_unc.xlsx", "formula_only_cells.xlsx", "shared_strings_one_15mb.xlsx", "clean_5000_rows.xlsx"],
}
c = "examples"
term = [("cmd", "pip install ."), ("out", "Successfully installed et-xmlfile-2.0.0 openpyxl-3.1.5 safe-xlsx-values-0.1.0"),
        ("cmd", f"safe-xlsx-values {c}/clean.xlsx --format csv | head -3"),
        ("out", "\n".join(cli(f"{c}/clean.xlsx", "--format", "csv").splitlines()[:3]))]
for f in ("macro.xlsm", "zip_bomb.xlsx", "entities.xlsx", "traversal.xlsx"):
    term += [("cmd", f"safe-xlsx-values {c}/{f}"), ("out", cli(f"{c}/{f}"))]
term += [("cmd", "python analysis/summary.py"), ("out", subprocess.run([sys.executable, "analysis/summary.py"], cwd=ROOT, capture_output=True, text=True).stdout.rstrip())]
(pathlib.Path(__file__).parent / "data.js").write_text("const DATA=" + json.dumps({"R": R, "S": S, "term": term}, ensure_ascii=False) + ";", encoding="utf-8")
print("wrote data.js", {k: v for k, v in S.items() if not isinstance(v, list)})
