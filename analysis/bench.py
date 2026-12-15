"""Runs every corpus file through safe_xlsx_values and through a naive openpyxl.load_workbook(), each in its own
process with a memory guard and a timeout. Writes analysis/results.json.   python analysis/bench.py [--keep]"""
import json
import os
import platform
import statistics
import subprocess
import sys
import tempfile
import time
import shutil
from datetime import date

import openpyxl
import psutil

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import corpus  # noqa: E402

MEM_CAP_MB, TIMEOUT_S = 1500, 60   # the guard: kill the child past either


def run(mode, path):
    p = subprocess.Popen([sys.executable, "-E", os.path.join(HERE, "child.py"), mode, path], stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
    ps, t0, peak = psutil.Process(p.pid), time.perf_counter(), 0.0
    while p.poll() is None:
        try:
            peak = max(peak, ps.memory_info().rss / 2**20)
        except psutil.Error:
            break
        if peak > MEM_CAP_MB or time.perf_counter() - t0 > TIMEOUT_S:
            why = "killed: memory over %d MB" % MEM_CAP_MB if peak > MEM_CAP_MB else "killed: over %d s" % TIMEOUT_S
            p.kill(); p.wait()
            return {"status": "killed", "detail": why, "seconds": round(time.perf_counter() - t0, 1), "peak_mb": round(peak, 1)}
        time.sleep(0.01)
    try:
        return json.loads(p.stdout.read().strip().splitlines()[-1])
    except Exception:
        return {"status": "error", "detail": "child crashed", "seconds": round(time.perf_counter() - t0, 1), "peak_mb": round(peak, 1)}


def main():
    work = tempfile.mkdtemp(prefix="sxv_")
    try:
        files = corpus.build(work)
        base = statistics.median(run("baseline", os.path.join(work, files[0][0]))["peak_mb"] for _ in range(5))
        res = {}
        for name, kind in files:
            path = os.path.join(work, name)
            reps = 5 if kind == "clean" else 1
            row = {"kind": kind, "bytes": os.path.getsize(path)}
            for mode in ("safe", "naive"):
                runs = [run(mode, path) for _ in range(reps)]
                r = dict(runs[0])
                r["seconds"] = round(statistics.median(x["seconds"] for x in runs), 3)
                r["peak_mb"] = round(max(x["peak_mb"] for x in runs), 1)
                r["extra_mb"] = round(max(r["peak_mb"] - base, 0), 1)
                row[mode] = r
            res[name] = row
            print(f"{name:42s} safe={row['safe']['status']}:{row['safe']['detail'][:18]:18s} {row['safe']['seconds']:6.2f}s +{row['safe']['extra_mb']:6.1f}MB | "
                  f"naive={row['naive']['status']}:{row['naive']['detail'][:18]:18s} {row['naive']['seconds']:6.2f}s +{row['naive']['extra_mb']:6.1f}MB", flush=True)
        out = {"date": str(date.today()), "python": platform.python_version(), "openpyxl": openpyxl.__version__, "os": platform.platform(),
               "guard": {"mem_cap_mb": MEM_CAP_MB, "timeout_s": TIMEOUT_S}, "baseline_mb": base, "files": res}
        with open(os.path.join(HERE, "results.json"), "w", encoding="utf-8") as f:
            json.dump(out, f, indent=1)
    finally:
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    main()
