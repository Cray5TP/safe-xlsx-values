"""One load in a fresh process. Usage: child.py MODE FILE   (MODE = safe | naive | baseline). Prints one JSON line."""
import json
import os
import sys
import time

import psutil

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import openpyxl  # noqa: E402
from safe_xlsx_values import Rejected, read_values  # noqa: E402


def main(mode, path):
    out = {"status": "accepted", "detail": ""}
    t = time.perf_counter()
    try:
        if mode == "safe":
            head, rows = read_values(path)
            out["detail"] = f"{len(rows)} rows"
        elif mode == "naive":   # what most scripts do
            ws = openpyxl.load_workbook(path).active
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            out["detail"] = f"{len(rows)} rows"
    except Rejected as e:
        out.update(status="rejected", detail=e.reason)
    except MemoryError:
        out.update(status="error", detail="MemoryError")
    except Exception as e:
        out.update(status="error", detail=type(e).__name__)
    out["seconds"] = round(time.perf_counter() - t, 3)
    out["peak_mb"] = round(psutil.Process().memory_info().peak_wset / 2**20, 1)
    print(json.dumps(out))


if __name__ == "__main__":
    main(*sys.argv[1:3])
