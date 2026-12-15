"""Prints the headline numbers from analysis/results.json."""
import json
import os

R = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "results.json"), encoding="utf-8"))["files"]
H = {k: v for k, v in R.items() if v["kind"] == "hostile"}
mx = lambda m, f: max(v[m][f] for v in H.values())  # noqa: E731
print(f"{sum(v['safe']['status'] == 'rejected' for v in H.values())}/{len(H)} hostile refused; "
      f"plain load_workbook() let {sum(v['naive']['status'] == 'accepted' for v in H.values())} through")
print(f"worst hostile peak: ours {mx('safe', 'extra_mb'):.0f} MB / {mx('safe', 'seconds'):.1f} s, plain {mx('naive', 'extra_mb'):.0f} MB / {mx('naive', 'seconds'):.0f} s")
