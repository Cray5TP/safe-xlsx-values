import argparse
import csv
import json
import sys

from . import Limits, Rejected, read_values


def main(argv=None) -> int:
    a = argparse.ArgumentParser(prog="safe-xlsx-values", description="Print the cached values of an untrusted .xlsx, or refuse it.")
    a.add_argument("file")
    a.add_argument("--sheet", action="append", default=[], help="preferred sheet name (repeatable)")
    a.add_argument("--format", choices=["json", "csv"], default="json")
    a.add_argument("--max-rows", type=int, default=Limits.max_rows)
    a.add_argument("--max-mb", type=float, default=Limits.max_bytes / 2**20, help="file size cap in MiB")
    a.add_argument("--max-unzipped-mb", type=float, default=Limits.max_unzipped / 2**20)
    o = a.parse_args(argv)
    lim = Limits(max_bytes=int(o.max_mb * 2**20), max_unzipped=int(o.max_unzipped_mb * 2**20), max_rows=o.max_rows)
    try:
        head, rows = read_values(o.file, tuple(o.sheet), lim)
    except OSError as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    except Rejected as e:
        print(f"REJECTED ({e.reason}): {e}", file=sys.stderr)
        return 1
    if o.format == "csv":
        csv.writer(sys.stdout, lineterminator="\n").writerows([head, *rows])
    else:
        json.dump({"header": head, "rows": rows}, sys.stdout, ensure_ascii=False)
        print()
    return 0


if __name__ == "__main__":
    sys.exit(main())
