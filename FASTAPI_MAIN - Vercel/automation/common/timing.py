"""Puts the processing time of a run into the output file name, e.g. 'ON 01-02 $790943.72 48s.xlsx'."""
import math
import os
import time
from pathlib import Path

EXCEL_MAX_PATH = 218  # Excel cannot open files whose full path is longer than this


def start():
    return time.perf_counter()


def output_stem(input_path, customer, limit=40):
    """Output name from the input file name, kept short: the customer prefix (already in the folder path) and a
    trailing ' Remittance' are dropped, e.g. 'COSTCO_NAC1509518_010926 Remittance.pdf' -> 'NAC1509518_010926'."""
    stem = Path(input_path).stem.removesuffix(" Remittance")
    if stem.upper().startswith(customer.upper() + "_"):
        stem = stem[len(customer) + 1:]
    return stem[:limit].rstrip(" .")


def save_with_time(write, out_dir, stem, started, extra_seconds=0):
    """write(path) saves the workbook. It is written under a short temporary name first so the time includes the
    write itself; then renamed to '<stem> <seconds>s.xlsx' where seconds = run time (rounded up) + extra."""
    out_dir = Path(out_dir)
    tmp = out_dir / f"~{stem}.tmp"
    write(tmp)
    seconds = math.ceil(time.perf_counter() - started) + int(extra_seconds)
    final = out_dir / f"{stem} {seconds}s.xlsx"
    os.replace(tmp, final)
    if len(str(final)) > EXCEL_MAX_PATH:
        print(f"  WARNING: path is {len(str(final))} characters; Excel opens files only up to {EXCEL_MAX_PATH}: "
              f"{final}")
    return final, seconds
