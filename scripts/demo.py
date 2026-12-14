"""Build and verify a synthetic ledger from scratch."""

import argparse
from datetime import datetime
from pathlib import Path
import json
import subprocess
import sys
from time import perf_counter
from hashlib import sha256

from openpyxl import load_workbook

from reconcile import MAX_ROWS, decorate, json_bytes, new_workbook, total_formula, write_literals


BASELINE = [
    ("ST-100", "Packing tape", 12, 2.50, "Counted on shelf"),
    ("ST-101", "Storage boxes", 8, 3.25, "Retain the prior count"),
    ("ST-102", "Safety labels", 0, 1.75, None),
    ("ST-103", "Workshop gloves", 6, 4.25, None),
]
SUBMISSION = [
    ("ST-104", "Cable ties", 20, 0.15, None),
    ("ST-101", "Storage boxes", 9, 3.25, None),
    ("ST-100", "Packing tape", 14, 2.50, "Counted on shelf"),
    ("ST-103", "Workshop gloves", 6, 4.25, None),
    ("ST-105", "Foam pads", 3, 2.75, "Count pending"),
]
DECISIONS = {"ST-100": "use_submission", "ST-101": "keep_baseline", "ST-104": "include", "ST-105": "skip"}


def make_input(path, records):
    book = new_workbook()
    book.properties.created = datetime(2025, 1, 1)
    ledger = book.active
    for index, (rid, name, qty, price, note) in enumerate(records, 2):
        write_literals(ledger, index, (rid, name, qty, price, total_formula(index), note))
        ledger[f"E{index}"].data_type = "f"
        ledger[f"D{index}"].number_format = ledger[f"E{index}"].number_format = "#,##0.00"
    decorate(ledger, (16, 29, 13, 15, 15, 28))
    book.save(path)
    book.close()


def run_cli(args, error=None):
    proc = subprocess.run([sys.executable, "-B", str(Path(__file__).with_name("reconcile.py")), *map(str, args)],
                          text=True, capture_output=True, check=False)
    if error:
        assert proc.returncode == 2 and error in proc.stderr, (proc.returncode, proc.stderr)
        return None
    assert proc.returncode == 0, proc.stderr
    return json.loads(proc.stdout)


def verify_demo(path, extras):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        ledger = list(book["Ledger"].values)[1:]
        sources = list(book["Sources"].values)[1:]
        expect = [
            ("ST-100", "Packing tape", 14, 2.50, "=C2*D2", "Counted on shelf"),
            ("ST-101", "Storage boxes", 8, 3.25, "=C3*D3", "Retain the prior count"),
            ("ST-102", "Safety labels", 0, 1.75, "=C4*D4", None),
            ("ST-103", "Workshop gloves", 6, 4.25, "=C5*D5", None),
        ]
        for index, (rid, name, qty, price, note) in enumerate(extras, 6):
            expect.append((rid, name, qty, price, f"=C{index}*D{index}", note))
        end_row = len(expect) + 2
        expect.append(("ST-104", "Cable ties", 20, 0.15, f"=C{end_row}*D{end_row}", None))
        expected_sources = [
            ("ST-100", "submission", 4, "updated"),
            ("ST-101", "baseline", 3, "kept"),
            ("ST-102", "baseline", 4, "carried_forward"),
            ("ST-103", "baseline", 5, "unchanged"),
        ]
        expected_sources += [(r[0], "baseline", n, "unchanged") for n, r in enumerate(extras, 6)]
        expected_sources.append(("ST-104", "submission", 2, "inserted"))
        assert ledger == expect
        assert sources == expected_sources
        assert all(type(row[2]) is int and isinstance(row[4], str) for row in ledger)
    finally:
        book.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True, help="A new output directory")
    parser.add_argument("--baseline-rows", type=int, default=4)
    args = parser.parse_args()
    if not 4 <= args.baseline_rows < MAX_ROWS:
        parser.error("Choose 4–19,999 baseline rows.")
    folder = args.out
    folder.mkdir()
    extras = [(f"INV-{i:06}", f"Synthetic item {i:06}", i % 23, 1.25, None)
              for i in range(args.baseline_rows - 4)]
    baseline, submission = (folder / name for name in ("baseline.xlsx", "submission.xlsx"))
    review, decisions, output = (folder / name for name in ("review.json", "decisions.json", "clean.xlsx"))
    make_input(baseline, BASELINE + extras)
    make_input(submission, SUBMISSION + extras)
    original_bytes = {path: sha256(path.read_bytes()).hexdigest() for path in (baseline, submission)}
    inspect = ["inspect", baseline, submission, "--review", review]
    started = perf_counter()
    inspected = run_cli(inspect)
    inspect_seconds = perf_counter() - started
    assert inspected["counts"] == {"changed": 2, "new": 2, "unchanged": 1 + len(extras), "carried_forward": 1}
    decisions.write_bytes(json_bytes(DECISIONS))
    apply = ["apply", baseline, submission, "--review", review, "--decisions", decisions,
             "--confirm", inspected["review_id"], "--output", output]
    started = perf_counter()
    published = run_cli(apply)
    apply_seconds = perf_counter() - started
    started = perf_counter()
    verify_demo(output, extras)
    verify_seconds = perf_counter() - started
    assert published["verified_cells"] == (args.baseline_rows + 1) * 10
    assert published["output_sha256"] == sha256(output.read_bytes()).hexdigest()
    assert original_bytes == {path: sha256(path.read_bytes()).hexdigest() for path in original_bytes}
    negatives = []
    if not extras:
        denied = folder / "must-not-exist.xlsx"
        run_cli([*apply[:-4], "--confirm", "wrong-review", "--output", denied], "stale, changed or unconfirmed")
        negatives.append("wrong_review_id")
        book = load_workbook(submission)
        book.active["C2"] = 21
        changed = folder / "changed.xlsx"
        book.save(changed)
        book.close()
        run_cli([*apply[:2], changed, *apply[3:-1], denied], "stale, changed or unconfirmed")
        negatives.append("changed_source_after_review")
        partial = folder / "partial.json"
        partial.write_bytes(json_bytes({"ST-100": "use_submission"}))
        run_cli([*apply[:6], partial, *apply[7:-1], denied], "exactly one decision")
        negatives.append("incomplete_decisions")
        duplicate = folder / "duplicate.xlsx"
        make_input(duplicate, [*BASELINE, BASELINE[0]])
        run_cli(["inspect", duplicate, submission, "--review", folder / "duplicate.json"], "Duplicate Record ID")
        negatives.append("duplicate_record_id")
        book = load_workbook(submission)
        book.active["E2"] = "=SUM(C2:D2)"
        unsupported = folder / "unsupported.xlsx"
        book.save(unsupported)
        book.close()
        run_cli(["inspect", baseline, unsupported, "--review", folder / "unsupported.json"], "row-local Total formula")
        negatives.append("unsupported_formula")
        assert all(not f.exists() for f in (denied, folder / "duplicate.json", folder / "unsupported.json"))
        run_cli(apply, "File exists")
        assert published["output_sha256"] == sha256(output.read_bytes()).hexdigest()
        negatives.append("existing_output_unchanged")
    result = {"counts": inspected["counts"], "output_rows": published["output_rows"],
              "verified_cells": published["verified_cells"], "negative_cases": negatives,
              "seconds": {label: round(value, 3) for label, value in (
                  ("inspect", inspect_seconds), ("apply_and_reopen", apply_seconds), ("independent_reopen", verify_seconds))}}
    (folder / "validation.json").write_bytes(json_bytes(result))
    print(json_bytes(result).decode(), end="")


if __name__ == "__main__":
    main()
