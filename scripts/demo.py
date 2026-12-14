"""Build and verify a synthetic ledger from scratch."""

import argparse
from datetime import datetime
from pathlib import Path
from shutil import copyfile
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


def verify_result(path, expected_ledger, expected_sources):
    book = load_workbook(path, read_only=True)
    try:
        assert book.sheetnames == ["Ledger", "Sources"]
        rows = list(book["Ledger"].iter_rows(min_row=2))
        assert [tuple(c.value for c in row) for row in rows] == expected_ledger
        assert list(book["Sources"].values)[1:] == expected_sources
        assert all(type(row[2].value) is int and row[4].data_type == "f" for row in rows)
    finally:
        book.close()


def verify_demo(path, extras):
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
    verify_result(path, expect, expected_sources)


def extra_cycle(folder, baseline, submission, choices):
    folder.mkdir()
    review, decisions, output = (folder / name for name in ("review.json", "decisions.json", "clean.xlsx"))
    original_bytes = {path: sha256(path.read_bytes()).hexdigest() for path in (baseline, submission)}
    inspected = run_cli(["inspect", baseline, submission, "--review", review])
    decisions.write_bytes(json_bytes(choices))
    published = run_cli(["apply", baseline, submission, "--review", review, "--decisions", decisions,
                         "--confirm", inspected["review_id"], "--output", output])
    assert original_bytes == {path: sha256(path.read_bytes()).hexdigest() for path in original_bytes}
    assert published["output_sha256"] == sha256(output.read_bytes()).hexdigest()
    return output, {"counts": inspected["counts"], "output_rows": published["output_rows"],
                    "verified_cells": published["verified_cells"], "inputs_unchanged": True}


def verify_continuity(folder, baseline, prior_output, negatives):
    current = folder / "next-submission.xlsx"
    make_input(current, [
        ("ST-106", "Shipping tags", 30, 0.20, None),
        ("ST-100", "Packing tape", 18, 2.50, "Counted on shelf"),
        ("ST-103", "Workshop gloves", 6, 4.25, None),
    ])
    output, continuation = extra_cycle(folder / "next-period", prior_output, current,
                                       {"ST-100": "use_submission", "ST-106": "include"})
    assert continuation["counts"] == {"unchanged": 1, "carried_forward": 3, "changed": 1, "new": 1}
    assert continuation["output_rows"] == 6 and continuation["verified_cells"] == 60
    next_review = json.loads((output.parent / "review.json").read_bytes())
    assert next_review["carried_forward"] == [
        {"record_id": "ST-101", "description": "Storage boxes", "baseline_row": 3},
        {"record_id": "ST-102", "description": "Safety labels", "baseline_row": 4},
        {"record_id": "ST-104", "description": "Cable ties", "baseline_row": 6},
    ]
    verify_result(output, [
        ("ST-100", "Packing tape", 18, 2.50, "=C2*D2", "Counted on shelf"),
        ("ST-101", "Storage boxes", 8, 3.25, "=C3*D3", "Retain the prior count"),
        ("ST-102", "Safety labels", 0, 1.75, "=C4*D4", None),
        ("ST-103", "Workshop gloves", 6, 4.25, "=C5*D5", None),
        ("ST-104", "Cable ties", 20, 0.15, "=C6*D6", None),
        ("ST-106", "Shipping tags", 30, 0.20, "=C7*D7", None),
    ], [
        ("ST-100", "submission", 3, "updated"),
        ("ST-101", "baseline", 3, "carried_forward"),
        ("ST-102", "baseline", 4, "carried_forward"),
        ("ST-103", "baseline", 5, "unchanged"),
        ("ST-104", "baseline", 6, "carried_forward"),
        ("ST-106", "submission", 2, "inserted"),
    ])

    identical = folder / "identical-submission.xlsx"
    copyfile(baseline, identical)
    assert not baseline.samefile(identical) and baseline.read_bytes() == identical.read_bytes()
    output, no_changes = extra_cycle(folder / "no-change", baseline, identical, {})
    assert no_changes["counts"] == {"unchanged": 4, "carried_forward": 0, "changed": 0, "new": 0}
    assert no_changes["output_rows"] == 4 and no_changes["verified_cells"] == 40
    no_changes_review = json.loads((output.parent / "review.json").read_bytes())
    assert no_changes_review["differences"] == {} and no_changes_review["carried_forward"] == []
    verify_result(output, [(rid, name, qty, price, f"=C{n}*D{n}", note)
                           for n, (rid, name, qty, price, note) in enumerate(BASELINE, 2)],
                  [(r[0], "baseline", n, "unchanged") for n, r in enumerate(BASELINE, 2)])

    alias = folder / "same-file-alias.xlsx"
    alias.hardlink_to(baseline)
    denied = folder / "unexpected-review.json"
    run_cli(["inspect", baseline, alias, "--review", denied], "point to the same file")
    negatives.append("same_file_via_hard_link")

    book = load_workbook(prior_output)
    book["Sources"]["A2"] = "Wrong record"
    mismatched = folder / "mismatched-baseline.xlsx"
    book.save(mismatched)
    book.close()
    run_cli(["inspect", mismatched, current, "--review", denied], "Sources sheet does not match Ledger")
    negatives.append("mismatched_prior_provenance")
    run_cli(["inspect", baseline, prior_output, "--review", denied], "Only the baseline may include")
    negatives.append("two_sheet_submission_rejected")
    assert not denied.exists()
    return {"next_period": continuation, "identical_separate_files": no_changes}


def verify_review_guards(folder, apply, review, negatives):
    denied = folder / "modified-review-output.xlsx"
    for case, expected_error in (
        ("modified_record_description", "stale, changed or unconfirmed"),
        ("modified_carry_forward_detail", "stale, changed or unconfirmed"),
        ("previous_review_format", "Run inspect again"),
    ):
        original = json.loads(review.read_bytes())
        if case == "modified_record_description":
            original["differences"]["ST-100"]["description"]["submission"] = "Incorrect name"
        elif case == "modified_carry_forward_detail":
            original["carried_forward"][0]["baseline_row"] = 5
        else:
            original["format"] = 1
            del original["carried_forward"]
            for item in original["differences"].values():
                del item["description"]
        del original["review_id"]
        original["review_id"] = sha256(json_bytes(original)).hexdigest()
        replacement = folder / f"{case}.json"
        replacement.write_bytes(json_bytes(original))
        run_cli([*apply[:4], replacement, *apply[5:8], original["review_id"], "--output", denied], expected_error)
        assert not denied.exists()
        negatives.append(case)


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
    details = json.loads(review.read_bytes())
    differences = details["differences"]
    assert differences["ST-100"]["description"] == {"baseline": "Packing tape", "submission": "Packing tape"}
    assert differences["ST-100"]["fields"] == {"Quantity": {"baseline": 12, "submission": 14}}
    assert differences["ST-101"]["fields"] == {
        "Quantity": {"baseline": 8, "submission": 9},
        "Note": {"baseline": "Retain the prior count", "submission": None},
    }
    assert differences["ST-104"]["description"] == {"baseline": None, "submission": "Cable ties"}
    assert details["carried_forward"] == [
        {"record_id": "ST-102", "description": "Safety labels", "baseline_row": 4}
    ]
    assert details["counts"]["carried_forward"] == len(details["carried_forward"])
    assert differences.keys() == DECISIONS.keys()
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
    continuity = {}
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
        continuity = verify_continuity(folder, baseline, output, negatives)
        verify_review_guards(folder, apply, review, negatives)
    result = {"counts": inspected["counts"], "output_rows": published["output_rows"],
              "verified_cells": published["verified_cells"], "negative_cases": negatives,
              "seconds": {label: round(value, 3) for label, value in (
                  ("inspect", inspect_seconds), ("apply_and_reopen", apply_seconds), ("independent_reopen", verify_seconds))}}
    result.update(continuity)
    (folder / "validation.json").write_bytes(json_bytes(result))
    print(json_bytes(result).decode(), end="")


if __name__ == "__main__":
    main()
