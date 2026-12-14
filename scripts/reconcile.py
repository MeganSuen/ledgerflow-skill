"""Review and publish a cumulative workbook for the LedgerFlow input format."""

import argparse
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
import json
from math import isfinite
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException


HEADERS = ("Record ID", "Description", "Quantity", "Unit Price", "Total", "Note")
SOURCE_HEADERS = ("Record ID", "Workbook", "Source row", "Disposition")
SOURCE_DISPOSITIONS = {
    "baseline": {"unchanged", "carried_forward", "kept"},
    "submission": {"updated", "inserted"},
}
REVIEW_FORMAT = 2
MAX_ROWS = 20_000
MAX_FILE_BYTES = 8 * 1024 * 1024
MAX_EXPANDED_BYTES = 48 * 1024 * 1024


@dataclass(frozen=True)
class Record:
    row: int
    record_id: str
    description: str
    quantity: int
    price: float
    note: str | None

    def fields(self):
        return dict(zip(("Description", "Quantity", "Unit Price", "Note"),
                        (self.description, self.quantity, self.price, self.note)))

    def cells(self, row):
        return self.record_id, self.description, self.quantity, self.price, total_formula(row), self.note


def total_formula(row):
    return f"=C{row}*D{row}"


def digest(data):
    return sha256(data).hexdigest()


def json_bytes(value):
    return (json.dumps(value, ensure_ascii=False, allow_nan=False, sort_keys=True, indent=2) + "\n").encode()


def read_limited(path):
    with path.open("rb") as stream:
        data = stream.read(MAX_FILE_BYTES + 1)
    if len(data) > MAX_FILE_BYTES:
        raise ValueError(f"{path.name} exceeds the 8 MiB file limit.")
    return data


def workbook_bytes(path):
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Use an .xlsx input.")
    data = read_limited(path)
    with ZipFile(BytesIO(data)) as archive:
        members = archive.infolist()
        names = {m.filename.lower() for m in members}
        if len(names) != len(members) or len(names) > 512 or (
            sum(m.file_size for m in members) > MAX_EXPANDED_BYTES
        ):
            raise ValueError(f"{path.name} exceeds the workbook package limits.")
        if any("vbaproject" in name or name.startswith(("xl/externallinks/", "xl/embeddings/"))
               for name in names):
            raise ValueError("Macro projects, external links and embedded files are unsupported.")
    return data


def validate_prior_sources(sheet, records):
    if (sheet.sheet_state != "visible" or sheet.merged_cells.ranges
            or sheet.max_column != len(SOURCE_HEADERS) or sheet.max_row != len(records) + 1
            or tuple(c.value for c in sheet[1]) != SOURCE_HEADERS):
        raise ValueError("The baseline Sources sheet does not match the LedgerFlow layout.")
    seen = set()
    for index, (record, cells) in enumerate(zip(records.values(), sheet.iter_rows(min_row=2)), 2):
        rid, origin, row, disposition = (cell.value for cell in cells)
        if (record.row != index or rid != record.record_id or any(c.data_type in {"f", "e"} for c in cells)
                or not isinstance(origin, str) or origin not in SOURCE_DISPOSITIONS
                or not isinstance(disposition, str) or disposition not in SOURCE_DISPOSITIONS[origin]
                or type(row) is not int or not 2 <= row <= MAX_ROWS + 1 or (origin, row) in seen):
            raise ValueError(f"The baseline Sources sheet does not match Ledger on row {index}.")
        seen.add((origin, row))


def source(path, *, allow_clean_baseline=False):
    data = workbook_bytes(path)
    book = load_workbook(BytesIO(data), keep_links=False)
    try:
        names = book.sheetnames
        clean = allow_clean_baseline and names == ["Ledger", "Sources"]
        if (not clean and names != ["Ledger"]) or [ws.title for ws in book.worksheets] != names:
            raise ValueError("Use a Ledger worksheet. Only the baseline may include LedgerFlow's Sources sheet.")
        if book["Ledger"].sheet_state != "visible":
            raise ValueError("The Ledger worksheet must be visible.")
        sheet = book["Ledger"]
        if sheet.merged_cells.ranges or sheet.max_column != len(HEADERS) or sheet.max_row > MAX_ROWS + 1:
            raise ValueError("Use the flat six-column layout within the documented row limit.")
        if tuple(c.value for c in sheet[1]) != HEADERS:
            raise ValueError("Ledger headers differ from the reference format.")
        records = {}
        for index, cells in enumerate(sheet.iter_rows(min_row=2, max_col=len(HEADERS)), 2):
            values = tuple(c.value for c in cells)
            if all(value is None for value in values):
                continue
            rid, description, quantity, price, total, note = values
            if any(c.data_type in {"f", "e"} for c in (*cells[:4], cells[5])):
                raise ValueError(f"Unexpected formula or error on row {index}.")
            if not isinstance(rid, str) or not rid.strip() or rid != rid.strip():
                raise ValueError(f"Row {index} needs a nonblank text Record ID with no outer whitespace.")
            if rid in records:
                raise ValueError(f"Duplicate Record ID on row {index}.")
            if not isinstance(description, str) or not description.strip() or (
                note is not None and not isinstance(note, str)
            ):
                raise ValueError(f"Invalid text fields on row {index}.")
            if type(quantity) is not int or not 0 <= quantity <= 999_999_999 or (
                type(price) not in (int, float) or not isfinite(price) or not 0 <= price <= 999_999_999
            ):
                raise ValueError(f"Invalid quantity or price on row {index}.")
            if cells[4].data_type != "f" or total != total_formula(index):
                raise ValueError(f"Row {index} requires the supported row-local Total formula.")
            records[rid] = Record(index, rid, description, quantity, price, note)
        if clean:
            validate_prior_sources(book["Sources"], records)
        return digest(data), records
    finally:
        book.close()


def compare(baseline, submission):
    if baseline.samefile(submission):
        raise ValueError("The baseline and submission point to the same file. Select two separate files.")
    before_hash, before = source(baseline, allow_clean_baseline=True)
    after_hash, after = source(submission)
    counts = dict.fromkeys(("unchanged", "carried_forward", "changed", "new"), 0)
    differences = {}
    carried_forward = []
    for rid in dict.fromkeys((*before, *after)):
        previous, current = before.get(rid), after.get(rid)
        if current is None:
            counts["carried_forward"] += 1
            carried_forward.append({"record_id": rid, "description": previous.description, "baseline_row": previous.row})
            continue
        prior = previous.fields() if previous else {}
        delta = {field: {"baseline": prior.get(field), "submission": value}
                 for field, value in current.fields().items()
                 if previous is None or prior[field] != value}
        kind = "new" if previous is None else "changed" if delta else "unchanged"
        counts[kind] += 1
        if delta:
            differences[rid] = {
                "kind": kind,
                "description": {"baseline": previous.description if previous else None,
                                "submission": current.description},
                "baseline_row": previous.row if previous else None,
                "submission_row": current.row, "fields": delta,
                "options": ["use_submission", "keep_baseline"] if previous else ["include", "skip"],
            }
    review = {"format": REVIEW_FORMAT, "input_sha256": {"baseline": before_hash, "submission": after_hash},
              "counts": counts, "differences": differences, "carried_forward": carried_forward}
    review["review_id"] = digest(json_bytes(review))
    return review, before, after


def read_object(path):
    def unique(pairs):
        result = dict(pairs)
        if len(result) != len(pairs):
            raise ValueError(f"Duplicate JSON key in {path.name}.")
        return result

    result = json.loads(read_limited(path), object_pairs_hook=unique)
    if not isinstance(result, dict):
        raise ValueError(f"{path.name} must contain a JSON object.")
    return result


def selected_rows(review, before, after, choices):
    decisions = review["differences"]
    if choices.keys() != decisions.keys():
        raise ValueError("Supply exactly one decision for every changed or new record.")
    result = []
    counts = dict.fromkeys(("unchanged", "carried_forward", "updated", "kept", "inserted", "skipped"), 0)
    for rid in dict.fromkeys((*before, *after)):
        choice = choices.get(rid)
        if rid in decisions and choice not in decisions[rid]["options"]:
            raise ValueError(f"Invalid decision for {rid}.")
        if choice == "skip":
            counts["skipped"] += 1
            continue
        if choice in {"use_submission", "include"}:
            record, origin = after[rid], "submission"
            action = "updated" if choice == "use_submission" else "inserted"
        else:
            record, origin = before[rid], "baseline"
            action = "kept" if choice else "unchanged" if rid in after else "carried_forward"
        counts[action] += 1
        result.append((record, (rid, origin, record.row, action)))
    if len(result) > MAX_ROWS:
        raise ValueError("The reconciled ledger would exceed 20,000 records.")
    return result, counts


def write_literals(sheet, row, values):
    for column, value in enumerate(values, 1):
        cell = sheet.cell(row, column, value)
        if isinstance(value, str):
            cell.data_type = "s"  # Formula-looking source text remains text.


def new_workbook():
    book = Workbook()
    book.properties.creator = "LedgerFlow"
    book.properties.lastModifiedBy = "LedgerFlow"
    book.active.title = "Ledger"
    book.active.append(HEADERS)
    return book


def decorate(sheet, widths):
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="234058")
        cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 23
    for column, width in zip("ABCDEF", widths):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions


def create_output(path, records):
    book = new_workbook()
    ledger = book.active
    lineage = book.create_sheet("Sources")
    lineage.append(SOURCE_HEADERS)
    for index, (record, provenance) in enumerate(records, 2):
        write_literals(ledger, index, record.cells(index))
        ledger[f"E{index}"].data_type = "f"
        ledger[f"D{index}"].number_format = ledger[f"E{index}"].number_format = "#,##0.00"
        write_literals(lineage, index, provenance)
    decorate(ledger, (16, 29, 13, 15, 15, 28))
    decorate(lineage, (16, 18, 15, 22))
    book.save(path)
    book.close()


def verify_output(data, records):
    book = load_workbook(BytesIO(data), read_only=True)
    try:
        if book.sheetnames != ["Ledger", "Sources"]:
            raise ValueError("Workbook sheet verification failed.")
        ledger, lineage = book.worksheets
        if next(ledger.values) != HEADERS or next(lineage.values) != SOURCE_HEADERS or (
            ledger.max_row != len(records) + 1 or lineage.max_row != len(records) + 1
        ):
            raise ValueError("Workbook shape verification failed.")
        cells = ledger.iter_rows(min_row=2, max_col=len(HEADERS))
        refs = lineage.iter_rows(min_row=2, values_only=True)
        for index, ((record, provenance), row, ref) in enumerate(zip(records, cells, refs), 2):
            actual = tuple((c.value, type(c.value)) for c in row)
            expected = tuple((value, type(value)) for value in record.cells(index))
            if actual != expected or row[4].data_type != "f" or provenance != ref:
                raise ValueError(f"Workbook data or provenance verification failed on row {index}.")
        return len(records) * (len(HEADERS) + len(SOURCE_HEADERS))
    finally:
        book.close()


def apply(args, review, before, after):
    saved_review = read_object(args.review)
    if saved_review.get("format") != REVIEW_FORMAT:
        raise ValueError("Unsupported review format. Run inspect again and get approval for the current review.")
    if json_bytes(saved_review) != json_bytes(review) or args.confirm != review["review_id"]:
        raise ValueError("The review is stale, changed or unconfirmed. Inspect the current inputs again.")
    if args.output.suffix.lower() != ".xlsx":
        raise ValueError("Use an .xlsx output path.")
    records, counts = selected_rows(review, before, after, read_object(args.decisions))
    # Place the verified temporary file on the destination filesystem.
    # A hard link publishes it without replacing an existing file, even on concurrent runs.
    with TemporaryDirectory(dir=args.output.parent) as folder:
        temporary = Path(folder) / "candidate.xlsx"
        create_output(temporary, records)
        data = workbook_bytes(temporary)
        checked = verify_output(data, records)
        output_hash = digest(data)
        os.link(temporary, args.output)
    return {"review_id": review["review_id"], "output_sha256": output_hash,
            "verified_cells": checked, "output_rows": len(records), "dispositions": counts}


def cli():
    parser = argparse.ArgumentParser(description=__doc__)
    actions = parser.add_subparsers(dest="action", required=True)
    for action in ("inspect", "apply"):
        command = actions.add_parser(action)
        command.add_argument("baseline", type=Path)
        command.add_argument("submission", type=Path)
        command.add_argument("--review", type=Path, required=True)
        if action == "apply":
            command.add_argument("--decisions", type=Path, required=True)
            command.add_argument("--confirm", required=True)
            command.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        review, before, after = compare(args.baseline, args.submission)
        if args.action == "inspect":
            encoded = json_bytes(review)
            if len(encoded) > MAX_FILE_BYTES:
                raise ValueError("The review exceeds 8 MiB. Split the ledger into smaller batches.")
            with args.review.open("xb") as stream:
                stream.write(encoded)
            result = {"review_id": review["review_id"], "counts": review["counts"]}
        else:
            result = apply(args, review, before, after)
    except (ValueError, OSError, BadZipFile, InvalidFileException, ParseError, KeyError) as exc:
        parser.exit(2, f"LedgerFlow: {exc}\n")
    print(json_bytes(result).decode(), end="")


if __name__ == "__main__":
    cli()
