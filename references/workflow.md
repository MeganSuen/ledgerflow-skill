# Input format and workflow

Supply a prior baseline and a current submission as separate `.xlsx` files. Each must contain one visible worksheet named `Ledger`, with these exact headers in A1:F1.

| Record ID | Description | Quantity | Unit Price | Total | Note |
| --- | --- | --- | --- | --- | --- |

Record IDs are nonblank, case-sensitive text, with no outer whitespace. Each ID occurs at most once per workbook. Quantity is a nonnegative integer and Unit Price a nonnegative number. The Total cell on row (n) must contain `=Cn*Dn` using that row's actual number. Note accepts text or a blank. All-empty rows are skipped. A hidden data row is still read. Dates, multiple sheets, macros, external links and formulas outside this contract require a different workflow.

From the skill directory, use the Python environment with the pinned requirements installed. Each output name must be new.

```sh
python scripts/reconcile.py inspect baseline.xlsx submission.xlsx --review review.json
```

Review the `counts` and `differences` objects. Each change lists its workbook row numbers and the prior and current field values. Keep the full review ID from the command. The review holds the source fingerprints and must match a fresh comparison at apply time.

| Difference | Supported choices |
| --- | --- |
| Changed ID | `use_submission` uses the entire current row, including any confirmed blank fields. `keep_baseline` keeps the entire prior row. |
| New ID | `include` appends the current row. `skip` leaves it out. |
| Baseline-only ID | Automatically carried forward. No decision entry. |
| Unchanged ID | Retained from the baseline. No decision entry. |

Once the user has confirmed the precise choices and approved publication, store them as a JSON object such as [the example decisions](../examples/decisions.json). Then run the following with the current review ID.

```sh
python scripts/reconcile.py apply baseline.xlsx submission.xlsx \
  --review review.json --decisions decisions.json \
  --confirm '<review_id>' --output clean.xlsx
```

Baseline rows keep their order even when updated. Approved new rows are appended in submission order. The writer produces a fresh workbook with standard formatting and a `Sources` sheet giving the workbook role and original row for each retained record. It moves the supported Total formula to each output row's own Quantity and Unit Price coordinates. It verifies output values, data types, formulas and source rows by reopening the file before publication. A spreadsheet application recalculates totals when the workbook is opened.

The approval ID binds the two files and their review. In an agent session, the agent is responsible for obtaining explicit human approval of the choices. The ID is a version guard that a caller can read from the inspection receipt.
