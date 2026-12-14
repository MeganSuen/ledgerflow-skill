# LedgerFlow — Monthly Ledger Reconciliation Skill

## Overview

Compare a prior Excel ledger with this month's submission, review the differences in plain language, and publish a verified cumulative workbook. LedgerFlow is an independent example for everyday office records such as inventory or equipment registers.

## Quick Start

From the `ledgerflow-skill` directory, run the reproducible synthetic demo in a clean Python environment.

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python scripts/demo.py --out demo-output
```

The demo generates both inputs, applies sample decisions, reopens the resulting workbook and runs six rejection checks. Start with a new output directory each time.

For your own ledgers, use the [input format and command guide](references/workflow.md). For agent use, place this directory under the skill location supported by your agent and ensure it can run Python and read your selected inputs. [Agent Skills specification](https://agentskills.io/specification)

## Capabilities

- Match exact record IDs and highlight changed fields and new records.
- Carry forward baseline rows absent from this month's submission, including zero quantities and notes.
- Translate a reviewer's natural-language decisions into explicit, per-record choices through the skill.
- Bind export to the inspected inputs and review version. Reopen the workbook before publishing it to a new path.
- Trace each output row to its original workbook and row. Rebuild and verify the supported row-local Total formulas.

## How It Works

1. **Inspect.** The script validates both workbooks, fingerprints them and writes a review with before-and-after fields and source rows.
2. **Confirm.** The agent explains the changes and records the user's choices. A changed record can use the prior or current row. A new record can be included or skipped.
3. **Publish.** The script re-reads both inputs, checks the review against the current comparison, applies the decisions, writes an XLSX, and reopens it to verify all output cells and source rows. The original workbooks remain intact.

## Example

Two fictional stockroom ledgers produce a five-row result.

| ID | Review choice | Result |
| --- | --- | --- |
| ST-100 | Use the new count | Packing tape quantity changes from 12 to 14 |
| ST-101 | Keep the prior count | Storage boxes stay at 8 and the prior note is retained |
| ST-102 | Carry forward | Safety labels stay in the ledger with quantity 0 |
| ST-103 | Unchanged | Workshop gloves stay at 6 |
| ST-104 | Include | Cable ties are added |
| ST-105 | Skip | Foam pads remain outside the cumulative ledger |

[Prior workbook](assets/example/baseline.xlsx) · [Current workbook](assets/example/submission.xlsx) · [Example decisions](examples/decisions.json) · [Actual clean workbook](examples/clean.xlsx)

## Validation

Tested locally on macOS arm64 with Python 3.12.16 and openpyxl 3.1.5. The demo independently checked 50 output cells, including formulas and row provenance. It rejected a wrong review ID, a changed input, missing choices, a duplicate ID, an unsupported formula and a second write to the same output path. A separate run with 5,000 baseline rows published 5,001 rows and verified 50,010 cells. On the tested machine, inspection took about 0.33 seconds and apply, including reopen, took about 0.63 seconds. [Recorded runs](examples/validation.json)

## Limitations

The script accepts one worksheet in the documented six-column layout, with up to 20,000 rows per input and 20,000 output records. It uses exact IDs and retains historical records on omission. It supports a single row-local multiplication for Total. The XLSX stores those formulas for recalculation by a spreadsheet application. Source styles, comments, formula caches and advanced workbook objects are outside this workflow.

Python 3.10 or later and a local filesystem with hard-link support are required. Excel, WPS and agent-client integration are outside the recorded test coverage. The confirmation mechanism verifies the review, while the agent obtains human approval. This independent example has no bank endorsement or production certification.

## License

This private review version has no project license yet. The license will be selected after publication rights are confirmed.

### Third-party dependencies

The Python environment installs [openpyxl 3.1.5](https://pypi.org/project/openpyxl/3.1.5/) and its [et-xmlfile dependency](https://pypi.org/project/et-xmlfile/2.0.0/) from PyPI. Both distributions declare the MIT license. et-xmlfile also ships a Python license notice for code from the Python standard library. Dependency code is installed separately and retains its upstream notices.
