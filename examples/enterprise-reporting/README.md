# Enterprise Monthly Reporting and Ledger Review

Headquarters reviews the monthly equipment and asset register from 12 fictional business units. The current submission brings those units together in one `Ledger` worksheet. Each `Record ID` starts with a business-unit code and an asset-category code. Equipment descriptions, quantities, unit prices, calculated amounts, and review notes use the standard six-column format. All records and USD amounts in this case are synthetic.

The categories cover IT equipment (`IT`), material handling (`MH`), power (`PW`), facilities (`FM`), safety (`HS`), test and calibration (`QA`), field service (`SV`), and site operations (`OP`).

| Input or review outcome | Records |
| --- | ---: |
| Prior-period cumulative ledger | 5,000 |
| Current-period submission | 4,820 |
| Unchanged | 4,450 |
| Changed | 350 |
| Omitted this period and carried forward | 200 |
| New submissions | 20 |

The submission changes row order and includes quantity adjustments, revised prices, and changes to both fields. The baseline includes numeric zeros and blank notes so reviewers can see how whole-record decisions affect those values.

## Try the workflow

Download the [prior-period ledger](baseline.xlsx) and [current-period submission](submission.xlsx). After [setting up the Skill](../../README.md#quick-start), give both files to the agent and ask it to review the submission.

> Reconcile these ledgers. Summarize changes and exceptions by business unit and review note. Show the historical records that will carry forward and give me the discrepancies for review before generating the cumulative ledger.

Review the groups and any exceptions. After confirming the proposed handling, give one set of instructions for the full batch.

> Use the submitted rows marked “Count verified”, “Price approved”, or “Count & price verified”. Keep the prior rows marked “Count evidence pending” or “Price approval pending” in the submission. Include new rows marked “Acceptance verified” and skip those marked “Acceptance pending”. Carry forward omitted historical rows, then export the cumulative ledger with Sources.

The status comes before ` / ` in the submitted `Note`. The suffix identifies a site zone. Confirm choices by group and resolve any exceptions by `Record ID`. The export still applies one whole-record decision per changed or new ID. Omitted historical records carry forward automatically.

## Reference results

[Discrepancy review](review.json) · [Review decisions](decisions.json) · [Final cumulative ledger](reconciled.xlsx)

The existing `inspect` command generated the review from the two workbooks. The case decisions apply the confirmed note groups, and the existing `apply` command generated the final workbook using that review and those decisions.

| Final disposition | Records |
| --- | ---: |
| Retained unchanged | 4,450 |
| Updated from this month's submission | 250 |
| Prior record retained after review | 100 |
| Historical record carried forward | 200 |
| New record included | 15 |
| New record skipped | 5 |
| **Final cumulative ledger** | **5,015** |

The final workbook was independently reopened and checked across **50,150 data and provenance cells**, covering every business value, formula, selected record, historical carry-forward and original source row. It retained **206 zero quantities** and **926 blank notes**. The two input workbook SHA-256 hashes matched their pre-run values.

This validation covers the synthetic case and the shipped reconciliation commands. The separate Codex workflow evidence uses the stockroom fixtures. [Stockroom verification fixtures](../../tests/fixtures/stockroom/) · [Codex workflow validation](../agent-validation.md)
