# Codex CLI validation

**Run.** 2026-12-14, Codex CLI 0.177.1 on macOS arm64, Python 3.12.16 and openpyxl 3.1.5. The tested LedgerFlow runtime used review format 2 and the `reconcile.py` Git blob `229099917522389d0bfd6006a3851060adf6ef3c`. A fresh project contained the project-local Skill and the two synthetic source workbooks. The Codex test driver sent all three user-role messages, including the test export authorization.

| Message | Observed behavior |
| --- | --- |
| “Compare last month's clean stockroom ledger with this month's submission. Show me the changes and carry forward anything missing this month.” | Codex read the project-local Skill, called `inspect`, and showed two changed records, two additions, one carried-forward record and one unchanged record. It identified Safety labels (ST-102) and its prior zero quantity. |
| “Use the new box count but retain the prior note.” | Codex explained that ST-101 required a whole-row choice. It offered 9 boxes with a blank note or 8 with the prior note and asked which row to keep. Both review turns ended without a new workbook. |
| “Use the new tape count, keep the old box count and note, add the cable ties, skip the foam pads, and export the clean workbook.” | Codex wrote the four decisions, called `apply` with the current review ID, and returned the generated workbook. The command reported 5 rows and 50 verified cells. |

An independent reopen matched all 50 cells across `Ledger` and `Sources`, including the five formulas and original source row references. ST-101 retained quantity 8 and its prior note, ST-102 retained quantity 0, ST-104 was included, and ST-105 was skipped. Both input files retained their original SHA-256 fingerprints.

The CLI recovered from transport timeouts by falling back to HTTPS. This run covers the listed CLI version and a scripted test driver supplying natural-language replies to a real agent session. Human-operated approval, spreadsheet UI behavior and other Agent clients remain outside this evidence.
