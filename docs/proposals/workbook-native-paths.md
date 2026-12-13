# Workbook-native Pi workflows

Pi should make Excel the place users see and verify the work. The model can help explain decisions, but worksheet inspection, matching, and value changes should have explicit inputs and observable results.

## What transfers from Copilot

| Microsoft references | Pi approach | Limit |
| --- | --- | --- |
| [Copilot in Excel modes](https://support.microsoft.com/en-us/excel/copilot/get-started-with-copilot-in-excel) and [Excel team’s product update](https://techcommunity.microsoft.com/blog/excelblog/a-more-powerful-excel-new-functions-and-copilot-capabilities/4573868) | Inspect workbook data and propose a plan in a no-write agent mode. Switch to Confirm for edits the user reviews. | Inspect is an agent-tool policy, not a privacy mode. A selected hosted model can still receive workbook context. It does not stop edits already in Excel or disable manual Excel actions. |
| [Excel Range API](https://learn.microsoft.com/en-us/javascript/api/excel/excel.range?view=office-js) and [Excel data types](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-data-types-concepts) | Use explicit worksheet ranges, native formula metadata, and typed previews. Read the actual stored state after an edit. | Ordinary values, formulas, and rich cell entities are different. Unsupported types must be surfaced, not silently flattened. |
| [Excel team’s workbook change-history article](https://techcommunity.microsoft.com/blog/ExcelBlog/copilot-in-excel-bringing-clarity-to-collaborative-workbooks/4552007) and [Office.js events](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events) | Show Pi’s own verified workbook changes and backup receipts. | A backup receipt is not Excel’s native change history or the coauthor’s identity. An Office.js state check is not a transaction against outside edits. |

## Try the workflows

- Choose **Inspect** in the taskpane footer to read or plan without agent edits. Select **Confirm** explicitly before asking Pi to modify the workbook.
- Ask Pi to reconcile two named ranges, using the columns you specify as keys. Use stored integer amounts in minor units for exact control totals. Duplicate or invalid keys are exceptions, not matches.
- To check a formula column, name the trusted seed cell and the specific target range. For typed cleanup, name the target column and its intended text type. These make proposals, not automatic edits. Applying a proposal still uses the existing Confirm flow; this is not a reusable or bound plan-to-apply API.

## Acceptance

Run the exact build in a disposable workbook. On each supported host, verify the workbook independently of the assistant reply. Cover a read-only inspection, an approved write, no unapproved changes, a stale proposal, a stale restore, and a typed Undo that preserves a formula-looking text cell and leading zeros. Record host version, build identity, and any unsupported operation.

Use synthetic fixtures and separate live-host evidence from Chromium taskpane tests. Do not claim native Excel or WPS parity until each host has passed its own checks. See the [repository’s eval proposal](agent-evals.md).

## Adversarial review: workbook behavior

Reviewed the fork changes from `933939f` through `256f27b`. The regression tests below exercise the public tool or recovery-log interface with synthetic host responses.

| Finding | Verification |
| --- | --- |
| A queued Auto write could still run after switching to Confirm. | The write is refused without touching the workbook. The user can request it again for review. |
| A replacement worksheet with the same name and cell contents could inherit an edit approval. | Confirm binds writes and fills to the worksheet ID as well as the reviewed cells. Range Undo rechecks the worksheet ID and current formulas and native formula identity before writing. |
| Range Undo could overwrite a post-review literal-to-formula edit when both readbacks looked identical. It also counted a number-to-text restore as zero changes. | Tests exercise an identical formula string and value with different native formula identity, and restore text `"42"` over numeric `42`. |
| Search could report no matches on an incomplete host response or stringify an unexpected object. | Reject incomplete rectangles and malformed cells as they are read. The early-result regression still prevents eagerly reading all cells in a chunk. |
| Reconciliation could report a perfect result when both inputs pointed to the same cells. | Refuse identical physical row, key and amount selections, even when the selected rectangles include different unused columns. |

These checks do not prove live-host behavior or atomicity with coauthor edits. A range Undo rechecks the state captured during its preview, but older backup records do not provide typed historical evidence for every later-edit warning. Reconciliation can reject identical addresses; it cannot prove two separate sources are independent. Large or rich-cell workbooks, non-range restores, WPS, and live provider transport still need their own acceptance evidence.
