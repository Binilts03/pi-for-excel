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
