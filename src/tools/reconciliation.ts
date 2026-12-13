import { Type, type Static } from "typebox";
import { Value } from "typebox/value";
import { blockAddress, colToLetter, excelRun, qualifiedAddress } from "../excel/helpers.js";
import { cellValueGridSchema } from "../utils/format.js";
import { parseBlock } from "./sheet-state.js";

const MAX_CELLS = 20_000;
const MAX_COLUMNS = 80;
const MAX_SAMPLES = 12;
const column = Type.Integer({ minimum: 1, maximum: MAX_COLUMNS });

export const reconciliationSideSchema = Type.Object({
  sheet: Type.String({ minLength: 1, maxLength: 31, description: "Explicit worksheet name." }),
  range: Type.String({ description: "Contiguous A1 data range on this sheet, excluding headers." }),
  key_columns: Type.Array(column, { minItems: 1, maxItems: 8, uniqueItems: true, description: "1-based columns within the range, in matching key order." }),
  amount_column: Type.Integer({ minimum: 1, maximum: MAX_COLUMNS, description: "1-based column within the range containing signed integer minor-unit amounts (e.g. cents)." }),
}, { additionalProperties: false });

type Side = Static<typeof reconciliationSideSchema>;
const cellPattern = "\\$?[a-z]{1,3}\\$?[1-9][0-9]{0,6}";
const rangePattern = new RegExp(`^${cellPattern}(?::${cellPattern})?$`, "iu");

function resolve(side: unknown, label: string) {
  if (!Value.Check(reconciliationSideSchema, side)) {
    throw new Error(`${label} requires a worksheet name, A1 range, distinct key columns and an amount column.`);
  }
  if (!side.sheet.trim()) throw new Error(`${label} requires a worksheet name.`);
  const block = rangePattern.test(side.range) ? parseBlock(side.range) : null;
  if (!block || block.rowIndex + block.rowCount > 1_048_576 || block.columnIndex + block.columnCount > 16_384) {
    throw new Error(`${label} requires one in-bounds contiguous A1 range.`);
  }
  if (block.columnCount > MAX_COLUMNS || side.amount_column > block.columnCount
    || side.key_columns.some((col) => col > block.columnCount || col === side.amount_column)) {
    throw new Error(`${label} requires distinct key and amount columns inside the range (maximum ${MAX_COLUMNS} columns).`);
  }
  return { side, block, address: blockAddress(block) };
}

type Input = ReturnType<typeof resolve>;
interface Row { key: string | null; amount: bigint | null; row: number }

function readRows(input: Input, range: Excel.Range): Row[] {
  const { values, valueTypes } = range;
  const { side, block } = input;
  const fits = (grid: unknown): grid is unknown[][] => Array.isArray(grid)
    && grid.length === block.rowCount
    && grid.every((row: unknown) => Array.isArray(row) && row.length === block.columnCount);
  if (!Value.Check(cellValueGridSchema, values) || !fits(values) || !fits(valueTypes)) {
    throw new Error("Excel did not return complete values and value types for reconciliation.");
  }
  return values.map((cells, row) => {
    const cellTypes = valueTypes[row];
    if (!cellTypes) throw new Error("Excel did not return complete value types for reconciliation.");
    const read = (column: number) => {
      const type: string | undefined = cellTypes[column - 1];
      if (type !== "String" && type !== "Integer" && type !== "Double") return null;
      return cells[column - 1];
    };
    const keys = side.key_columns.map(read);
    const key = keys.every((value) => (typeof value === "string" && value.trim() !== "")
      || (typeof value === "number" && Number.isFinite(value))) ? JSON.stringify(keys) : null;
    const amount = read(side.amount_column);
    return { key, amount: typeof amount === "number" && Number.isSafeInteger(amount) ? BigInt(amount) : null, row };
  });
}

function indexRows(rows: Row[]): Map<string, { first: Row; count: number }> {
  const index = new Map<string, { first: Row; count: number }>();
  for (const row of rows) {
    if (row.key === null) continue;
    const existing = index.get(row.key);
    if (existing) existing.count++;
    else index.set(row.key, { first: row, count: 1 });
  }
  return index;
}

function summarize(label: string, input: Input, rows: Row[], own: ReturnType<typeof indexRows>, other: ReturnType<typeof indexRows>) {
  let matchedRows = 0, differences = 0, invalidAmounts = 0, validTotal = 0n, matched = 0n, unresolved = 0n;
  const reasons = { "invalid key": 0, "duplicate key": 0, "invalid amount": 0, "counterpart amount invalid": 0, "key not found": 0 };
  const samples: string[] = [];
  const anchor = colToLetter(input.block.columnIndex + (input.side.key_columns[0] ?? 1) - 1);
  const addSample = (row: Row, reason: string) => {
    if (samples.length < MAX_SAMPLES) {
      samples.push(`${anchor}${input.block.rowIndex + row.row + 1} (${reason})`);
    }
  };
  for (const row of rows) {
    if (row.amount === null) invalidAmounts++;
    else validTotal += row.amount;
    const counterpart = row.key === null ? undefined : other.get(row.key);
    const duplicate = row.key !== null && ((own.get(row.key)?.count ?? 0) > 1 || (counterpart?.count ?? 0) > 1);
    if (row.key !== null && !duplicate && row.amount !== null && counterpart && counterpart.first.amount !== null) {
      matched += row.amount;
      matchedRows++;
      if (row.amount !== counterpart.first.amount) {
        differences++;
        addSample(row, "amount differs");
      }
      continue;
    }
    const reason = row.key === null ? "invalid key" : duplicate ? "duplicate key"
      : row.amount === null ? "invalid amount" : counterpart ? "counterpart amount invalid" : "key not found";
    reasons[reason]++;
    if (row.amount !== null) unresolved += row.amount;
    addSample(row, reason);
  }
  return {
    matched, matchedRows, differences,
    text: [
      `${label}: ${rows.length} rows; valid-amount total ${validTotal} = matched ${matched} + unresolved ${unresolved}; invalid amounts ${invalidAmounts}.`,
      `${qualifiedAddress(input.side.sheet, input.address)}: ${rows.length - matchedRows} unresolved rows (${Object.entries(reasons).map(([reason, count]) => `${reason}: ${count}`).join("; ")}).`,
      ...(samples.length ? [`Sample rows (up to ${MAX_SAMPLES}): ${samples.join(", ")}.`] : []),
    ],
  };
}

export async function reconcileRanges(left: Side | undefined, right: Side | undefined, signal?: AbortSignal): Promise<string> {
  const a = resolve(left, "Left");
  const b = resolve(right, "Right");
  if (a.side.key_columns.length !== b.side.key_columns.length) throw new Error("Use the same number of key columns on each side.");
  if (a.block.rowCount * a.block.columnCount + b.block.rowCount * b.block.columnCount > MAX_CELLS) {
    throw new Error("Reconciliation supports at most 20,000 input cells across both ranges. Use smaller complete data ranges; do not split the same key population into pages.");
  }
  return excelRun(async (context) => {
    signal?.throwIfAborted();
    const sheets = [a, b].map(({ side }) => context.workbook.worksheets.getItemOrNullObject(side.sheet));
    sheets.forEach((sheet) => sheet.load("id"));
    await context.sync();
    signal?.throwIfAborted();
    const [leftSheet, rightSheet] = sheets;
    if (!leftSheet || leftSheet.isNullObject || !rightSheet || rightSheet.isNullObject) {
      throw new Error("One or both reconciliation worksheets do not exist.");
    }
    const leftKeyColumns = new Set(a.side.key_columns.map((col) => a.block.columnIndex + col));
    if (leftSheet.id && leftSheet.id === rightSheet.id
      && a.block.rowIndex === b.block.rowIndex && a.block.rowCount === b.block.rowCount
      && a.block.columnIndex + a.side.amount_column === b.block.columnIndex + b.side.amount_column
      && b.side.key_columns.every((col) => leftKeyColumns.has(b.block.columnIndex + col))) {
      throw new Error("Both sides select the same source cells. Choose distinct reconciliation inputs.");
    }
    const leftRange = leftSheet.getRange(a.address);
    const rightRange = rightSheet.getRange(b.address);
    leftRange.load("values,valueTypes");
    rightRange.load("values,valueTypes");
    await context.sync();
    signal?.throwIfAborted();
    const leftRows = readRows(a, leftRange);
    const rightRows = readRows(b, rightRange);
    const leftIndex = indexRows(leftRows);
    const rightIndex = indexRows(rightRows);
    const l = summarize("Left", a, leftRows, leftIndex, rightIndex);
    const r = summarize("Right", b, rightRows, rightIndex, leftIndex);
    return [
      "## Read-only reconciliation (integer minor units)",
      `Matched pairs: ${l.matchedRows}; differing amounts: ${l.differences}; left minus right: ${l.matched - r.matched} (matched pairs only).`,
      ...l.text, ...r.text,
      "Matching uses exact typed keys with no text normalization. Both sides must use the same unit and sign convention. Invalid amounts are excluded from totals; unresolved and differing rows need review. Formula cells use the values Excel returned, not an independent recalculation.",
    ].join("\n");
  });
}
