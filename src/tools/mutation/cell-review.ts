import { cellAddress, qualifiedAddress } from "../../excel/helpers.js";
import { blockAddress, type SentGrid, type WriteBlock, type WriteTargetInspection } from "./range-write.js";

export interface CellWriteReview {
  address: string;
  count: number;
  rows: Array<{ address: string; before: string; proposed: string | null }>;
  kind: "write" | "fill";
}

function label(value: string | number | boolean | null | undefined): string {
  const text = value == null ? "" : String(value);
  return text.length > 160 ? `${text.slice(0, 160)}…` : text;
}

export function buildCellWriteReview(
  inspection: WriteTargetInspection,
  block: WriteBlock,
  sent: SentGrid,
  kind: CellWriteReview["kind"],
): CellWriteReview {
  const rows: CellWriteReview["rows"] = [];
  let count = 0;
  for (let r = 0; r < block.rowCount; r++) {
    for (let c = 0; c < block.columnCount; c++) {
      const cell = sent(r, c);
      if (cell.kind === "skip") continue;
      count++;
      if (rows.length === 12) continue;
      const previous = inspection.before?.formulas[r]?.[c] ?? inspection.before?.values[r]?.[c];
      const proposed = kind === "fill" && (r !== 0 || c !== 0) ? null
        : cell.kind === "formula" ? cell.formula
        : cell.kind === "text" ? (cell.literal ? `"${cell.text}"` : cell.text)
        : cell.kind === "empty" ? "" : cell.value;
      rows.push({
        address: qualifiedAddress(inspection.sheetName, cellAddress(block.startCol + c, block.startRow + r)),
        before: label(previous),
        proposed: proposed === null ? null : label(proposed),
      });
    }
  }
  return { address: qualifiedAddress(inspection.sheetName, blockAddress(block)), count, rows, kind };
}

export function sameReviewedCells(approved: WriteTargetInspection, current: WriteTargetInspection): boolean {
  const expected = approved.before?.formulas;
  const actual = current.before?.formulas;
  return approved.sheetName === current.sheetName && expected !== undefined && actual !== undefined
    && expected.length === actual.length
    && expected.every((row, r) => row.length === actual[r]?.length && row.every((cell, c) =>
      cell === actual[r]?.[c] && approved.before?.values[r]?.[c] === current.before?.values[r]?.[c]));
}
