import { cellAddress, qualifiedAddress } from "../../excel/helpers.js";
import { blockAddress, type SentCell, type SentGrid, type WriteBlock, type WriteTargetInspection } from "./range-write.js";

type ReviewCellKind = "blank" | "clear" | "formula" | "ambiguous" | "literal" | "text" | "number" | "boolean" | "relative" | "unknown";

export interface ReviewCell {
  text: string;
  kind: ReviewCellKind;
}

export interface CellWriteReview {
  address: string;
  count: number;
  rows: Array<{ address: string; before: ReviewCell; proposed: ReviewCell }>;
  kind: "write" | "fill";
}

type ReviewSnapshot = NonNullable<WriteTargetInspection["before"]> & { formulaMask?: Uint8Array };

function beforeCell(state: ReviewSnapshot | null, row: number, col: number, index: number): ReviewCell {
  const formula = state?.formulas[row]?.[col];
  const value = state?.values[row]?.[col];
  if (formula === undefined || value === undefined) return { text: "", kind: "unknown" };
  if (typeof formula === "string" && formula.startsWith("=")) {
    const presence = state?.formulaMask?.[index];
    if (presence === 1 || (presence === undefined && formula !== value)) return { text: formula, kind: "formula" };
    if (presence === undefined) return { text: formula, kind: "ambiguous" };
  }
  if (value === null || value === "") return { text: "", kind: "blank" };
  if (typeof value === "string") return { text: value, kind: "text" };
  return { text: String(value), kind: typeof value === "number" ? "number" : "boolean" };
}

function proposedCell(cell: Exclude<SentCell, { kind: "skip" }>, relativeFill: boolean): ReviewCell {
  if (relativeFill) return { text: "", kind: "relative" };
  switch (cell.kind) {
    case "formula": return { text: cell.formula, kind: "formula" };
    case "text": return { text: cell.text, kind: cell.literal ? "literal" : "text" };
    case "empty": return { text: "", kind: "clear" };
    default: return { text: String(cell.value), kind: cell.kind };
  }
}

export function buildCellWriteReview(
  inspection: WriteTargetInspection,
  block: WriteBlock,
  sent: SentGrid,
  kind: CellWriteReview["kind"],
): CellWriteReview {
  const rows: CellWriteReview["rows"] = [];
  for (let r = 0; r < block.rowCount; r++) {
    for (let c = 0; c < block.columnCount; c++) {
      const cell = sent(r, c);
      if (cell.kind === "skip") continue;
      rows.push({
        address: qualifiedAddress(inspection.sheetName, cellAddress(block.startCol + c, block.startRow + r)),
        before: beforeCell(inspection.before, r, c, r * block.columnCount + c),
        proposed: proposedCell(cell, kind === "fill" && (r !== 0 || c !== 0)),
      });
    }
  }
  return { address: qualifiedAddress(inspection.sheetName, blockAddress(block)), count: rows.length, rows, kind };
}

export function sameReviewedCells(approved: WriteTargetInspection, current: WriteTargetInspection): boolean {
  const expected: ReviewSnapshot | null = approved.before;
  const actual: ReviewSnapshot | null = current.before;
  return Boolean(approved.sheetId) && approved.sheetId === current.sheetId
    && approved.sheetName === current.sheetName && expected !== null && actual !== null
    && expected.formulas.length === actual.formulas.length
    && expected.formulas.every((row, r) => row.length === actual.formulas[r]?.length && row.every((cell, c) =>
      cell === actual.formulas[r]?.[c] && expected.values[r]?.[c] === actual.values[r]?.[c]
      && expected.formulaMask?.[r * row.length + c] === actual.formulaMask?.[r * row.length + c]));
}
