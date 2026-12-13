import { Value } from "typebox/value";
import { blockAddress, excelRun, intersectBlocks, qualifiedAddress } from "../excel/helpers.js";
import { cellValueGridSchema } from "../utils/format.js";

const MAX_COLUMNS = 80;
const MAX_CELLS = 20_000;
const MAX_FINDINGS = 24;

export async function buildFormulaPatternOverview(sheetName: string): Promise<string> {
  return excelRun(async (context) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
    sheet.load("name");
    await context.sync();
    if (sheet.isNullObject) throw new Error("Worksheet not found.");
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load("rowIndex,columnIndex,rowCount,columnCount");
    await context.sync();
    if (used.isNullObject) return "No populated range on this sheet.";

    const columnCount = Math.min(MAX_COLUMNS, used.columnCount);
    const rowCount = Math.min(Math.floor(MAX_CELLS / columnCount), used.rowCount);
    const { rowIndex, columnIndex } = used;
    const scan = { rowIndex, columnIndex, rowCount, columnCount };
    const range = sheet.getRangeByIndexes(rowIndex, columnIndex, rowCount, columnCount);
    if (typeof range.getSpecialCellsOrNullObject !== "function") {
      throw new Error("Formula-pattern analysis requires ExcelApi 1.9 or newer.");
    }
    range.load("formulasR1C1");
    const formulas = range.getSpecialCellsOrNullObject("Formulas");
    await context.sync();
    const cells = Value.Parse(cellValueGridSchema, range.formulasR1C1);
    if (cells.length !== rowCount || cells.some((row) => row.length !== columnCount)) {
      throw new Error("Excel returned an incomplete formula grid.");
    }

    const mask = new Uint8Array(rowCount * columnCount);
    if (!formulas.isNullObject) {
      formulas.areas.load("items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
      await context.sync();
      for (const area of formulas.areas.items) {
        const block = intersectBlocks(scan, area);
        if (!block) continue;
        for (let r = block.rowIndex - rowIndex; r < block.rowIndex - rowIndex + block.rowCount; r++) {
          const start = r * columnCount + block.columnIndex - columnIndex;
          mask.fill(1, start, start + block.columnCount);
        }
      }
    }

    const address = (r: number, c: number, rows = 1, cols = 1) =>
      qualifiedAddress(sheet.name, blockAddress({ rowIndex: rowIndex + r, columnIndex: columnIndex + c, rowCount: rows, columnCount: cols }));
    const formulaAt = (r: number, c: number) => {
      if (!mask[r * columnCount + c]) return null;
      const value = cells[r]?.[c];
      if (typeof value !== "string" || !value.startsWith("=")) {
        throw new Error("Excel did not return the text of a marked formula.");
      }
      return value;
    };
    const groups: string[] = [];
    const breaks = new Map<string, { expected: string; kind: string; conflict: boolean }>();
    let groupCount = 0;

    for (const horizontal of [false, true]) {
      const lineCount = horizontal ? rowCount : columnCount;
      const length = horizontal ? columnCount : rowCount;
      for (let line = 0; line < lineCount; line++) {
        const at = (i: number) => formulaAt(horizontal ? line : i, horizontal ? i : line);
        let runStart = 0;
        let runFormula: string | null = null;
        for (let i = 0; i <= length; i++) {
          const current = i < length ? at(i) : null;
          if (current !== runFormula) {
            const size = i - runStart;
            if (runFormula !== null && size > 1) {
              groupCount++;
              if (groups.length < MAX_FINDINGS) {
                groups.push(address(horizontal ? line : runStart, horizontal ? runStart : line, horizontal ? 1 : size, horizontal ? size : 1));
              }
            }
            runStart = i;
            runFormula = current;
          }
          if (i === 0 || i >= length - 1) continue;
          const expected = at(i - 1);
          if (expected === null || expected === current || expected !== at(i + 1)) continue;
          const r = horizontal ? line : i;
          const c = horizontal ? i : line;
          const key = address(r, c);
          const prior = breaks.get(key);
          if (prior) {
            if (prior.expected !== expected) prior.conflict = true;
          } else {
            const value = cells[r]?.[c];
            const kind = current !== null ? "different formula" : value === "" || value === null ? "blank" : "hardcoded value";
            breaks.set(key, { expected, kind, conflict: false });
          }
        }
      }
    }

    const candidates = [...breaks].filter(([, value]) => !value.conflict);
    const coverage = rowCount === used.rowCount && columnCount === used.columnCount
      ? "Complete for the populated used range."
      : "Partial: cells outside this scan were not assessed.";
    return [
      `Formula-pattern scan: ${address(0, 0, rowCount, columnCount)}. ${coverage}`,
      `Repeated runs (showing ${groups.length} of ${groupCount}):`,
      ...groups.map((group) => `- ${group}`),
      `Possible interruptions (showing ${Math.min(MAX_FINDINGS, candidates.length)} of ${candidates.length}; not verified errors):`,
      ...candidates.slice(0, MAX_FINDINGS).map(([cell, info]) => `- ${cell}: ${info.kind}`),
    ].join("\n");
  });
}
