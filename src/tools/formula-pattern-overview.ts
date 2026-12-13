import { Value } from "typebox/value";
import { blockAddress, excelRun, intersectBlocks, isResponsePayloadLimitMessage, qualifiedAddress } from "../excel/helpers.js";
import { readFormulaMask } from "../excel/formula-mask.js";
import { getErrorMessage } from "../utils/errors.js";
import { cellValueGridSchema } from "../utils/format.js";
import { inspectGridDataQuality } from "./grid-data-quality.js";

const MAX_COLUMNS = 80;
const MAX_CELLS = 20_000;
const MAX_FINDINGS = 24;

export async function buildInspectionOverview(
  sheetName: string,
  requestedAddress: string | undefined,
  analysis: "formula_patterns" | "data_quality",
  signal?: AbortSignal,
): Promise<string> {
  if (requestedAddress !== undefined && !/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$/iu.test(requestedAddress.trim())) {
    throw new Error("Supply one contiguous A1 range without a sheet qualifier.");
  }
  for (const budget of [MAX_CELLS, 2500, 250, 20, 1]) {
    signal?.throwIfAborted();
    try {
      return await scanWorkbook(sheetName, requestedAddress?.trim(), analysis === "data_quality", budget);
    } catch (error) {
      if (budget === 1 || !isResponsePayloadLimitMessage(getErrorMessage(error))) throw error;
    }
  }
  throw new Error("Excel could not read the requested range.");
}

async function scanWorkbook(sheetName: string, requestedAddress: string | undefined, dataQuality: boolean, budget: number): Promise<string> {
  return excelRun(async (context) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
    sheet.load("name");
    await context.sync();
    if (sheet.isNullObject) throw new Error("Worksheet not found.");
    const used = dataQuality ? null : sheet.getUsedRangeOrNullObject(true);
    used?.load("rowIndex,columnIndex,rowCount,columnCount");
    const requested = requestedAddress ? sheet.getRange(requestedAddress) : null;
    requested?.load("rowIndex,columnIndex,rowCount,columnCount");
    await context.sync();
    if (used?.isNullObject) return "No populated range on this sheet.";

    const target = used && requested ? intersectBlocks(used, requested) : (used ?? requested);
    if (!target) return "No populated used range intersects the requested range.";
    const columnCount = Math.min(MAX_COLUMNS, target.columnCount, budget);
    const rowCount = Math.min(Math.floor(budget / columnCount), target.rowCount);
    const { rowIndex, columnIndex } = target;
    const scan = { rowIndex, columnIndex, rowCount, columnCount };
    const range = sheet.getRangeByIndexes(rowIndex, columnIndex, rowCount, columnCount);
    range.load(dataQuality ? "values" : "formulasR1C1");
    const mask = await readFormulaMask(context, range, scan);
    if (!mask) throw new Error(`${dataQuality ? "Data-quality" : "Formula-pattern"} analysis requires ExcelApi 1.9 or newer.`);
    const cells: unknown = dataQuality ? range.values : range.formulasR1C1;
    if (!Value.Check(cellValueGridSchema, cells) || cells.length !== rowCount || cells.some((row) => row.length !== columnCount)) {
      throw new Error("Excel returned an invalid or incomplete inspection grid.");
    }

    const address = (r: number, c: number, rows = 1, cols = 1) =>
      qualifiedAddress(sheet.name, blockAddress({ rowIndex: rowIndex + r, columnIndex: columnIndex + c, rowCount: rows, columnCount: cols }));
    const complete = rowCount === target.rowCount && columnCount === target.columnCount;
    const coverage = complete
      ? (dataQuality ? "Complete for the requested range." : requested ? "Complete for the populated part of the requested range." : "Complete for the populated used range.")
      : budget < MAX_CELLS
        ? "Partial: Excel's payload limit reduced this scan. Cells outside it were not assessed."
        : "Partial: cells outside this scan were not assessed.";
    const remaining: string[] = [];
    if (rowCount < target.rowCount) remaining.push(blockAddress({ rowIndex: rowIndex + rowCount, columnIndex, rowCount: target.rowCount - rowCount, columnCount }));
    if (columnCount < target.columnCount) remaining.push(blockAddress({ rowIndex, columnIndex: columnIndex + columnCount, rowCount: target.rowCount, columnCount: target.columnCount - columnCount }));
    const continuation = remaining.length ? [`Continue with sheet=${JSON.stringify(sheet.name)} and each range: ${remaining.join(", ")}. Findings spanning scan boundaries were not assessed.`] : [];
    if (dataQuality) return [`Data-quality scan: ${address(0, 0, rowCount, columnCount)}. ${coverage}`, ...inspectGridDataQuality(cells, mask, address), ...continuation].join("\n");
    const formulaAt = (r: number, c: number) => {
      if (!mask[r * columnCount + c]) return null;
      const value = cells[r]?.[c];
      if (typeof value !== "string" || !value.startsWith("=")) {
        throw new Error("Excel did not return the text of a marked formula.");
      }
      return value;
    };
    const groups: string[] = [];
    const breaks = new Map<number, { expected: string; kind: string; conflict: boolean }>();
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
          if (expected === null || expected === current) continue;
          let gap = 1;
          while (gap <= 3 && i + gap < length && at(i + gap) !== expected) gap++;
          if (gap > 3 || i + gap >= length) continue;
          if (gap > 1 && (i < 2 || i + gap + 1 >= length || at(i - 2) !== expected || at(i + gap + 1) !== expected)) continue;
          for (let offset = 0; offset < gap; offset++) {
            const r = horizontal ? line : i + offset;
            const c = horizontal ? i + offset : line;
            const key = r * columnCount + c;
            const prior = breaks.get(key);
            if (prior) {
              if (prior.expected !== expected) prior.conflict = true;
            } else {
              const value = cells[r]?.[c];
              const kind = formulaAt(r, c) !== null ? "different formula" : value === "" || value === null ? "blank" : "hardcoded value";
              breaks.set(key, { expected, kind, conflict: false });
            }
          }
        }
      }
    }

    const candidates = [...breaks].filter(([, value]) => !value.conflict);
    return [
      `Formula-pattern scan: ${address(0, 0, rowCount, columnCount)}. ${coverage}`,
      `Repeated runs (showing ${groups.length} of ${groupCount}):`,
      ...groups.map((group) => `- ${group}`),
      `Possible interruptions (showing ${Math.min(MAX_FINDINGS, candidates.length)} of ${candidates.length}; not verified errors):`,
      ...candidates.slice(0, MAX_FINDINGS).map(([cell, info]) => `- ${address(Math.floor(cell / columnCount), cell % columnCount)}: ${info.kind}`),
      ...continuation,
    ].join("\n");
  });
}
