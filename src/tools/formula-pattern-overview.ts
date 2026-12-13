import { Value } from "typebox/value";
import { blockAddress, excelRun, intersectBlocks, isResponsePayloadLimitMessage, qualifiedAddress, type CellBlock } from "../excel/helpers.js";
import { readFormulaMask } from "../excel/formula-mask.js";
import { getErrorMessage } from "../utils/errors.js";
import { cellValueGridSchema } from "../utils/format.js";
import { inspectGridDataQuality } from "./grid-data-quality.js";

const MAX_COLUMNS = 80;
const MAX_CELLS = 20_000;
const MAX_FINDINGS = 24;
const MAX_GAP = 3;
const LOOKAROUND = MAX_GAP + 1;
const A1_RANGE = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$/iu;

function sliceAxis(start: number, count: number, scopeStart: number, scopeCount: number, budget: number, overlap: number) {
  const scopeEnd = scopeStart + scopeCount;
  const margin = Math.min(overlap, Math.floor((budget - 1) / 2));
  const before = Math.min(margin, start - scopeStart);
  const after = Math.min(margin, scopeEnd - start - count);
  const coreCount = before + count + after <= budget ? count : budget - before - margin;
  const readAfter = Math.min(margin, scopeEnd - start - coreCount);
  return {
    coreCount, readStart: start - before, readCount: before + coreCount + readAfter,
    limited: before < Math.min(overlap, start - scopeStart) || readAfter < Math.min(overlap, scopeEnd - start - coreCount),
  };
}

function inspectionPage(target: CellBlock, scope: CellBlock, budget: number, overlap: number) {
  const rowReserve = Math.min(budget, scope.rowCount, 2 * overlap + 1);
  const columns = sliceAxis(target.columnIndex, target.columnCount, scope.columnIndex, scope.columnCount, Math.min(MAX_COLUMNS, Math.floor(budget / rowReserve)), overlap);
  const rows = sliceAxis(target.rowIndex, target.rowCount, scope.rowIndex, scope.rowCount, Math.floor(budget / columns.readCount), overlap);
  return {
    scan: { rowIndex: target.rowIndex, columnIndex: target.columnIndex, rowCount: rows.coreCount, columnCount: columns.coreCount },
    read: { rowIndex: rows.readStart, columnIndex: columns.readStart, rowCount: rows.readCount, columnCount: columns.readCount },
    contextLimited: rows.limited || columns.limited,
  };
}

export async function buildInspectionOverview(
  sheetName: string,
  requestedAddress: string | undefined,
  analysis: "formula_patterns" | "data_quality",
  signal?: AbortSignal,
  scanScope?: string,
): Promise<string> {
  if ([requestedAddress, scanScope].some(range => range !== undefined && !A1_RANGE.test(range.trim()))) {
    throw new Error("Supply one contiguous A1 range without a sheet qualifier for each range.");
  }
  if (scanScope !== undefined && requestedAddress === undefined) throw new Error("scan_scope requires a continuation range.");
  for (const budget of [MAX_CELLS, 2500, 250, 20, 1]) {
    signal?.throwIfAborted();
    try {
      return await scanWorkbook(sheetName, requestedAddress?.trim(), analysis === "data_quality", budget, scanScope?.trim());
    } catch (error) {
      if (budget === 1 || !isResponsePayloadLimitMessage(getErrorMessage(error))) throw error;
    }
  }
  throw new Error("Excel could not read the requested range.");
}

async function scanWorkbook(sheetName: string, requestedAddress: string | undefined, dataQuality: boolean, budget: number, scopeAddress?: string): Promise<string> {
  return excelRun(async (context) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
    sheet.load("name");
    await context.sync();
    if (sheet.isNullObject) throw new Error("Worksheet not found.");
    const used = dataQuality || scopeAddress ? null : sheet.getUsedRangeOrNullObject(true);
    used?.load("rowIndex,columnIndex,rowCount,columnCount");
    const requested = requestedAddress ? sheet.getRange(requestedAddress) : null;
    requested?.load("rowIndex,columnIndex,rowCount,columnCount");
    const original = scopeAddress ? sheet.getRange(scopeAddress) : null;
    original?.load("rowIndex,columnIndex,rowCount,columnCount");
    await context.sync();
    if (used?.isNullObject) return "No populated range on this sheet.";

    const target = used && requested ? intersectBlocks(used, requested) : (used ?? requested);
    if (!target) return "No populated used range intersects the requested range.";
    const scope = original ?? target;
    const enclosed = intersectBlocks(scope, target);
    if (!enclosed || enclosed.rowCount !== target.rowCount || enclosed.columnCount !== target.columnCount) {
      throw new Error("The continuation range must be inside scan_scope.");
    }
    const { scan, read, contextLimited } = inspectionPage(target, scope, budget, dataQuality ? 0 : LOOKAROUND);
    const { rowIndex, columnIndex, rowCount, columnCount } = scan;
    const range = sheet.getRangeByIndexes(read.rowIndex, read.columnIndex, read.rowCount, read.columnCount);
    range.load(dataQuality ? "values" : "formulasR1C1");
    const mask = await readFormulaMask(context, range, read);
    if (!mask) throw new Error(`${dataQuality ? "Data-quality" : "Formula-pattern"} analysis requires ExcelApi 1.9 or newer.`);
    const cells: unknown = dataQuality ? range.values : range.formulasR1C1;
    if (!Value.Check(cellValueGridSchema, cells) || cells.length !== read.rowCount || cells.some((row) => row.length !== read.columnCount)) {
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
    const continuation = remaining.length
      ? [`Continue with sheet=${JSON.stringify(sheet.name)}, scan_scope=${JSON.stringify(blockAddress(scope))}, and each range: ${remaining.join(", ")}.`] : [];
    if (dataQuality) {
      const fullWidth = scan.columnIndex === scope.columnIndex && columnCount === scope.columnCount;
      return [`Data-quality scan: ${address(0, 0, rowCount, columnCount)}. ${coverage}`, ...inspectGridDataQuality(cells, mask, address, fullWidth), ...continuation].join("\n");
    }
    const rowOffset = rowIndex - read.rowIndex;
    const columnOffset = columnIndex - read.columnIndex;
    const formulaAt = (r: number, c: number) => {
      const row = r + rowOffset;
      const column = c + columnOffset;
      if (row < 0 || row >= read.rowCount || column < 0 || column >= read.columnCount || !mask[row * read.columnCount + column]) return null;
      const value = cells[row]?.[column];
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
        for (let i = 1 - MAX_GAP; i <= length; i++) {
          const current = at(i);
          const inCore = i >= 0 && i < length;
          const runValue = inCore ? current : null;
          if (i >= 0 && runValue !== runFormula) {
            const size = i - runStart;
            if (runFormula !== null && size > 1) {
              groupCount++;
              if (groups.length < MAX_FINDINGS) {
                groups.push(address(horizontal ? line : runStart, horizontal ? runStart : line, horizontal ? 1 : size, horizontal ? size : 1));
              }
            }
            runStart = i;
            runFormula = runValue;
          }
          if (i === length) continue;
          const expected = at(i - 1);
          if (expected === null || expected === current) continue;
          let gap = 1;
          while (gap <= MAX_GAP && at(i + gap) !== expected) gap++;
          if (gap > MAX_GAP) continue;
          if (gap > 1 && (at(i - 2) !== expected || at(i + gap + 1) !== expected)) continue;
          for (let offset = 0; offset < gap; offset++) {
            if (i + offset < 0 || i + offset >= length) continue;
            const r = horizontal ? line : i + offset;
            const c = horizontal ? i + offset : line;
            const key = r * columnCount + c;
            const prior = breaks.get(key);
            if (prior) {
              if (prior.expected !== expected) prior.conflict = true;
            } else {
              const value = cells[r + rowOffset]?.[c + columnOffset];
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
      ...(contextLimited ? ["Excel’s payload limit restricted neighboring evidence; some page-edge interruptions may not be assessed."] : []),
      ...continuation,
    ].join("\n");
  });
}
