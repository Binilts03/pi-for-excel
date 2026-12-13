import assert from "node:assert/strict";
import { test } from "node:test";
import { createGetWorkbookOverviewTool } from "../src/tools/get-workbook-overview.ts";
import { executeWpsGetWorkbookOverview } from "../src/tools/wps/workbook-tools.ts";

type Grid = (string | number)[][];

async function inspect(grid: Grid, formulaCoords: [number, number][], columns = grid[0]?.length ?? 0, rows = grid.length, supportsFormulaAreas = true, range?: string) {
  const load = () => undefined;
  const readRange = (rowIndex: number, columnIndex: number, rowCount: number, columnCount: number) => ({
    load,
    formulasR1C1: Array.from({length: rowCount}, (_, r) =>
      Array.from({length: columnCount}, (_, c) => grid[rowIndex - 1 + r]?.[columnIndex - 2 + c] ?? "")),
    ...(supportsFormulaAreas ? { getSpecialCellsOrNullObject: () => ({
      isNullObject: formulaCoords.length === 0,
      areas: {load, items: formulaCoords.map(([r, c]) => ({
        rowIndex: 1 + r, columnIndex: 2 + c, rowCount: 1, columnCount: 1,
      }))},
    }) } : {}),
  });
  const context = {
    workbook: {worksheets: {getItemOrNullObject: () => ({
      name: "Model", isNullObject: false, load, getRangeByIndexes: readRange,
      getRange: () => ({load,rowIndex:3,columnIndex:2,rowCount:2,columnCount:1}),
      getUsedRangeOrNullObject: () => ({load, rowIndex: 1, columnIndex: 2, rowCount: rows, columnCount: columns, isNullObject: rows === 0}),
    })}}, sync: () => Promise.resolve(),
  };
  const previous: unknown = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", {run: <T>(fn: (input: typeof context) => Promise<T>) => fn(context)});
  try {
    return await createGetWorkbookOverviewTool().execute("read-patterns", {sheet: "Model", analysis: "formula_patterns", ...(range ? {range} : {})});
  } finally {
    if (previous === undefined) Reflect.deleteProperty(globalThis, "Excel");
    else Reflect.set(globalThis, "Excel", previous);
  }
}

void test("overview identifies copied runs and a hardcoded cell without returning its data or formula text", async () => {
  const f = '=RC[-1]*"SYNTHETIC_LITERAL"';
  const result = await inspect([[f], [f], ["=looksLikeFormula"], [f], [f]], [[0, 0], [1, 0], [3, 0], [4, 0]]);
  const text = JSON.stringify(result.content);
  assert.notEqual(result.isError, true);
  assert.match(text, /Model!C2:C3/);
  assert.match(text, /Model!C4: hardcoded value/);
  assert.doesNotMatch(text, /SYNTHETIC_LITERAL|looksLikeFormula/);
});

void test("horizontal breaks distinguish blanks from divergent formulas and ignore boundary-only differences", async () => {
  const result = await inspect([["=A", "=A", "", "=A", "=B", "=A", 99]], [[0, 0], [0, 1], [0, 3], [0, 4], [0, 5]]);
  const text = JSON.stringify(result.content);
  assert.match(text, /Model!E2: blank/);
  assert.match(text, /Model!G2: different formula/);
  assert.doesNotMatch(text, /Model!I2:/);
});

void test("a bounded scan states the exact covered range and never claims complete coverage", async () => {
  const result = await inspect([["=A"]], [[0, 0]], 120, 500);
  const text = JSON.stringify(result.content);
  assert.match(text, /Model!C2:CD251/);
  assert.match(text, /partial/i);
});

void test("unsupported formula metadata produces a tool error rather than guessing from displayed text", async () => {
  const result = await inspect([["=A"]], [[0, 0]], 1, 1, false);
  assert.equal(result.isError, true);
  assert.match(JSON.stringify(result.content), /requires ExcelApi 1\.9/);
});

void test("an intersection with conflicting row and column patterns stays unflagged", async () => {
  const result = await inspect([["", "=Col", ""], ["=Row", 12, "=Row"], ["", "=Col", ""]], [[0, 1], [1, 0], [1, 2], [2, 1]]);
  assert.doesNotMatch(JSON.stringify(result.content), /Model!D3:/);
});

void test("Excel requires a named sheet and WPS reports the option as unsupported", async () => {
  const excel = await createGetWorkbookOverviewTool().execute("missing-sheet", {analysis: "formula_patterns"});
  const wps = await executeWpsGetWorkbookOverview("wps-patterns", {sheet: "Model", analysis: "formula_patterns"});
  assert.equal(excel.isError, true);
  assert.match(JSON.stringify(excel.content), /requires a worksheet name/);
  assert.equal(wps.isError, true);
  assert.match(JSON.stringify(wps.content), /not available on WPS/);
});

void test("formula patterns can inspect a selected range rather than the sheet prefix", async () => {
  const result = await inspect([[1],[2],["=1"],["=1"]], [[2,0],[3,0]], 1, 4, true, "C4:C5");
  assert.match(JSON.stringify(result.content), /Model!C4:C5/);
  assert.doesNotMatch(JSON.stringify(result.content), /Model!C2/);
});
