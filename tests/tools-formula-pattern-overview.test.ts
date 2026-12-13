import assert from "node:assert/strict";
import { test } from "node:test";
import { createGetWorkbookOverviewTool } from "../src/tools/get-workbook-overview.ts";
import { executeWpsGetWorkbookOverview } from "../src/tools/wps/workbook-tools.ts";

type Grid = (string | number | boolean)[][];

interface InspectionFixture {
  analysis?: "formula_patterns" | "data_quality";
  requested?: { rowIndex: number; columnIndex: number; rowCount: number; columnCount: number };
  scope?: string;
  ranges?: Record<string, { rowIndex: number; columnIndex: number; rowCount: number; columnCount: number }>;
  payloadCells?: number;
}

async function inspect(grid: Grid, formulaCoords: [number, number][], columns = grid[0]?.length ?? 0, rows = grid.length, supportsFormulaAreas = true, range?: string, options: InspectionFixture = {}) {
  const load = () => undefined;
  const values = (rowIndex: number, columnIndex: number, rowCount: number, columnCount: number) =>
    Array.from({ length: rowCount }, (_, r) =>
      Array.from({ length: columnCount }, (_, c) => grid[rowIndex - 1 + r]?.[columnIndex - 2 + c] ?? ""));
  const readRange = (rowIndex: number, columnIndex: number, rowCount: number, columnCount: number) => ({
    load: () => {
      if (options.payloadCells !== undefined && rowCount * columnCount > options.payloadCells) {
        throw new Error("ResponsePayloadSizeLimitExceeded");
      }
    },
    values: values(rowIndex, columnIndex, rowCount, columnCount),
    formulasR1C1: options.analysis === "data_quality" ? undefined : values(rowIndex, columnIndex, rowCount, columnCount),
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
      getRange: (address: string) => ({ load, ...(options.ranges?.[address] ?? options.requested ?? {rowIndex:3,columnIndex:2,rowCount:2,columnCount:1}) }),
      getUsedRangeOrNullObject: () => ({load, rowIndex: 1, columnIndex: 2, rowCount: rows, columnCount: columns, isNullObject: rows === 0}),
    })}}, sync: () => Promise.resolve(),
  };
  const previous: unknown = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", {run: <T>(fn: (input: typeof context) => Promise<T>) => fn(context)});
  try {
    return await createGetWorkbookOverviewTool().execute("read-patterns", {sheet: "Model", analysis: options.analysis ?? "formula_patterns", ...(range ? {range} : {}), ...(options.scope ? { scan_scope: options.scope } : {})});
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
  assert.match(text, /Model!C2:BZ247/);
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

void test("formula patterns identify short multi-cell interruptions with repeated anchors", async () => {
  const f = "=RC[-1]*2";
  const result = await inspect([[f], [f], [""], [42], [f], [f]], [[0,0],[1,0],[4,0],[5,0]]);
  assert.match(JSON.stringify(result.content), /Model!C4: blank/);
  assert.match(JSON.stringify(result.content), /Model!C5: hardcoded value/);
});

void test("partial formula scan supplies disjoint continuation rectangles", async () => {
  const result = await inspect([["=A"]], [[0,0]], 120, 500);
  const text = JSON.stringify(result.content);
  assert.match(text, /C248:BZ501/);
  assert.match(text, /CA2:DR501/);
});

void test("data quality refuses missing explicit range and unsupported WPS host", async () => {
  const excel = await createGetWorkbookOverviewTool().execute("missing-range", {sheet: "Model", analysis: "data_quality"});
  const wps = await executeWpsGetWorkbookOverview("wps-data-quality", {sheet: "Model", range: "A1:B2", analysis: "data_quality"});
  assert.equal(excel.isError, true);
  assert.match(JSON.stringify(excel.content), /explicit range/);
  assert.equal(wps.isError, true);
  assert.match(JSON.stringify(wps.content), /not available on WPS/);
});

void test("data quality reads literal values, skips formula cells, and includes requested blanks outside the used range", async () => {
  const result = await inspect([["  PRIVATE  ", "0040"], ["  PRIVATE  ", "0040"], [5, "=looksLikeFormula"]], [[2, 0]], 2, 3, true, "C2:D5", {
    analysis: "data_quality",
    requested: { rowIndex: 1, columnIndex: 2, rowCount: 4, columnCount: 2 },
  });
  assert.notEqual(result.isError, true);
  const text = JSON.stringify(result.content);
  assert.match(text, /Model!C2:D5/);
  assert.match(text, /blank: 2/);
  assert.match(text, /duplicate literal row: 1/);
  assert.match(text, /numeric-looking text: 2/);
  assert.doesNotMatch(text, /PRIVATE|0040|looksLikeFormula/);
});

void test("a native payload limit shrinks the scan and offers the exact remaining cells", async () => {
  const result = await inspect([], [], 120, 500, true, undefined, { payloadCells: 2600 });
  assert.notEqual(result.isError, true);
  const text = JSON.stringify(result.content);
  assert.match(text, /Model!C2:BZ28/);
  assert.match(text, /C29:BZ501/);
  assert.match(text, /CA2:DR501/);
  assert.match(text, /payload limit/i);
});

void test("explicit data-quality scope rejects multi-area selections before reading", async () => {
  const result = await inspect([], [], 0, 0, true, "A1:B2,D1", { analysis: "data_quality" });
  assert.equal(result.isError, true);
  assert.match(JSON.stringify(result.content), /one contiguous A1 range/);
});

void test("stress: maximum-size formula scans keep true interruption counts with bounded samples", async () => {
  const width = 80;
  const height = 250;
  const firstGap = 40;
  const secondGap = 100;
  const f = "=RC[-1]*2";
  for (let trial = 0; trial < 25; trial++) {
    const gap = 1 + trial % 3;
    const grid = Array.from({ length: height }, (_, row) =>
      Array.from({ length: width }, () => row >= firstGap && row < firstGap + gap
        || row >= secondGap && row < secondGap + gap ? "" : f));
    const coords: [number, number][] = [];
    for (let row = 0; row < height; row++) {
      if (grid[row]?.[0] !== f) continue;
      for (let col = 0; col < width; col++) coords.push([row, col]);
    }
    const result = await inspect(grid, coords, width, height);
    const text = JSON.stringify(result.content);
    assert.notEqual(result.isError, true);
    assert.match(text, new RegExp(`showing 24 of ${width * gap * 2}; not verified errors`, "u"));
    assert.match(text, /Complete for the populated used range/u);
    assert.ok(text.length < 4000);
    assert.ok(!text.includes(f));
  }
});


void test("boxed continuation uses neighboring formulas without reporting another page's cells", async () => {
  const f = "=RC[-1]*2";
  const grid = [[f], [f], [""], [42], [f], [f]];
  const formulas: [number, number][] = [[0, 0], [1, 0], [4, 0], [5, 0]];
  const options = {
    scope: "C2:C7",
    ranges: {
      "C2:C7": { rowIndex: 1, columnIndex: 2, rowCount: 6, columnCount: 1 },
      "C2:C4": { rowIndex: 1, columnIndex: 2, rowCount: 3, columnCount: 1 },
      "C5:C7": { rowIndex: 4, columnIndex: 2, rowCount: 3, columnCount: 1 },
      "C7:C8": { rowIndex: 6, columnIndex: 2, rowCount: 2, columnCount: 1 },
    },
  };
  const first = JSON.stringify((await inspect(grid, formulas, 1, 6, true, "C2:C4", options)).content);
  const last = JSON.stringify((await inspect(grid, formulas, 1, 6, true, "C5:C7", options)).content);
  assert.match(first, /Model!C4: blank/u);
  assert.doesNotMatch(first, /Model!C5: hardcoded value/u);
  assert.match(last, /Model!C5: hardcoded value/u);
  assert.doesNotMatch(last, /Model!C4: blank/u);
  const outside = await inspect(grid, formulas, 1, 6, true, "C7:C8", options);
  assert.equal(outside.isError, true);
  assert.match(JSON.stringify(outside.content), /inside scan_scope/u);
});

void test("column fragments do not claim full-row duplicates on first or continuation pages", async () => {
  const rows = [Array.from({ length: 81 }, () => "same"), Array.from({ length: 81 }, () => "same")];
  const ranges = {
    "C2:CE3": { rowIndex: 1, columnIndex: 2, rowCount: 2, columnCount: 81 },
    "CE2:CE3": { rowIndex: 1, columnIndex: 82, rowCount: 2, columnCount: 1 },
  };
  const first = JSON.stringify((await inspect(rows, [], 81, 2, true, "C2:CE3", { analysis: "data_quality", ranges })).content);
  const continuation = JSON.stringify((await inspect(rows, [], 81, 2, true, "CE2:CE3", { analysis: "data_quality", scope: "C2:CE3", ranges })).content);
  for (const result of [first, continuation]) {
    assert.doesNotMatch(result, /duplicate literal row: 1/u);
    assert.match(result, /Skipped because this page does not cover all columns in the original scope/u);
  }
  assert.match(first, /scan_scope=.*C2:CE3/u);
});


void test("horizontal three-cell boundary gaps are reported once per cell", async () => {
  const f = "=R[-1]C";
  const grid = [[f, f, "", 42, "", f, f]];
  const formulas: [number, number][] = [[0, 0], [0, 1], [0, 5], [0, 6]];
  const options = {
    scope: "C2:I2",
    ranges: {
      "C2:I2": { rowIndex: 1, columnIndex: 2, rowCount: 1, columnCount: 7 },
      "C2:F2": { rowIndex: 1, columnIndex: 2, rowCount: 1, columnCount: 4 },
      "G2:I2": { rowIndex: 1, columnIndex: 6, rowCount: 1, columnCount: 3 },
    },
  };
  const first = JSON.stringify((await inspect(grid, formulas, 7, 1, true, "C2:F2", options)).content);
  const last = JSON.stringify((await inspect(grid, formulas, 7, 1, true, "G2:I2", options)).content);
  assert.match(first, /Model!E2: blank/u);
  assert.match(first, /Model!F2: hardcoded value/u);
  assert.doesNotMatch(first, /Model!G2: blank/u);
  assert.match(last, /Model!G2: blank/u);
  assert.doesNotMatch(last, /Model![EF]2: (blank|hardcoded value)/u);
});
