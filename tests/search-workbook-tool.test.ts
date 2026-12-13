import assert from "node:assert/strict";
import { test } from "node:test";

import { createConvertToLlm } from "../src/messages/convert-to-llm.ts";
import { parseCell, parseRangeRef } from "../src/excel/helpers.ts";
import { createSearchWorkbookTool } from "../src/tools/search-workbook.ts";
import { decodeToolDetailsOfKind } from "../src/tools/tool-details.ts";

interface SearchSheetFixture {
  name: string;
  visibility?: "Visible" | "Hidden";
  address: string;
  values: unknown[][];
  formulas?: unknown[][];
  maxCellsPerLoad?: number;
  maxFormulaCellsPerLoad?: number;
  formulaColumns?: number[];
}

function firstText(result: { content: Array<{ type: string; text?: string }> }): string {
  const block = result.content[0];
  if (!block || block.type !== "text" || typeof block.text !== "string") {
    throw new Error("Expected a text tool result.");
  }
  return block.text;
}

async function withSearchWorkbook<T>(
  fixtures: SearchSheetFixture[],
  action: () => Promise<T>,
): Promise<T> {
  const sheets = fixtures.map((fixture) => {
    const [startCell = "A1"] = parseRangeRef(fixture.address).address.split(":");
    const start = parseCell(startCell);
    const formulas = fixture.formulas ?? fixture.values.map((row) => row.map(() => ""));
    const columnCount = Math.max(...fixture.values.map((row) => row.length));
    return {
      name: fixture.name,
      visibility: fixture.visibility ?? "Visible",
      getUsedRangeOrNullObject: () => ({
        isNullObject: false,
        rowIndex: start.row - 1,
        columnIndex: start.col,
        rowCount: fixture.values.length,
        columnCount,
        load: (_properties: string) => undefined,
      }),
      getRange: (address: string) => {
        const [a = "A1", b = a] = address.split(":");
        const first = parseCell(a);
        const end = parseCell(b);
        return { rowIndex: first.row - 1, columnIndex: first.col, rowCount: end.row - first.row + 1, columnCount: end.col - first.col + 1, load() {} };
      },
      getRangeByIndexes: (rowIndex: number, firstCol: number, rowCount: number, chunkColumns: number) => {
        const from = rowIndex - (start.row - 1);
        if (fixture.maxCellsPerLoad !== undefined && rowCount * chunkColumns > fixture.maxCellsPerLoad) {
          const error = new Error("The response payload size has exceeded the limit.");
          return {
            load: (_properties: string) => { pendingError = error; },
            get values(): never { throw error; },
            get formulas(): never { throw error; },
          };
        }
        const offset = firstCol - start.col;
        const formulaRows = formulas.slice(from, from + rowCount);
        const slice = <T>(rows: T[][]): T[][] => offset === 0 && chunkColumns === columnCount
          ? rows : rows.map((row) => row.slice(offset, offset + chunkColumns));
        return {
          values: slice(fixture.values.slice(from, from + rowCount)),
          formulas: slice(formulaRows),
          load: (properties: string) => {
            if (properties === "formulas" && rowCount * chunkColumns > (fixture.maxFormulaCellsPerLoad ?? Infinity)) {
              pendingError = new Error("The response payload size has exceeded the limit.");
            }
          },
          getSpecialCellsOrNullObject: () => {
            const items = formulaRows.flatMap((line, r) => line.flatMap((value, c) =>
              typeof value === "string" && value.startsWith("=") && (!fixture.formulaColumns || fixture.formulaColumns.includes(c))
                ? [{rowIndex: rowIndex + r, columnIndex: start.col + c, rowCount: 1, columnCount: 1}] : []));
            return {isNullObject: items.length === 0, areas: {load() {}, items}};
          },
        };
      },
    };
  });

  let pendingError: Error | undefined;
  const context = {
    workbook: {
      worksheets: {
        items: sheets,
        load: (_properties: string) => undefined,
      },
    },
    sync: () => {
      const error = pendingError;
      pendingError = undefined;
      return error ? Promise.reject(error) : Promise.resolve();
    },
  };

  const hadExcel = Reflect.has(globalThis, "Excel");
  const previousExcel = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", {
    run: <TResult>(callback: (host: unknown) => Promise<TResult>): Promise<TResult> => callback(context),
  });

  try {
    return await action();
  } finally {
    if (hadExcel) Reflect.set(globalThis, "Excel", previousExcel);
    else Reflect.deleteProperty(globalThis, "Excel");
  }
}

void test("search finds values on a worksheet whose quoted name contains an exclamation mark", async () => {
  const result = await withSearchWorkbook([
    {
      name: "Q1!Ops",
      address: "'Q1!Ops'!B2:C3",
      values: [["Owner", "Status"], ["Alice", "Ready"]],
    },
  ], () => createSearchWorkbookTool().execute("search-quoted-sheet", {
    query: "ready",
    sheet: "Q1!Ops",
  }));

  assert.match(firstText(result), /\*\*'Q1!Ops'!C3\*\*: Ready/u);
});

void test("search reports a limit only when another matching cell exists", async () => {
  const exactPage = await withSearchWorkbook([
    {
      name: "Data",
      address: "Data!A1:A2",
      values: [["match one"], ["match two"]],
    },
  ], () => createSearchWorkbookTool().execute("search-exact-page", {
    query: "match",
    max_results: 2,
  }));

  assert.doesNotMatch(firstText(exactPage), /limit reached/u);

  const truncatedPage = await withSearchWorkbook([
    {
      name: "Data",
      address: "Data!A1:A3",
      values: [["match one"], ["match two"], ["match three"]],
    },
  ], () => createSearchWorkbookTool().execute("search-truncated-page", {
    query: "match",
    max_results: 2,
  }));

  assert.match(firstText(truncatedPage), /2 match\(es\).*limit reached/u);
  assert.doesNotMatch(firstText(truncatedPage), /match three/u);
});

void test("formula search matches formulas rather than string constants", async () => {
  const result = await withSearchWorkbook([
    {
      name: "Data",
      address: "Data!A1:B1",
      values: [["Ready", 30]],
      formulas: [["Ready", "=SUM(B2:B3)"]],
    },
  ], () => createSearchWorkbookTool().execute("search-formulas", {
    query: "Ready|SUM",
    search_formulas: true,
    use_regex: true,
  }));

  const text = firstText(result);
  assert.match(text, /\*\*Data!B1\*\*: 30 ← =SUM\(B2:B3\)/u);
  assert.doesNotMatch(text, /Data!A1/u);
});

void test("search skips hidden worksheets unless one is explicitly requested", async () => {
  const fixtures: SearchSheetFixture[] = [
    { name: "Visible", address: "Visible!A1", values: [["ordinary"]] },
    { name: "Hidden", visibility: "Hidden", address: "Hidden!A1", values: [["needle"]] },
  ];

  const defaultResult = await withSearchWorkbook(fixtures, () => createSearchWorkbookTool().execute(
    "search-visible-sheets",
    { query: "needle" },
  ));
  assert.match(firstText(defaultResult), /^No matches/u);

  const targetedResult = await withSearchWorkbook(fixtures, () => createSearchWorkbookTool().execute(
    "search-hidden-sheet",
    { query: "needle", sheet: "Hidden" },
  ));
  assert.match(firstText(targetedResult), /\*\*Hidden!A1\*\*: needle/u);
});

void test("search context shows surrounding rows and escapes table separators", async () => {
  const result = await withSearchWorkbook([
    {
      name: "Data",
      address: "Data!B4:C6",
      values: [["before", 1], ["target\\|value", 2], ["after", 3]],
    },
  ], () => createSearchWorkbookTool().execute("search-with-context", {
    query: "target",
    context_rows: 1,
  }));

  const text = firstText(result);
  assert.match(text, /\| 4 \| before \| 1 \|/u);
  assert.ok(text.includes(`| 5 | target${"\\".repeat(3)}|value | 2 | ◀`));
  assert.match(text, /\| 6 \| after \| 3 \|/u);
});

void test("search returns an early match without traversing every loaded cell during validation", async () => {
  let cellReads = 0;
  const row = new Array<string>(1_000);
  for (let column = 0; column < row.length; column += 1) {
    Object.defineProperty(row, column, {
      configurable: true,
      enumerable: true,
      get: () => {
        cellReads += 1;
        return column < 2 ? "needle" : "";
      },
    });
  }

  const values = Array.from({ length: 1_000 }, () => row);
  const formulaRow = Array.from({ length: 1_000 }, () => "");
  const formulas = Array.from({ length: 1_000 }, () => formulaRow);

  await withSearchWorkbook([
    {
      name: "Large",
      address: "Large!A1:ALL1000",
      values,
      formulas,
    },
  ], async () => {
    const result = await createSearchWorkbookTool().execute("search-large-grid", {
      query: "needle",
      max_results: 1,
    });

    assert.match(firstText(result), /1 match\(es\).*limit reached/u);
    assert.ok(cellReads < 10, `Search read ${cellReads} cells before returning the first result.`);
  });
});

void test("search finds a match at the end of a sheet too large to load at once", async () => {
  const values: unknown[][] = Array.from({ length: 30_000 }, (_, index) => [index + 1, `row ${index + 1}`]);
  values.push([30_001, "needle at the end"]);

  const result = await withSearchWorkbook([
    { name: "Small", address: "Small!A1:A2", values: [["alpha"], ["beta"]] },
    { name: "Big", address: "Big!A1:B30001", values, maxCellsPerLoad: 50_000 },
  ], () => createSearchWorkbookTool().execute("search-big-sheet", { query: "needle", context_rows: 1 }));

  const text = firstText(result);
  assert.match(text, /\*\*Big!B30001\*\*: needle at the end/u);
  assert.match(text, /\| 30000 \| 30000 \| row 30000 \|/u);
});

void test("search names the existing sheets when the requested sheet does not exist", async () => {
  const result = await withSearchWorkbook([
    { name: "Data", address: "Data!A1", values: [["x"]] },
  ], () => createSearchWorkbookTool().execute("search-missing-sheet", { query: "x", sheet: "Dta" }));

  assert.match(firstText(result), /Sheet "Dta" not found\. Sheets in this workbook: "Data"/u);
});

void test("search sends clipped context text to the model and keeps a bounded full value for the preview", async () => {
  const value = "Synthetic invoice narrative with its complete multiline value\nsecond line";
  const result = await withSearchWorkbook([{name: "Data", address: "Data!B4:D5", values: [
    [0, "match", value], [false, "", ""],
  ]}], () => createSearchWorkbookTool().execute("inspect-context", {query: "match", context_rows: 1}));

  assert.doesNotMatch(firstText(result), /complete multiline value/);
  const details = decodeToolDetailsOfKind(result.details, "search_workbook");
  const converted = createConvertToLlm()([{
    role: "toolResult", toolCallId: "search", toolName: "search_workbook", timestamp: 1,
    content: result.content, details, isError: false,
  }]);
  assert.doesNotMatch(JSON.stringify(converted), /complete multiline value|"previews"/);
  assert.deepEqual(details?.previews[0], {
    sheet: "Data", firstCol: 1, firstRow: 4, matchRow: 0, matchCol: 1, rows: [
      [{text: "0"}, {text: "match"}, {text: "Synthetic invoice na…", full: value}],
      [{text: "false"}, {text: ""}, {text: ""}],
    ],
  });
});


void test("search keeps the preview budget bounded and preserves clipped text when full snapshots do not fit", async () => {
  const long = "a".repeat(30_000);
  const result = await withSearchWorkbook([{name: "Data", address: "Data!A1:D1", values: [
    ["match", long, long, long],
  ]}], () => createSearchWorkbookTool().execute("bounded-context", {query: "match", context_rows: 1}));
  const row = decodeToolDetailsOfKind(result.details, "search_workbook")?.previews[0]?.rows[0];
  assert.equal(row?.[1]?.full?.length, 30_000);
  assert.equal(row?.[2]?.full?.length, 30_000);
  assert.equal(row?.[3]?.full, undefined);
  assert.equal(row?.[3]?.text, "aaaaaaaaaaaaaaaaaaaa…");
});

void test("formula search excludes text starting with equals", async () => {
  const result = await withSearchWorkbook([{name:"Data",address:"Data!A1:B1",values:[["=Label",2]],formulas:[["=Label","=1+1"]],formulaColumns:[1]}],
    () => createSearchWorkbookTool().execute("review", {query:"Label",search_formulas:true}));
  assert.match(firstText(result), /^No matches/u);
});

void test("search restricts to the requested remaining rectangle", async () => {
  const result = await withSearchWorkbook([{name:"Data",address:"Data!A1:B3",values:[["hit","hit"],["hit","hit"],["hit","hit"]]}],
    () => createSearchWorkbookTool().execute("review", {query:"hit",sheet:"Data",range:"B2:B3"}));
  assert.match(firstText(result), /2 match/);
  assert.match(firstText(result), /Data!B2/);
  assert.doesNotMatch(firstText(result), /Data!A|Data!B1/);
});

void test("secondary formula payload errors retry without skipping matches", async () => {
  const result = await withSearchWorkbook([{name:"Data",address:"Data!A1:A10",values:Array.from({length:10},(_,i)=>[i===9?"hit":"other"]),maxFormulaCellsPerLoad:3}],
    () => createSearchWorkbookTool().execute("review", {query:"hit"}));
  assert.match(firstText(result), /Data!A10/);
});

void test("search fails instead of reporting complete results from a truncated host grid", async () => {
  const result = await withSearchWorkbook([
    { name: "Data", address: "Data!A1:B2", values: [["correct", "second cell"], ["missing second cell"]] },
  ], () => createSearchWorkbookTool().execute("search-incomplete-values", { query: "missing target" }));
  assert.equal(result.isError, true);
  assert.match(firstText(result), /incomplete search grid/iu);
});

void test("search does not stringify a malformed host cell as a match", async () => {
  const result = await withSearchWorkbook([
    { name: "Data", address: "Data!A1", values: [[{ text: "not a primitive" }]] },
  ], () => createSearchWorkbookTool().execute("search-malformed-cell", { query: "object" }));
  assert.equal(result.isError, true);
  assert.match(firstText(result), /invalid search grid/iu);
});
