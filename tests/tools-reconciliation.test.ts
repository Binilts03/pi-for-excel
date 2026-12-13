import assert from "node:assert/strict";
import { test } from "node:test";
import { createGetWorkbookOverviewTool } from "../src/tools/get-workbook-overview.ts";
import { executeWpsGetWorkbookOverview } from "../src/tools/wps/workbook-tools.ts";

const left = { sheet: "Bank data", range: "B2:D8", key_columns: [1, 2], amount_column: 3 };
const right = { sheet: "Books", range: "A10:C16", key_columns: [1, 2], amount_column: 3 };
const params = { analysis: "reconcile", left, right } as const;
type Grid = (string | number | boolean)[][];

function fakeRange(values: Grid, errors: string[] = []) {
  return {
    load: (fields: string) => assert.equal(fields, "values,valueTypes"),
    values,
    valueTypes: values.map((row, r) => row.map((value, c) => errors.includes(`${r}:${c}`) ? "Error"
      : value === "" ? "Empty" : typeof value === "string" ? "String" : typeof value === "number" ? "Double" : "Boolean")),
  };
}

void test("exact typed keys, unambiguous matches and independent integer control totals", async () => {
  const ranges = {
    "Bank data": fakeRange([
      ["SECRET1", "1", Number.MAX_SAFE_INTEGER], ["SECRET1", 1, 20], ["DUPE", 1, 3],
      ["DUPE", 1, 4], [" ", 1, 5], ["BADAMOUNT", 1, 1.5], ["ERR", 1, 12],
    ], ["6:0"]),
    Books: fakeRange([
      ["SECRET1", "1", Number.MAX_SAFE_INTEGER], ["SECRET1", 1, 19], ["DUPE", 1, -7],
      ["BADAMOUNT", 1, 6], ["UNMATCHED", 1, 2], ["SECRET1 ", 1, 0], ["ERR", 1, 1],
    ]),
  };
  const reads: string[] = [];
  const context = {
    workbook: { worksheets: { getItemOrNullObject: (sheet: keyof typeof ranges) => ({
      load: () => undefined, isNullObject: false, getRange: (range: string) => {
        reads.push(`${sheet}!${range}`);
        return ranges[sheet];
      },
    }) } },
    sync: () => Promise.resolve(),
  };
  const previous: unknown = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", { run: <T>(fn: (ctx: typeof context) => Promise<T>) => fn(context) });
  try {
    const result = await createGetWorkbookOverviewTool().execute("reconcile", { ...params, left, right });
    const output = JSON.stringify(result.content);
    assert.notEqual(result.isError, true);
    assert.deepEqual(reads, ["Bank data!B2:D8", "Books!A10:C16"]);
    assert.match(output, /Matched pairs: 2; differing amounts: 1; left minus right: 1/);
    assert.match(output, /Left: 7 rows; valid-amount total 9007199254741035 = matched 9007199254741011 \+ unresolved 24; invalid amounts 1/);
    assert.match(output, /Right: 7 rows; valid-amount total 9007199254741012 = matched 9007199254741010 \+ unresolved 2; invalid amounts 0/);
    assert.match(output, /Bank data.*B4.*B5.*B6.*B7.*B8/);
    assert.match(output, /Bank data.*invalid key: 2; duplicate key: 2; invalid amount: 1/);
    assert.match(output, /Books.*duplicate key: 1; invalid amount: 0; counterpart amount invalid: 1; key not found: 3/);
    assert.doesNotMatch(output, /SECRET1|DUPE|UNMATCHED|BADAMOUNT/);
  } finally {
    if (previous === undefined) Reflect.deleteProperty(globalThis, "Excel");
    else Reflect.set(globalThis, "Excel", previous);
  }
});

void test("oversize/invalid ranges and WPS fail without invoking the Excel host", async () => {
  const tool = createGetWorkbookOverviewTool();
  const invalid = await tool.execute("oversize", { ...params, left: { ...left, range: "A1:C10000" }, right });
  assert.equal(invalid.isError, true);
  assert.match(JSON.stringify(invalid.content), /20,000/);
  const ambiguous = await tool.execute("ambiguous", { ...params, left: { ...left, range: "B2:D8,B10:D12" }, right });
  assert.equal(ambiguous.isError, true);
  assert.match(JSON.stringify(ambiguous.content), /contiguous A1 range/);
  const wps = await executeWpsGetWorkbookOverview("wps-reconcile", { ...params });
  assert.equal(wps.isError, true);
  assert.match(JSON.stringify(wps.content), /not available on WPS/);
});

void test("reconciliation rejects the same source even if input ranges include different unused columns", async () => {
  let reads = 0;
  const source = {
    id: "bank-sheet-id",
    load() {},
    isNullObject: false,
    getRange: (address: string) => {
      reads++;
      return fakeRange(address.startsWith("A") ? [["unused", "INV-1", 800]] : [["INV-1", 800]]);
    },
  };
  const old: unknown = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", {
    run: (callback: (context: object) => Promise<object>) => callback({
      workbook: { worksheets: { getItemOrNullObject: () => source } },
      sync: () => Promise.resolve(),
    }),
  });
  try {
    const result = await createGetWorkbookOverviewTool().execute("same-source", {
      analysis: "reconcile",
      left: { sheet: "Bank", range: "B5:C5", key_columns: [1], amount_column: 2 },
      right: { sheet: "BANK", range: "A5:C5", key_columns: [2], amount_column: 3 },
    });
    assert.equal(result.isError, true);
    assert.match(JSON.stringify(result.content), /same source cells/iu);
    assert.equal(reads, 0);
  } finally {
    if (old === undefined) Reflect.deleteProperty(globalThis, "Excel");
    else Reflect.set(globalThis, "Excel", old);
  }
});
