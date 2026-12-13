import assert from "node:assert/strict";
import { test } from "node:test";
import { createPlanSheetChangesTool } from "../src/tools/plan-sheet-changes.ts";
import { getToolApprovalRequirement, getToolExecutionMode } from "../src/tools/execution-policy.ts";
import { createCoreTools } from "../src/tools/registry.ts";

type Cell = { value: string | number | boolean; type: string; formula?: string };
const literal = (value: string, type = "String"): Cell => ({ value, type });
const formula = (expression: string, value = ""): Cell => ({ value, type: "String", formula: expression });
const empty = (): Cell => literal("", "Empty");

async function plan(
  cells: Cell[],
  params: Parameters<ReturnType<typeof createPlanSheetChangesTool>["execute"]>[1],
  options: { formulaMetadata?: boolean; incomplete?: boolean } = {},
) {
  const load = () => undefined;
  const reads: string[] = [];
  const worksheet = Object.freeze({
    name: "Model", load, isNullObject: false,
    getRangeByIndexes(rowIndex: number, columnIndex: number, rowCount: number, columnCount: number) {
      assert.equal(columnIndex, 1);
      assert.equal(columnCount, 1);
      reads.push(`${rowIndex + 1}:${rowCount}`);
      const grid = cells.slice(rowIndex, rowIndex + rowCount);
      if (options.incomplete) grid.pop();
      const areas = grid.flatMap((cell, index) => cell.formula
        ? [{ rowIndex: rowIndex + index, columnIndex, rowCount: 1, columnCount: 1 }]
        : []);
      return Object.freeze({
        load,
        values: grid.map((cell) => [cell.value]),
        valueTypes: grid.map((cell) => [cell.type]),
        formulasR1C1: grid.map((cell) => [cell.formula ?? cell.value]),
        ...(options.formulaMetadata === false ? {} : {
          getSpecialCellsOrNullObject: () => ({ isNullObject: areas.length === 0, areas: { load, items: areas } }),
        }),
      });
    },
  });
  const context = { workbook: { worksheets: { getItemOrNullObject: () => worksheet } }, sync: () => Promise.resolve() };
  const previous: unknown = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", { run: <T>(fn: (input: typeof context) => Promise<T>) => fn(context) });
  try {
    const result = await createPlanSheetChangesTool().execute("plan", params);
    return { result, reads };
  } finally {
    if (previous === undefined) Reflect.deleteProperty(globalThis, "Excel");
    else Reflect.set(globalThis, "Excel", previous);
  }
}

void test("formula repair uses a trusted native R1C1 seed, repairs only blank or divergent formulas, never rewrites A1", async () => {
  const expected = "=RC[-1]*R2C2";
  const { result, reads } = await plan([
    formula(expected), empty(), formula("=RC[-1]*3"), literal("=looksLikeFormula"), literal(""),
    { value: 42, type: "Double" }, formula(expected),
  ], { operation: "formula_repair", sheet: "Model", range: "B2:B7", seed: "B1" });
  assert.notEqual(result.isError, true);
  assert.deepEqual(reads, ["2:6", "1:1"]);
  assert.deepEqual(result.details?.changes, [
    { cell: "Model!B2", kind: "formula", before: null, afterR1C1: expected },
    { cell: "Model!B3", kind: "formula", before: "=RC[-1]*3", afterR1C1: expected },
  ]);
  assert.equal(result.details?.skipped, 3);
  assert.equal(result.details?.unchanged, 1);
  assert.match(JSON.stringify(result.content), /No workbook changes/);
});

void test("ID cleanup retains leading zeros without guessing numbers, touches only literal safe strings", async () => {
  const { result } = await plan([
    literal("  00127  "), literal("  ABC-7 "), { value: 127, type: "Integer" },
    formula("=T(RC[-1])", "  00133 "), literal(" =SIGN "), literal("  "), literal("NOT A SIMPLE ID"),
    literal("  1.0 "), literal("  001/2 "),
  ], { operation: "typed_cleanup", cleanup_type: "identifier", sheet: "Model", range: "B1:B9" });
  assert.notEqual(result.isError, true);
  assert.deepEqual(result.details?.changes, [
    { cell: "Model!B1", kind: "text", before: "  00127  ", after: "00127" },
    { cell: "Model!B2", kind: "text", before: "  ABC-7 ", after: "ABC-7" },
  ]);
  assert.equal(result.details?.skipped, 7);
  assert.equal(result.details?.unchanged, 0);
});

void test("date cleanup preserves ISO text only; ambiguous, invalid and serial dates are untouched", async () => {
  const { result } = await plan([
    literal(" 2024-02-29 "), literal(" 2025-02-29 "), literal(" 01/02/2025 "),
    { value: 45659, type: "Double" }, literal("2026-12-13"),
  ], { operation: "typed_cleanup", cleanup_type: "iso_date_text", sheet: "Model", range: "B1:B5" });
  assert.deepEqual(result.details?.changes, [
    { cell: "Model!B1", kind: "text", before: " 2024-02-29 ", after: "2024-02-29" },
  ]);
  assert.equal(result.details?.skipped, 3);
  assert.equal(result.details?.unchanged, 1);
});

void test("no proposal from a fake formula seed or missing formula metadata or incomplete grid", async () => {
  const params = { operation: "formula_repair", sheet: "Model", range: "B2", seed: "B1" } as const;
  for (const scenario of [
    { cells: [literal("=1"), empty()], options: {} },
    { cells: [formula("=1"), empty()], options: { formulaMetadata: false } },
    { cells: [formula("=1"), empty()], options: { incomplete: true } },
  ]) {
    const { result } = await plan(scenario.cells, params, scenario.options);
    assert.equal(result.isError, true);
    assert.equal(result.details, undefined);
  }
});

void test("named, oversize, multi-column and mismatched seed scopes are rejected before any range read", async () => {
  for (const [range, seed] of [["Other!B2", "B1"], ["B1:B5000", "B1"], ["A1:B3", "B1"], ["B1:B3", "A1"]]) {
    assert.ok(range && seed);
    const { result, reads } = await plan([], { operation: "formula_repair", sheet: "Model", range, seed });
    assert.equal(result.isError, true);
    assert.deepEqual(reads, []);
  }
});

void test("the registered tool is read-only and rejects unsupported WPS without Excel access", async () => {
  const params = { operation: "typed_cleanup", cleanup_type: "text", sheet: "Model", range: "B1" } as const;
  assert.equal(getToolExecutionMode("plan_sheet_changes", params), "read");
  assert.equal(getToolApprovalRequirement("plan_sheet_changes", params), "none");
  const tool = createCoreTools({ hostKind: "wps" }).find((tool) => tool.name === "plan_sheet_changes");
  assert.ok(tool);
  await assert.rejects(async () => tool.execute("unsupported", params), { code: "unsupported_host_tool", hostKind: "wps" });
});

void test("text cleanup preserves internal whitespace and declines to turn a literal into a formula or blank", async () => {
  const { result } = await plan([
    literal("\t Keep  spaces \t"), literal(" +42 "), literal("\t "), literal("unchanged"),
    literal(" A".repeat(65)), empty(),
  ], { operation: "typed_cleanup", cleanup_type: "text", sheet: "Model", range: "B1:B6" });
  assert.deepEqual(result.details?.changes, [
    { cell: "Model!B1", kind: "text", before: "\t Keep  spaces \t", after: "Keep  spaces" },
  ]);
  assert.equal(result.details?.skipped, 3);
  assert.equal(result.details?.unchanged, 2);
});

void test("when the trusted seed is inside the target, the planner reads it with the target grid", async () => {
  const expression = "=RC[-1]*10";
  const { result, reads } = await plan([
    empty(), formula(expression), formula(expression),
  ], { operation: "formula_repair", sheet: "Model", range: "B1:B3", seed: "B2" });
  assert.deepEqual(result.details?.changes, [
    { cell: "Model!B1", kind: "formula", before: null, afterR1C1: expression },
  ]);
  assert.deepEqual(reads, ["1:3"]);
});
