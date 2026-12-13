import type { AgentTool } from "@earendil-works/pi-agent-core";
import { Type, type Static } from "typebox";
import { Value } from "typebox/value";

import { readFormulaMask } from "../excel/formula-mask.js";
import { blockAddress, excelRun, qualifiedAddress, type CellBlock } from "../excel/helpers.js";
import { t } from "../language/index.js";
import { getErrorMessage } from "../utils/errors.js";
import { cellValueGridSchema, textGridSchema } from "../utils/format.js";
import { parseBlock } from "./sheet-state.js";
import { StringEnum } from "./string-enum.js";

const MAX_ROWS = 40;
const MAX_TEXT_LENGTH = 128;
const MAX_FORMULA_LENGTH = 512;
const A1 = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$/iu;

const target = {
  sheet: Type.String({ minLength: 1, description: "Name of the worksheet explicitly chosen for this preview." }),
  range: Type.String({ description: "One unqualified single-column A1 range, at most 40 cells. Exclude headers and subtotals." }),
};
const schema = Type.Union([
  Type.Object({
    ...target,
    operation: Type.Literal("formula_repair"),
    seed: Type.String({ description: "One trusted formula cell in the same column, explicitly identified by the user. Never infer a seed." }),
  }, { additionalProperties: false }),
  Type.Object({
    ...target,
    operation: Type.Literal("typed_cleanup"),
    cleanup_type: StringEnum(["text", "identifier", "iso_date_text"], {
      description: "Explicit column type. Preview trimming outer spaces and tabs only; never convert identifiers to numbers or dates to serial values.",
    }),
  }, { additionalProperties: false }),
]);
type Params = Static<typeof schema>;
type CleanupType = Extract<Params, { operation: "typed_cleanup" }>["cleanup_type"];

type PlannedChange =
  | { cell: string; kind: "formula"; before: string | null; afterR1C1: string }
  | { cell: string; kind: "text"; before: string; after: string };

interface ChangePlan {
  target: string;
  operation: Params["operation"];
  reviewed: number;
  skipped: number;
  unchanged: number;
  changes: PlannedChange[];
}

function checkedBlock(input: string, maxRows: number): CellBlock {
  const block = A1.test(input.trim()) ? parseBlock(input.trim()) : null;
  if (!block || block.columnCount !== 1 || block.rowCount > maxRows
    || block.rowIndex + block.rowCount > 1_048_576 || block.columnIndex >= 16_384) {
    throw new Error(`Use an unqualified single-column A1 reference, up to ${maxRows} cell(s), within Excel's worksheet bounds.`);
  }
  return block;
}

async function readColumn(context: Excel.RequestContext, sheet: Excel.Worksheet, block: CellBlock, formulas: boolean) {
  const range = sheet.getRangeByIndexes(block.rowIndex, block.columnIndex, block.rowCount, 1);
  range.load(formulas ? "formulasR1C1,valueTypes" : "values,valueTypes");
  const mask = await readFormulaMask(context, range, block);
  if (!mask) throw new Error("Preview requires native formula presence metadata (ExcelApi 1.9 or newer).");
  const cells: unknown = formulas ? range.formulasR1C1 : range.values;
  const types: unknown = range.valueTypes;
  if (!Value.Check(cellValueGridSchema, cells) || !Value.Check(textGridSchema, types)
    || [cells, types].some((grid) => grid.length !== block.rowCount || grid.some((row) => row.length !== 1))) {
    throw new Error("Excel returned an invalid or incomplete preview grid.");
  }
  return Array.from({ length: block.rowCount }, (_, row) => ({
    value: cells[row]?.[0], type: types[row]?.[0], isFormula: mask[row] === 1,
  }));
}

function isIsoCalendarDate(value: string): boolean {
  if (!/^\d{4}-\d{2}-\d{2}$/u.test(value) || value.startsWith("0000")) return false;
  const parsed = new Date(`${value}T00:00:00Z`);
  return Number.isFinite(parsed.valueOf()) && parsed.toISOString().slice(0, 10) === value;
}

function cleanedText(value: string, type: CleanupType): string | null {
  const trimmed = value.replace(/^[ \t]+|[ \t]+$/gu, "");
  if (!trimmed || value.length > MAX_TEXT_LENGTH || /^[=+\-@]/u.test(trimmed)) return null;
  if (type === "identifier" && !/^[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(trimmed)) return null;
  if (type === "iso_date_text" && !isIsoCalendarDate(trimmed)) return null;
  return trimmed;
}

function formulaExpression(value: unknown): value is string {
  return typeof value === "string" && value.startsWith("=") && value.length <= MAX_FORMULA_LENGTH;
}

async function inspect(params: Params, signal?: AbortSignal): Promise<ChangePlan> {
  const bounds = checkedBlock(params.range, MAX_ROWS);
  const seed = params.operation === "formula_repair" ? checkedBlock(params.seed, 1) : null;
  if (seed && seed.columnIndex !== bounds.columnIndex) throw new Error("The trusted seed must be in the target column.");
  signal?.throwIfAborted();

  return excelRun(async (context) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(params.sheet);
    sheet.load("name");
    await context.sync();
    signal?.throwIfAborted();
    if (sheet.isNullObject) throw new Error("Worksheet not found.");

    const rows = await readColumn(context, sheet, bounds, seed !== null);
    const qualified = (block: CellBlock) => qualifiedAddress(sheet.name, blockAddress(block));
    const plan: ChangePlan = { target: qualified(bounds), operation: params.operation, reviewed: rows.length, skipped: 0, unchanged: 0, changes: [] };
    let expected: string | null = null;
    if (seed) {
      const offset = seed.rowIndex - bounds.rowIndex;
      const trusted = rows[offset] ?? (await readColumn(context, sheet, seed, true))[0];
      if (!trusted?.isFormula || !formulaExpression(trusted.value)) {
        throw new Error("The seed is not a verified native formula of supported length.");
      }
      expected = trusted.value;
    }
    signal?.throwIfAborted();

    for (const [i, row] of rows.entries()) {
      const cell = qualified({ ...bounds, rowIndex: bounds.rowIndex + i, rowCount: 1 });
      if (params.operation === "formula_repair" && expected !== null) {
        if (row.isFormula && row.value === expected) plan.unchanged++;
        else if (row.isFormula && formulaExpression(row.value)) plan.changes.push({ cell, kind: "formula", before: row.value, afterR1C1: expected });
        else if (!row.isFormula && row.type === "Empty" && row.value === "") plan.changes.push({ cell, kind: "formula", before: null, afterR1C1: expected });
        else plan.skipped++;
      } else if (params.operation === "typed_cleanup") {
        if (!row.isFormula && row.type === "Empty" && row.value === "") plan.unchanged++;
        else if (!row.isFormula && row.type === "String" && typeof row.value === "string") {
          const cleaned = cleanedText(row.value, params.cleanup_type);
          if (cleaned === null) plan.skipped++;
          else if (cleaned === row.value) plan.unchanged++;
          else plan.changes.push({ cell, kind: "text", before: row.value, after: cleaned });
        } else plan.skipped++;
      }
    }
    return plan;
  });
}

export function createPlanSheetChangesTool(): AgentTool<typeof schema, ChangePlan | undefined> {
  return {
    name: "plan_sheet_changes",
    label: t("tools.planSheetChanges"),
    description: "Read-only dry run for a user-chosen column: preview formula repairs from an explicitly trusted R1C1 seed, or trim text using an explicitly chosen cleanup type. Results contain cell content. Never apply or automatically translate a proposal. Ask about the scope, seed, or type if unclear.",
    parameters: schema,
    execute: async (_id, params, signal) => {
      try {
        if (!Value.Check(schema, params)) throw new Error("Specify a worksheet, range, operation and its trusted seed or cleanup type.");
        const details = await inspect(params, signal);
        return {
          content: [{ type: "text", text: `Preview only. No workbook changes. Not validated for application.\n${JSON.stringify(details)}` }],
          details,
        };
      } catch (error) {
        return {
          content: [{ type: "text", text: `Could not preview spreadsheet changes. No workbook changes: ${getErrorMessage(error)}` }],
          details: undefined,
          isError: true,
        };
      }
    },
  };
}
