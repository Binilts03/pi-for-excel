import { Type, type Static } from "typebox";
import { Value } from "typebox/value";
import type { AgentTool, AgentToolResult } from "@earendil-works/pi-agent-core";
import {
  blockAddress,
  intersectBlocks,
  parseRangeRef,
  colToLetter,
  excelRun,
  isResponsePayloadLimitMessage,
  qualifiedAddress,
  type CellBlock,
} from "../excel/helpers.js";
import { readFormulaMask } from "../excel/formula-mask.js";
import { getErrorMessage } from "../utils/errors.js";
import { escapeMarkdownCell } from "../utils/format.js";
import type { SearchPreview, SearchWorkbookDetails } from "./tool-details.js";

const schema = Type.Object({
  query: Type.String({
    description: 'Search term. For formula search, use references like "Sheet1!" to find cross-sheet links.',
  }),
  search_formulas: Type.Optional(
    Type.Boolean({
      description:
        "If true, search in formula text instead of values. " +
        'Useful for finding cross-sheet references (e.g. query "Inputs!" to find all cells referencing Inputs sheet).',
    }),
  ),
  use_regex: Type.Optional(
    Type.Boolean({
      description: "If true, treat the query as a regular expression (case-insensitive).",
    }),
  ),
  offset: Type.Optional(
    Type.Number({
      description: "Skip the first N matches (pagination). Default: 0.",
    }),
  ),
  sheet: Type.Optional(
    Type.String({
      description: "Restrict search to this sheet. If omitted, searches visible sheets.",
    }),
  ),
  range: Type.Optional(Type.String({ description: "Unqualified A1 range to search, with sheet required. Use it to continue an incomplete scan." })),
  max_results: Type.Optional(
    Type.Number({
      description: "Maximum number of results to return (up to 100). Default: 20.",
    }),
  ),
  context_rows: Type.Optional(
    Type.Number({
      description:
        "Number of rows above and below each match to include as context. Default: 0 (no context). " +
        "Use 2-5 when searching for labels to see surrounding structure.",
    }),
  ),
});

type Params = Static<typeof schema>;
type SearchCellValue = string | number | boolean | null;
type LoadedSearchCell = SearchCellValue | undefined;

const SEARCH_CHUNK_CELLS = 100_000;
const MAX_SEARCH_CELLS = 5_000_000;

const searchCellMatrixSchema = Type.Refine(
  Type.Unsafe<SearchCellValue[][]>({}),
  (value) => Array.isArray(value) && value.every(Array.isArray),
  () => "search cell matrix must be an array of rows",
);

function checkedSearchGrid(grid: unknown, bounds: CellBlock): SearchCellValue[][] {
  if (!Value.Check(searchCellMatrixSchema, grid)
    || grid.length !== bounds.rowCount || grid.some((row) => row.length !== bounds.columnCount)) {
    throw new Error("Excel returned an incomplete search grid.");
  }
  return grid;
}

function checkedSearchCell(cell: LoadedSearchCell): SearchCellValue {
  if (cell === null || typeof cell === "string" || typeof cell === "boolean"
    || (typeof cell === "number" && Number.isFinite(cell))) return cell;
  throw new Error("Excel returned an invalid search grid cell.");
}

interface SearchMatch {
  sheet: string;
  address: string;
  value: LoadedSearchCell;
  formula?: string;
  context?: string;
  preview?: SearchPreview;
}

interface SearchRangeOptions {
  sheetName: string;
  searchRowStart: number;
  searchRowEnd: number;
  values: SearchCellValue[][];
  formulas: SearchCellValue[][];
  start: { col: number; row: number };
  searchFormulas: boolean;
  formulaMask: Uint8Array | null;
  width: number;
  queryLower: string;
  regex?: RegExp;
  contextRows: number;
  previewBudget: { count: number; fullChars: number };
  offset: number;
  matchesBeforeRange: number;
  resultCapacity: number;
}

interface SearchRangeResult {
  matches: SearchMatch[];
  totalMatches: number;
  hasMore: boolean;
}

function searchableValue(value: LoadedSearchCell): string | null {
  if (value === null || value === undefined || value === "") return null;
  return typeof value === "string" ? value : String(value);
}

function buildContextPreview(
  options: SearchRangeOptions,
  matchRow: number,
  matchColumn: number,
): { text: string; preview?: SearchPreview } {
  const { values, start, contextRows, previewBudget, sheetName } = options;
  const rowStart = Math.max(0, matchRow - contextRows);
  const rowEnd = Math.min(values.length - 1, matchRow + contextRows);
  const columnStart = Math.max(0, matchColumn - 10);
  const columnEnd = Math.min((values[0]?.length ?? 0) - 1, matchColumn + 10);
  const includePreview = previewBudget.count < 20;
  const preview: SearchPreview = {
    sheet: sheetName, firstCol: start.col + columnStart, firstRow: start.row + rowStart,
    matchRow: matchRow - rowStart, matchCol: matchColumn - columnStart, rows: [],
  };

  const header = [""];
  for (let column = columnStart; column <= columnEnd; column++) header.push(colToLetter(start.col + column));
  const lines = [`| ${header.join(" | ")} |`, `|${header.map(() => "---").join("|")}|`];

  for (let row = rowStart; row <= rowEnd; row++) {
    const cells = [String(start.row + row)];
    const previewRow: SearchPreview["rows"][number] = [];
    for (let column = columnStart; column <= columnEnd; column++) {
      const value = searchableValue(checkedSearchCell(values[row]?.[column])) ?? "";
      const clipped = value.length > 20;
      const text = clipped ? `${value.substring(0, 20)}…` : value;
      cells.push(escapeMarkdownCell(text));
      if (includePreview) {
        if (clipped && value.length <= Math.min(32_767, previewBudget.fullChars)) {
          previewBudget.fullChars -= value.length;
          previewRow.push({ text, full: value });
        } else {
          previewRow.push({ text });
        }
      }
    }
    if (includePreview) preview.rows.push(previewRow);
    lines.push(`| ${cells.join(" | ")} |${row === matchRow ? " ◀" : ""}`);
  }

  if (includePreview) previewBudget.count++;
  return { text: lines.map((line) => `  ${line}`).join("\n"), ...(includePreview ? { preview } : {}) };
}

function searchLoadedRange(options: SearchRangeOptions): SearchRangeResult {
  const matches: SearchMatch[] = [];
  let totalMatches = options.matchesBeforeRange;

  for (let row = options.searchRowStart; row < options.searchRowEnd; row += 1) {
    const valueRow = options.values[row] ?? [];
    const formulaRow = options.formulas[row] ?? [];

    for (let column = 0; column < valueRow.length; column += 1) {
      const value = checkedSearchCell(valueRow[column]);
      const formula = options.formulaMask?.[row * options.width + column] ? checkedSearchCell(formulaRow[column]) : undefined;
      const target = options.searchFormulas
        ? (typeof formula === "string" && formula.startsWith("=") ? formula : null)
        : searchableValue(value);
      if (target === null) continue;
      const matchesQuery = options.regex
        ? options.regex.test(target)
        : target.toLowerCase().includes(options.queryLower);
      if (!matchesQuery) continue;

      totalMatches += 1;
      if (totalMatches <= options.offset) continue;
      if (matches.length >= options.resultCapacity) {
        return { matches, totalMatches, hasMore: true };
      }

      const formulaText = typeof formula === "string" && formula.startsWith("=") ? formula : undefined;
      const match: SearchMatch = {
        sheet: options.sheetName,
        address: `${colToLetter(options.start.col + column)}${options.start.row + row}`,
        value,
        ...(formulaText !== undefined ? { formula: formulaText } : {}),
      };

      if (options.contextRows > 0) {
        const preview = buildContextPreview(options, row, column);
        match.context = preview.text;
        if (preview.preview) match.preview = preview.preview;
      }

      matches.push(match);
    }
  }

  return { matches, totalMatches, hasMore: false };
}

function renderSearchMatches(matches: SearchMatch[], query: string, hasMore: boolean, offset: number, includeContext = true): string {
  const lines: string[] = [];
  const limitNote = hasMore ? " (limit reached)" : "";
  const offsetNote = offset > 0 ? ` (offset ${offset})` : "";
  lines.push(`**${matches.length} match(es)** for "${query}"${limitNote}${offsetNote}:`);
  lines.push("");

  for (const match of matches) {
    const address = qualifiedAddress(match.sheet, match.address);
    const raw = typeof match.value === "string" && match.value.length > 60
      ? `${match.value.substring(0, 60)}…`
      : String(match.value);
    const value = raw.replace(/\r\n|\r|\n/gu, "\\n");
    const formula = match.formula ? ` ← ${match.formula}` : "";
    lines.push(`- **${address}**: ${value}${formula}`);
    if (includeContext && match.context) lines.push(match.context);
  }

  return lines.join("\n");
}

export function createSearchWorkbookTool(): AgentTool<typeof schema> {
  return {
    name: "search_workbook",
    label: "Search Workbook",
    description:
      "Search for text, values, or formulas across the workbook. " +
      "Returns matching cells with sheet name, address, value, and formula. " +
      "Use this to find specific data, locate cells by label, or trace cross-sheet references. " +
      "Set context_rows to see surrounding data for each match (useful for finding labeled cells and understanding their position).",
    parameters: schema,
    execute: async (
      _toolCallId: string,
      params: Params,
      signal?: AbortSignal,
    ): Promise<AgentToolResult<SearchWorkbookDetails | undefined>> => {
      try {
        const maxResults = Math.min(Math.max(Math.floor(params.max_results ?? 20), 1), 100);
        const offset = Math.max(Math.floor(params.offset ?? 0), 0);
        const searchFormulas = params.search_formulas || false;
        const useRegex = params.use_regex || false;
        const contextRows = Math.min(Math.max(Math.floor(params.context_rows ?? 0), 0), 10);
        const query = params.query;
        const queryLower = query.toLowerCase();

        const requested = params.range ? parseRangeRef(params.range) : undefined;
        if (requested && (!params.sheet || requested.sheet !== undefined)) {
          throw new Error("Supply an unqualified range and a worksheet name.");
        }

        let regex: RegExp | undefined;
        if (useRegex) {
          try {
            regex = new RegExp(query, "i");
          } catch (e) {
            return {
              content: [{ type: "text", text: `Invalid regex "${query}": ${getErrorMessage(e)}` }],
              isError: true,
              details: undefined,
            };
          }
        }

        const previewBudget = { count: 0, fullChars: 65_536 };
        const result = await excelRun(async (context) => {
          const allMatches: SearchMatch[] = [];
          let totalMatches = 0;
          let hasMore = false;
          let scannedCells = 0;
          let stoppedAt: string | undefined;
          const sheets = context.workbook.worksheets;
          sheets.load("items/name,items/visibility");
          await context.sync();

          const targetSheets = params.sheet
            ? sheets.items.filter((s) => s.name === params.sheet)
            : sheets.items.filter((s) => s.visibility === "Visible");

          if (params.sheet && targetSheets.length === 0) {
            const names = sheets.items.map((item) => `"${item.name}"`).join(", ");
            throw new Error(`Sheet "${params.sheet}" not found. Sheets in this workbook: ${names}.`);
          }

          const targetRanges = targetSheets.map((sheet) => {
            const used = sheet.getUsedRangeOrNullObject(true);
            used.load("rowIndex,columnIndex,rowCount,columnCount");
            const area = requested ? sheet.getRange(requested.address) : null;
            if (area) area.load("rowIndex,columnIndex,rowCount,columnCount");
            return { sheet, used, area };
          });
          await context.sync();

          sheetLoop: for (const { sheet, used: populated, area } of targetRanges) {
            if (populated.isNullObject) continue;
            const used = area ? intersectBlocks(populated, area) : populated;
            if (!used) continue;

            let chunkRows = Math.max(1, Math.floor(SEARCH_CHUNK_CELLS / used.columnCount));
            let row = 0;
            while (row < used.rowCount) {
              signal?.throwIfAborted();
              const remainingRows = Math.floor((MAX_SEARCH_CELLS - scannedCells) / used.columnCount);
              if (remainingRows === 0) {
                stoppedAt = `sheet="${sheet.name}", range="${blockAddress({ ...used, rowIndex: used.rowIndex + row, rowCount: used.rowCount - row })}"`;
                break sheetLoop;
              }
              const rows = Math.min(chunkRows, used.rowCount - row, remainingRows);
              const loadStart = Math.max(0, row - contextRows);
              const loadEnd = Math.min(used.rowCount, row + rows + contextRows);
              const bounds = { rowIndex: used.rowIndex + loadStart, columnIndex: used.columnIndex, rowCount: loadEnd - loadStart, columnCount: used.columnCount };
              const chunk = sheet.getRangeByIndexes(bounds.rowIndex, bounds.columnIndex, bounds.rowCount, bounds.columnCount);
              let rangeResult: SearchRangeResult;
              try {
                chunk.load(searchFormulas ? "formulas" : "values");
                const probeMask = searchFormulas ? await readFormulaMask(context, chunk, bounds) : null;
                if (searchFormulas && !probeMask) throw new Error("Formula search requires ExcelApi 1.9 or newer.");
                if (!searchFormulas) await context.sync();
                const searched = checkedSearchGrid(searchFormulas ? chunk.formulas : chunk.values, bounds);
                const window = {
                  sheetName: sheet.name, searchRowStart: row - loadStart, searchRowEnd: row - loadStart + rows,
                  start: { col: used.columnIndex, row: bounds.rowIndex + 1 },
                  searchFormulas, queryLower, ...(regex !== undefined ? { regex } : {}),
                  contextRows, previewBudget, offset, matchesBeforeRange: totalMatches, resultCapacity: maxResults - allMatches.length,
                  width: bounds.columnCount,
                };
                rangeResult = searchLoadedRange({ ...window, contextRows: 0, values: searched, formulas: searched, formulaMask: probeMask });
                if (rangeResult.matches.length > 0) {
                  let formulaMask = probeMask;
                  let other: SearchCellValue[][] = [];
                  if (searchFormulas) {
                    chunk.load("values");
                    await context.sync();
                    other = checkedSearchGrid(chunk.values, bounds);
                  } else if (typeof chunk.getSpecialCellsOrNullObject === "function") {
                    chunk.load("formulas");
                    formulaMask = await readFormulaMask(context, chunk, bounds);
                    other = checkedSearchGrid(chunk.formulas, bounds);
                  }
                  rangeResult = searchLoadedRange({
                    ...window, values: searchFormulas ? other : searched, formulas: searchFormulas ? searched : other, formulaMask,
                  });
                }
              } catch (error) {
                if (rows > 1 && isResponsePayloadLimitMessage(getErrorMessage(error))) {
                  chunkRows = Math.ceil(rows / 2);
                  continue;
                }
                throw error;
              }
              allMatches.push(...rangeResult.matches);
              totalMatches = rangeResult.totalMatches;
              scannedCells += rows * used.columnCount;
              if (rangeResult.hasMore) {
                hasMore = true;
                break sheetLoop;
              }
              row += rows;
            }
          }
          return { matches: allMatches, hasMore, totalMatches, stoppedAt, scannedCells };
        });

        const { matches, hasMore, totalMatches, stoppedAt, scannedCells } = result;
        const stoppedNote = stoppedAt
          ? `\n\nStopped after scanning ${scannedCells.toLocaleString("en-US")} cells. Search incomplete. Resume this worksheet with ${stoppedAt} and offset=0. ` +
            "Search any later worksheets separately."
          : "";

        if (matches.length === 0) {
          const scope = params.sheet ? `in "${params.sheet}"` : "in the scanned visible sheets";
          const mode = searchFormulas ? "formulas" : "values";
          const offsetNote = offset > 0 && totalMatches > 0
            ? ` after offset ${offset} (total matches: ${totalMatches})`
            : "";
          return {
            content: [{ type: "text", text: `No matches for "${params.query}" ${scope}${offsetNote} (searched ${mode}).${stoppedNote}` }],
            details: undefined,
          };
        }

        const previews = matches.flatMap((match) => match.preview ? [match.preview] : []);
        return {
          content: [{ type: "text", text: renderSearchMatches(matches, params.query, hasMore, offset) + stoppedNote }],
          details: previews.length === 0 ? undefined : {
            kind: "search_workbook",
            summary: renderSearchMatches(matches, params.query, hasMore, offset, false) + stoppedNote
              + (matches.length > previews.length ? "\n\nShowing context tables for the first 20 matches." : ""),
            previews,
          },
        };
      } catch (e) {
        return {
          content: [{ type: "text", text: `Error searching: ${getErrorMessage(e)}` }],
          isError: true,
          details: undefined,
        };
      }
    },
  };
}
