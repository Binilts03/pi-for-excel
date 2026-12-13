export interface RecoveryGridStats {
  rows: number;
  cols: number;
  cellCount: number;
}

export function rowLength(grid: readonly unknown[][], row: number): number {
  const rowValues = grid[row];
  return Array.isArray(rowValues) ? rowValues.length : 0;
}

export function valueAt(grid: readonly unknown[][], row: number, col: number): unknown {
  const rowValues = grid[row];
  if (!Array.isArray(rowValues)) {
    return "";
  }

  return col < rowValues.length ? rowValues[col] : "";
}

export function cloneGrid(grid: readonly unknown[][]): unknown[][] {
  return grid.map((row) => {
    if (!Array.isArray(row)) {
      return [];
    }

    return [...row];
  });
}

export function gridStats(values: readonly unknown[][], formulas: readonly unknown[][]): RecoveryGridStats {
  const rows = Math.max(values.length, formulas.length);
  let cols = 0;

  for (let row = 0; row < rows; row += 1) {
    cols = Math.max(cols, rowLength(values, row), rowLength(formulas, row));
  }

  return {
    rows,
    cols,
    cellCount: rows * cols,
  };
}

export function normalizeFormula(raw: unknown): string | undefined {
  if (typeof raw !== "string") {
    return undefined;
  }

  const trimmed = raw.trim();
  if (!trimmed.startsWith("=")) {
    return undefined;
  }

  return trimmed;
}

export function ambiguousFormulaIndexes(values: readonly unknown[][], formulas: readonly unknown[][]): number[] {
  const { cols } = gridStats(values, formulas);
  return formulas.flatMap((row, r) => row.flatMap((entry, c) =>
    typeof entry === "string" && entry.startsWith("=") && entry === valueAt(values, r, c)
      ? [r * cols + c]
      : [],
  ));
}

export function literalFormulaIndexes(
  ambiguous: readonly number[],
  mask: Uint8Array | null | undefined,
): number[] | undefined {
  return mask ? ambiguous.filter((index) => mask[index] === 0) : undefined;
}

function escapeExcelText(value: string): string {
  return /^[=+\-'\s]|^[0-9.]|^(true|false)$/iu.test(value) ? `'${value}` : value;
}

export function toRangeRestoreValues(
  values: readonly unknown[][],
  formulas: readonly unknown[][],
  literalFormulaCells?: readonly number[],
): unknown[][] {
  const ambiguous = ambiguousFormulaIndexes(values, formulas);
  if (ambiguous.length && literalFormulaCells === undefined) {
    throw new Error("This backup cannot distinguish formula-like text from actual formulas. Nothing was restored; the backup was kept.");
  }
  const literal = new Set(literalFormulaCells);
  const { rows, cols } = gridStats(values, formulas);
  return Array.from({ length: rows }, (_, row) => Array.from({ length: cols }, (_, col) => {
    const rawFormula = valueAt(formulas, row, col);
    if (typeof rawFormula === "string" && rawFormula.startsWith("=") && !literal.has(row * cols + col)) return rawFormula;
    const value = valueAt(values, row, col);
    return typeof value === "string" ? escapeExcelText(value) : value;
  }));
}

export function toRestoreValues(values: readonly unknown[][], formulas: readonly unknown[][]): unknown[][] {
  const { rows, cols } = gridStats(values, formulas);
  const restored: unknown[][] = [];

  for (let row = 0; row < rows; row += 1) {
    const outRow: unknown[] = [];

    for (let col = 0; col < cols; col += 1) {
      const formula = normalizeFormula(valueAt(formulas, row, col));
      outRow.push(formula ?? valueAt(values, row, col));
    }

    restored.push(outRow);
  }

  return restored;
}

export function rangeRestoreMatches(
  sent: readonly unknown[][],
  values: readonly unknown[][],
  formulas: readonly unknown[][],
  mask: Uint8Array | null,
): boolean {
  const { rows, cols } = gridStats(values, formulas);
  if (sent.length !== rows || sent.some((row) => row.length !== cols)) return false;
  return sent.every((row, r) => row.every((input, c) => {
    const rawFormula = valueAt(formulas, r, c);
    const value = valueAt(values, r, c);
    const actualFormula = typeof rawFormula === "string" && rawFormula.startsWith("=")
      ? rawFormula !== value || (mask && mask[r * cols + c] === 1)
      : false;
    if (typeof input === "string" && input.startsWith("=")) {
      return actualFormula === true && rawFormula === input;
    }
    const expected = typeof input === "string" && input.startsWith("'") ? input.slice(1) : input;
    return actualFormula === false && (expected ?? "") === value;
  }));
}
