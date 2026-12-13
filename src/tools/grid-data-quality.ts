type Cell = string | number | boolean | null;
const MAX_SAMPLE = 24;
const MAX_DUPLICATE_KEY_CHARS = 16_384;
const MAX_TOTAL_DUPLICATE_KEY_CHARS = 1_000_000;

type Issue = "blank" | "surrounding whitespace" | "numeric-looking text" | "duplicate literal row";

export function inspectGridDataQuality(cells: readonly (readonly Cell[])[], mask: Uint8Array, address: (row: number, column: number) => string, fullWidth = true): string[] {
  const width = cells[0]?.length ?? 0;
  if (mask.length !== cells.length * width || cells.some(row => row.length !== width)) throw new Error("Incomplete data-quality grid.");
  const counts = new Map<Issue, number>();
  const samples = new Map<Issue, string[]>();
  const seen = new Map<string, number>();
  let duplicateRowsSkipped = 0;
  let storedKeyChars = 0;
  const types = Array.from({ length: width }, () => new Set<string>());
  const add = (kind: Issue, row: number, col: number, first?: number): void => {
    counts.set(kind, (counts.get(kind) ?? 0) + 1);
    const sample = samples.get(kind) ?? [];
    if (sample.length < MAX_SAMPLE) sample.push(first === undefined ? address(row, col) : `${address(row, col)} (first: ${address(first, col)})`);
    samples.set(kind, sample);
  };
  for (const [r, row] of cells.entries()) {
    let hasFormula = false;
    let hasLiteral = false;
    let keyChars = 0;
    for (const [c, value] of row.entries()) {
      if (mask[r * width + c]) { hasFormula = true; continue; }
      if (value === null || value === "") { add("blank", r, c); continue; }
      hasLiteral = true;
      types[c]?.add(typeof value);
      if (typeof value === "string") {
        keyChars += value.length;
        const trimmed = value.trim();
        if (trimmed !== value) add("surrounding whitespace", r, c);
        if (/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/u.test(trimmed)) add("numeric-looking text", r, c);
      }
    }
    if (!fullWidth || hasFormula || !hasLiteral) continue;
    if (keyChars > MAX_DUPLICATE_KEY_CHARS) { duplicateRowsSkipped++; continue; }
    const key = JSON.stringify(row.map(value => value === null ? "" : value));
    const first = seen.get(key);
    if (first !== undefined) add("duplicate literal row", r, 0, first);
    else if (key.length > MAX_DUPLICATE_KEY_CHARS || storedKeyChars + key.length > MAX_TOTAL_DUPLICATE_KEY_CHARS) duplicateRowsSkipped++;
    else { seen.set(key, r); storedKeyChars += key.length; }
  }
  const mixed = types.flatMap((set, c) => set.size > 1 ? [address(0, c)] : []);
  return [
    "Data-quality candidates (read-only; not verified errors; no corrections applied):",
    ...(["blank", "surrounding whitespace", "numeric-looking text", "duplicate literal row"] as const)
      .filter(kind => fullWidth || kind !== "duplicate literal row").flatMap(kind => [
      `- ${kind}: ${counts.get(kind) ?? 0}${(counts.get(kind) ?? 0) > MAX_SAMPLE ? ` (first ${MAX_SAMPLE} shown)` : ""}`,
      ...(samples.get(kind) ?? []).map(location => `  - ${location}`),
    ]),
    `Mixed literal types: ${mixed.length} column(s)${mixed.length ? `; first cell in column: ${mixed.slice(0, MAX_SAMPLE).join(", ")}` : ""}.`,
    fullWidth
      ? `Duplicate comparison: exact literal rows within this page only; not compared across row pages. Formula rows and entirely blank rows excluded; ${duplicateRowsSkipped} literal row(s) skipped due to duplicate-key size limits.`
      : "Duplicate comparison: Skipped because this page does not cover all columns in the original scope.",
    "Numeric-looking text may be an identifier. Types here are stored values, not display formats or inferred dates. Mixed types, blanks and duplicates may be intentional.",
  ];
}
