import { intersectBlocks, type CellBlock } from "./helpers.js";

export async function readFormulaMask(
  context: Excel.RequestContext,
  range: Excel.Range,
  bounds: CellBlock,
): Promise<Uint8Array | null> {
  if (typeof range.getSpecialCellsOrNullObject !== "function") return null;
  const formulas = range.getSpecialCellsOrNullObject("Formulas");
  await context.sync();
  const mask = new Uint8Array(bounds.rowCount * bounds.columnCount);
  if (formulas.isNullObject) return mask;

  formulas.areas.load("items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
  await context.sync();
  for (const area of formulas.areas.items) {
    const block = intersectBlocks(bounds, area);
    if (!block) continue;
    for (let row = block.rowIndex; row < block.rowIndex + block.rowCount; row++) {
      const start = (row - bounds.rowIndex) * bounds.columnCount + block.columnIndex - bounds.columnIndex;
      mask.fill(1, start, start + block.columnCount);
    }
  }
  return mask;
}
