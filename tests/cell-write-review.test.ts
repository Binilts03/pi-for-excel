import assert from "node:assert/strict";
import { test } from "node:test";

import { buildCellWriteReview, sameReviewedCells } from "../src/tools/mutation/cell-review.ts";
import { classifySentValue, type WriteTargetInspection } from "../src/tools/mutation/range-write.ts";

const base: WriteTargetInspection = {
  sheetName: "Data", sheetId: "data-id", calculationMode: null, sheetProtected: false, targetUnlocked: true,
  before: null, occupiedAddress: null, occupiedCount: 3, mergeConflicts: [], spillConflicts: [],
  tableNames: null, checkNotes: [],
};

void test("review includes every targeted cell, preserving types and complete text without including skipped cells", () => {
  const longText = "x".repeat(32767);
  const values = [["=A1", 100, "100", "=B2", false, "", longText]];
  const formulas = [["=A1", 100, "100", "=B2", false, "", longText]];
  const review = buildCellWriteReview(
    { ...base, before: { values, formulas } },
    { rowCount: 1, columnCount: 16, startRow: 1, startCol: 0 },
    (r, c) => classifySentValue(["'=A1", "100", 100, "", false, null, true][c] ?? (c >= 7 ? c : null)),
    "write",
  );

  assert.equal(review.count, 15);
  assert.equal(review.rows.at(-1)?.address, "Data!P1");
  assert.equal(review.rows.some((row) => row.address === "Data!F1"), false);
  assert.deepEqual(review.rows.slice(0, 5).map((row) => [row.before.kind, row.proposed.kind]), [
    ["ambiguous", "literal"], ["number", "text"], ["text", "number"], ["ambiguous", "clear"], ["boolean", "boolean"],
  ]);
  assert.deepEqual(review.rows[5]?.before, { text: longText, kind: "text" });
});

void test("review and revalidation honor native formula-presence evidence when available", () => {
  const snapshot = { values: [["=B2"]], formulas: [["=B2"]], formulaMask: new Uint8Array([1]) };
  const reviewed = { ...base, before: snapshot };
  const changed = { ...base, before: { ...snapshot, formulaMask: new Uint8Array([0]) } };
  const block = { rowCount: 1, columnCount: 1, startRow: 1, startCol: 0 };
  const sent = () => classifySentValue("");
  assert.equal(buildCellWriteReview(reviewed, block, sent, "write").rows[0]?.before.kind, "formula");
  assert.equal(buildCellWriteReview(changed, block, sent, "write").rows[0]?.before.kind, "text");
  assert.equal(sameReviewedCells(reviewed, reviewed), true);
  assert.equal(sameReviewedCells(reviewed, changed), false);
});
