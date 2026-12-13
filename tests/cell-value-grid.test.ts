import assert from "node:assert/strict";
import { test } from "node:test";
import { Value } from "typebox/value";
import { cellValueGridSchema, cellValueSchema } from "../src/utils/format.ts";

void test("cell grid validation agrees with cell schema for primitive and malformed values", () => {
  for (const value of [0, -0, 123.5, Number.MAX_VALUE, Number.MIN_VALUE, NaN, Infinity, -Infinity, "", "42", "=A1", false, true, null, undefined, 1n, {}, []]) {
    assert.equal(Value.Check(cellValueGridSchema, [[value]]), Value.Check(cellValueSchema, value), typeof value);
  }
  assert.equal(Value.Check(cellValueGridSchema, []), true);
  assert.equal(Value.Check(cellValueGridSchema, [[1], [null, false]]), true, "grid shape is checked separately by each consumer");
  assert.equal(Value.Check(cellValueGridSchema, [1, 2]), false);
  assert.equal(Value.Check(cellValueGridSchema, { cells: [[1]] }), false);
});
