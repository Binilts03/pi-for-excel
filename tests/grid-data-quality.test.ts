import assert from "node:assert/strict";
import { test } from "node:test";
import { inspectGridDataQuality } from "../src/tools/grid-data-quality.ts";

const address = (r: number, c: number): string => `${r + 1}:${c + 1}`;

void test("data-quality candidates preserve type distinctions and do not expose cell contents", () => {
  const report = inspectGridDataQuality([["ID", 1], ["  PRIVATE  ", "0012"], ["  PRIVATE  ", "0012"], ["=1", ""]], Uint8Array.from([0,0,0,0,0,0,1,0]), address).join("\n");
  assert.match(report, /surrounding whitespace: 2/);
  assert.match(report, /numeric-looking text: 2/);
  assert.match(report, /duplicate literal row: 1/);
  assert.match(report, /blank: 1/);
  assert.match(report, /Mixed literal types: 1 column/);
  assert.doesNotMatch(report, /PRIVATE|0012|=1/);
});

void test("data-quality scan rejects mismatched masks and ragged grids", () => {
  assert.throws(() => inspectGridDataQuality([[1,2]], new Uint8Array(1), address), /Incomplete/);
  assert.throws(() => inspectGridDataQuality([[1,2],[3]], new Uint8Array(4), address), /Incomplete/);
});

void test("literal row duplicate comparison distinguishes number and text, and excludes formula rows", () => {
  const report = inspectGridDataQuality([[1],["1"],[1],["=1"],["=1"],[""],[null]], Uint8Array.from([0,0,0,1,1,0,0]), address).join("\n");
  assert.match(report, /duplicate literal row: 1/);
  assert.match(report, /blank: 2/);
});

void test("data-quality output and duplicate index remain bounded for large inputs", () => {
  const rows = Array.from({length: 250}, () => Array.from({length: 80}, () => " 001 "));
  const report = inspectGridDataQuality(rows, new Uint8Array(20_000), address).join("\n");
  assert.match(report, /surrounding whitespace: 20000 \(first 24 shown\)/);
  assert.match(report, /duplicate literal row: 249/);
  assert.ok(report.length < 5000);
  const large = Array.from({length: 100}, (_, i) => [`${i}${"x".repeat(15_000)}`]);
  assert.match(inspectGridDataQuality(large, new Uint8Array(100), address).join("\n"), /[1-9]\d* literal row\(s\) skipped/);
});

void test("stress: repeated full-size quality scans keep counts exact and sample rendering bounded", () => {
  for (let trial = 0; trial < 100; trial++) {
    const rows = Array.from({ length: 250 }, (_, r) =>
      Array.from({ length: 80 }, (_, c) => c === 0 ? r % (2 + trial % 10) : c === 1 ? " 01234 " : ""));
    let formattedAddresses = 0;
    const result = inspectGridDataQuality(rows, new Uint8Array(20_000), (r, c) => {
      formattedAddresses++;
      return address(r, c);
    }).join("\n");
    assert.match(result, /blank: 19500 \(first 24 shown\)/);
    assert.match(result, /surrounding whitespace: 250 \(first 24 shown\)/);
    assert.match(result, /numeric-looking text: 250 \(first 24 shown\)/);
    assert.match(result, new RegExp(`duplicate literal row: ${248 - trial % 10} \\(first 24 shown\\)`, "u"));
    assert.ok(formattedAddresses <= 120);
    assert.doesNotMatch(result, /01234/);
  }
});
