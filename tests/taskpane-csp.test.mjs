import assert from "node:assert/strict";
import test from "node:test";

import {
  readTaskpaneConnectSrcTokens,
  readTaskpaneScriptSrcTokens,
} from "./helpers/taskpane-csp.mjs";

test("taskpane CSP allows Pyodide CDN host in script-src and connect-src", async () => {
  const connectTokens = await readTaskpaneConnectSrcTokens();
  const scriptTokens = await readTaskpaneScriptSrcTokens();

  assert.ok(connectTokens.has("https://cdn.jsdelivr.net"), "Missing jsDelivr in CSP connect-src");
  assert.ok(scriptTokens.has("https://cdn.jsdelivr.net"), "Missing jsDelivr in CSP script-src");
});

test("taskpane CSP allows blob module imports in script-src", async () => {
  const scriptTokens = await readTaskpaneScriptSrcTokens();

  assert.ok(scriptTokens.has("blob:"), "Missing blob: in CSP script-src");
});

test("taskpane CSP permits only explicit OpenRouter and Ollama endpoints", async () => {
  const connectTokens = await readTaskpaneConnectSrcTokens();
  for (const url of ["https://openrouter.ai", "https://ollama.com", "http://127.0.0.1:11434", "http://localhost:11434"]) {
    assert.ok(connectTokens.has(url), `Missing ${url} in CSP connect-src`);
  }
  for (const source of ["*", "http:", "http://127.0.0.1:*", "http://localhost:*"]) {
    assert.ok(!connectTokens.has(source), `Over-broad CSP connect-src source: ${source}`);
  }
});
