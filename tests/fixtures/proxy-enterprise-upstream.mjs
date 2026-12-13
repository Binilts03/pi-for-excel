import assert from "node:assert/strict";
import dns from "node:dns/promises";
import { syncBuiltinESMExports } from "node:module";

dns.lookup = async (hostname, options) => {
  assert.equal(hostname, "ghe.example.invalid");
  assert.equal(options?.all, true);
  return [{ address: "203.0.113.10", family: 4 }];
};
syncBuiltinESMExports();

globalThis.fetch = async (url) => {
  assert.equal(url, "https://ghe.example.invalid/login/device/code");
  if (process.env.PI_TEST_UPSTREAM_ERROR === "1") {
    throw new Error("fixture transport failure");
  }
  return new Response("fixture OAuth upstream", { status: 503 });
};
