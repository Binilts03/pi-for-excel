import assert from "node:assert/strict";
import { after, before, test } from "node:test";
import { openBrowserPage, startTaskpaneServer, type TaskpaneServer } from "./harness.ts";

let env: TaskpaneServer;
before(async () => { env = await startTaskpaneServer(); });
after(async () => { await env.close(); });

void test("installation starts with the web path and keeps optional setup out of the default flow", async () => {
  const { page, finish } = await openBrowserPage(env, { path: "index.html", viewport: { width: 360, height: 780 } });
  try {
    const install = page.locator("#install");
    await install.scrollIntoViewIfNeeded();
    const download = install.getByRole("link", { name: "Download the Excel add-in file", exact: true });
    await download.waitFor({ state: "visible", timeout: 4000 });
    assert.equal(await download.getAttribute("href"), "/manifest.prod.xml");
    assert.equal(await install.getByText("Upload My Add-in", { exact: true }).isVisible(), true);
    assert.equal(await install.getByText("Trusted Add-in Catalogs", { exact: true }).isVisible(), false);
    await install.getByText("Windows desktop", { exact: true }).click();
    assert.equal(await install.getByText("Trusted Add-in Catalogs", { exact: true }).isVisible(), true);
    const connect = page.locator("#connect");
    assert.equal(await connect.getByText("Choose a provider in Pi", { exact: true }).isVisible(), true);
    assert.equal(await connect.getByText("npx pi-for-excel-proxy", { exact: true }).isVisible(), false);
  } finally {
    await finish();
  }
});
