import assert from "node:assert/strict";
import { after, before, test } from "node:test";

import type { Page } from "playwright";

import { openTaskpane, startTaskpaneServer, type TaskpaneServer } from "./harness.ts";

let env: TaskpaneServer;

before(async () => {
  env = await startTaskpaneServer();
});

after(async () => {
  await env.close();
});

async function withTaskpane(run: (page: Page) => Promise<void>): Promise<void> {
  const opened = await openTaskpane(env, { clientId: "gateway-browser" });
  try {
    await run(opened.page);
  } finally {
    await opened.finish();
  }
}

async function exposedAccessibleText(page: Page): Promise<string[]> {
  const cdp = await page.context().newCDPSession(page);
  try {
    const { nodes } = await cdp.send("Accessibility.getFullAXTree");
    return nodes.flatMap((node) => {
      const name: unknown = node.name?.value;
      return !node.ignored && typeof name === "string" && name.length > 0 ? [name] : [];
    });
  } finally {
    await cdp.detach();
  }
}

void test("custom gateway deletion persists only after overlay confirmation", async () => {
  await withTaskpane(async (page) => {
    const input = page.locator("pi-input textarea");
    await input.fill("/settings");
    await input.press("Enter");
    const settings = page.locator("#pi-settings-overlay");
    await settings.getByRole("button", { name: "Custom gateway" }).click();

    await page.getByPlaceholder("Gateway name (optional)").fill("Browser gateway");
    await page.getByPlaceholder("https://your-gateway.example.com/v1").fill("https://gateway.example.com/v1");
    await page.getByPlaceholder("model-id").fill("browser-model");
    await page.getByRole("button", { name: "Save gateway" }).click();
    const gateway = settings.getByText("Browser gateway", { exact: true });
    await gateway.waitFor({ state: "visible" });

    await settings.getByRole("button", { name: "Delete" }).click();
    const confirmation = page.locator("#pi-confirm-dialog-overlay");
    await confirmation.waitFor({ state: "visible" });
    const exposedText = await exposedAccessibleText(page);
    assert.equal(exposedText.includes("Delete custom gateway?"), true);
    assert.equal(exposedText.includes("Configured gateways"), false);
    await confirmation.locator(".pi-overlay-btn--ghost").click();
    await confirmation.waitFor({ state: "detached" });
    await page.waitForTimeout(250);
    assert.equal(await gateway.isVisible(), true);
    assert.equal((await exposedAccessibleText(page)).includes("Configured gateways"), true);

    await settings.getByRole("button", { name: "Delete" }).click();
    await confirmation.getByRole("button", { name: "Delete" }).click();
    await gateway.waitFor({ state: "detached" });
    assert.equal(await settings.getByText("No custom gateways configured yet.", { exact: true }).isVisible(), true);
  });
});

void test("Ollama offers separate local and keyed cloud setup", async () => {
  await withTaskpane(async (page) => {
    const input = page.locator("pi-input textarea");
    await input.fill("/settings");
    await input.press("Enter");
    const settings = page.locator("#pi-settings-overlay");
    await settings.getByRole("button", { name: "Custom gateway" }).click();

    await settings.getByRole("button", { name: "Use Ollama on this computer" }).click();
    assert.equal(await settings.getByPlaceholder("https://your-gateway.example.com/v1").inputValue(), "http://127.0.0.1:11434/v1");
    assert.equal(await settings.getByRole("checkbox", { name: /Connect directly/ }).isChecked(), true);
    let discoveryCalls = 0;
    await page.route("http://127.0.0.1:11434/v1/models", async (route) => {
      assert.equal(route.request().method(), "GET");
      assert.equal(await route.request().headerValue("authorization"), null);
      discoveryCalls++;
      await route.fulfill({
        headers: { "Access-Control-Allow-Origin": new URL(page.url()).origin },
        json: { data: [{ id: "fixture-local:7b" }] },
      });
    });
    await settings.getByRole("button", { name: "Find installed models" }).click();
    await page.waitForFunction(() => document.querySelector<HTMLInputElement>('input[placeholder="model-id"]')?.value === "fixture-local:7b");
    assert.equal(discoveryCalls, 1);
    await settings.getByRole("button", { name: "Save gateway" }).click();
    await settings.getByText("Ollama (local)", { exact: true }).waitFor();

    await settings.getByRole("button", { name: "Use Ollama Cloud" }).click();
    assert.equal(await settings.getByPlaceholder("https://your-gateway.example.com/v1").inputValue(), "https://ollama.com/v1");
    await settings.getByPlaceholder("model-id").fill("fixture-cloud");
    await settings.getByRole("button", { name: "Save gateway" }).click();
    await settings.getByText("Ollama Cloud requires an API key.", { exact: true }).waitFor();
    await settings.locator('input[type="password"]').fill("fixture-ollama-key");
    await settings.getByRole("button", { name: "Save gateway" }).click();
    await settings.getByText("Ollama Cloud", { exact: true }).waitFor();
    assert.equal(await settings.getByText("fixture-ollama-key", { exact: true }).count(), 0);
    await settings.getByRole("button", { name: "Use Ollama Cloud" }).click();
    await settings.locator('input[type="password"]').fill("fixture-unsaved-cloud-key");
    await settings.getByRole("button", { name: "Use Ollama on this computer" }).click();
    assert.equal(await settings.locator('input[type="password"]').inputValue(), "");
  });
});
