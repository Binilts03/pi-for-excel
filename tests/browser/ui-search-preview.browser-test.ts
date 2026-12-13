/* oxlint-disable typescript/no-unsafe-call, typescript/no-unsafe-member-access -- Playwright evaluates first-party custom elements whose browser runtime types are unavailable to the Node test checker. */
import assert from "node:assert/strict";
import { after, before, test } from "node:test";
import { openTaskpane, startTaskpaneServer, type TaskpaneServer } from "./harness.ts";

let env: TaskpaneServer;
before(async () => { env = await startTaskpaneServer(); });
after(async () => { await env.close(); });

void test("wide search context stays readable and scrolls inside its tool card", async () => {
  const opened = await openTaskpane(env, { viewport: { width: 335, height: 720 }, clientId: "ui-search-preview" });
  try {
    await opened.page.evaluate(() => {
      const columns = Array.from({ length: 16 }, (_, index) => String.fromCharCode(65 + index));
      const row = columns.map((_, index) => index === 0 ? "AcmeReceivables2026" : index === 1 ? "12345678.42" : "text");
      const text = [
        '**1 match(es)** for "Acme":', "", "- **Model!A12**: AcmeReceivables2026",
        `  | | ${columns.join(" | ")} |`, `  |---|${columns.map(() => "---").join("|")}|`,
        ...Array.from({length: 21}, (_, index) => `  | ${12 + index} | ${row.join(" | ")} |${index === 0 ? " ◀" : ""}`),
      ].join("\n");
      const sidebar = document.querySelector("pi-sidebar");
      sidebar.agent.state.messages.push(
        { role: "assistant", content: [{ type: "toolCall", id: "search-layout", name: "search_workbook", arguments: {query: "Acme", context_rows: 1} }], api: "openai-responses", provider: "openai", model: "fixture", usage: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, totalTokens: 0, cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, total: 0 } }, stopReason: "toolUse", timestamp: 1 },
        { role: "toolResult", toolCallId: "search-layout", toolName: "search_workbook", content: [{ type: "text", text }], isError: false, timestamp: 2 },
      );
      sidebar.syncFromAgent();
    });

    const row = opened.page.locator('.pi-turn-row[data-tool-name="search_workbook"]');
    await row.locator(".pi-turn-row__line").click();
    const markdown = row.locator(".pi-tool-card__markdown");
    const wrapper = markdown.locator(".pi-md-table-wrap");
    await wrapper.waitFor();
    for (const width of [335, 470]) {
      await opened.page.setViewportSize({width, height: 720});
      const metrics = await markdown.evaluate((result) => {
        const scroll = result.querySelector(".pi-md-table-wrap");
        if (!(scroll instanceof HTMLElement)) throw new Error("No scroll container");
        const cells = [...scroll.querySelectorAll("tbody td")].slice(1, 3);
        const lineCounts = cells.map((cell) => {
          const range = document.createRange();
          range.selectNodeContents(cell);
          return range.getClientRects().length;
        });
        const heading = scroll.querySelector("thead th");
        const rowLabel = scroll.querySelector("tbody td");
        if (!heading || !rowLabel) throw new Error("Missing preview headers");
        const before = scroll.getBoundingClientRect();
        scroll.scrollLeft = 100;
        scroll.scrollTop = 70;
        const headingOffset = Math.abs(heading.getBoundingClientRect().top - before.top);
        const rowOffset = Math.abs(rowLabel.getBoundingClientRect().left - before.left);
        const outerOverflow = result.scrollWidth - result.clientWidth;
        return { lineCounts, scrollWidth: scroll.scrollWidth, clientWidth: scroll.clientWidth, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, headingOffset, rowOffset, outerOverflow };
      });
      assert.deepEqual(metrics.lineCounts, [1, 1], `values wrap at ${width}px`);
      assert.ok(metrics.scrollWidth > metrics.clientWidth && metrics.scrollLeft > 0, `cannot scroll at ${width}px`);
      assert.ok(metrics.scrollTop > 0 && metrics.headingOffset < 4 && metrics.rowOffset < 4, `headers do not stay visible at ${width}px`);
      assert.equal(metrics.outerOverflow, 0, `outer card overflow at ${width}px`);
    }
  } finally {
    await opened.finish();
  }
});

void test("structured preview initially centers the matched cell and discloses full values by keyboard", async () => {
  const { page, finish } = await openTaskpane(env, { viewport: { width: 335, height: 720 }, clientId: "ui-search-match-center" });
  try {
    const long = "Synthetic long value\nsecond line <not markup>";
    await page.evaluate((long) => {
      const preview = {
        sheet: "Model", firstCol: 0, firstRow: 12, matchRow: 10, matchCol: 10,
        rows: Array.from({ length: 21 }, (_, r) => Array.from({ length: 21 }, (_, c) => r === 10 && c === 10
          ? {text: "Synthetic long value…", full: long} : {text: "something"})),
      };
      const sidebar = document.querySelector("pi-sidebar");
      sidebar.agent.state.messages.push(
        { role: "assistant", content: [{ type: "toolCall", id: "search-center", name: "search_workbook", arguments: {query: "Synthetic", context_rows: 10} }], api: "openai-responses", provider: "openai", model: "fixture", usage: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, totalTokens: 0, cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, total: 0 } }, stopReason: "toolUse", timestamp: 1 },
        { role: "toolResult", toolCallId: "search-center", toolName: "search_workbook", content: [{ type: "text", text: '**1 match(es)** for "Synthetic":' }], details: {kind: "search_workbook", summary: "1 result", previews: [preview]}, isError: false, timestamp: 2 },
      );
      sidebar.syncFromAgent();
    }, long);

    const result = page.locator('.pi-turn-row[data-tool-name="search_workbook"]');
    await result.locator(".pi-turn-row__line").click();
    const match = result.getByRole("button", { name: "Show value at search time for Model!K22" });
    await match.waitFor();
    assert.ok(await match.evaluate((button) => {
      const scroller = button.closest(".pi-md-table-wrap");
      if (!scroller) return false;
      const a = button.getBoundingClientRect();
      const b = scroller.getBoundingClientRect();
      return scroller.scrollLeft > 0 && scroller.scrollTop > 0
        && Math.abs((a.left + a.right - b.left - b.right) / 2) < 12
        && Math.abs((a.top + a.bottom - b.top - b.bottom) / 2) < 12;
    }));
    await match.focus();
    await match.press("Enter");
    const value = page.getByRole("textbox", { name: "Model!K22" });
    await page.getByRole("button", { name: "Open Model!K22 in Excel" }).waitFor();
    assert.equal(await value.inputValue(), long);
    await value.press("Escape");
    await page.keyboard.press("Escape");
    await value.waitFor({ state: "hidden" });
    assert.equal(await match.evaluate((el) => document.activeElement === el), true);
  } finally {
    await finish();
  }
});
