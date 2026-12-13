import assert from "node:assert/strict";
import { after, before, test } from "node:test";
import { openBrowserPage, startTaskpaneServer, type TaskpaneServer } from "./harness.ts";

let env: TaskpaneServer;
before(async () => { env = await startTaskpaneServer(); });
after(async () => { await env.close(); });

void test("assistant tables keep short headings readable at narrow and normal widths", async () => {
  const opened = await openBrowserPage(env, { path: "src/ui-gallery.html" });
  try {
    for (const width of [335, 470]) {
      const metrics = await opened.page.evaluate(async (width) => {
        const demo = document.createElement("section");
        demo.style.width = `${width}px`;
        const markdown = document.createElement("markdown-block");
        Reflect.set(markdown, "content", [
          "| Priority | User-facing problem | What to do next | Location |",
          "| --- | --- | --- | --- |",
          "| P0 | A longer explanation should wrap into readable lines inside this table. | Check the external record and document what you observe. | `get_workbook_overview_on_selected_sheet` |",
        ].join("\n"));
        demo.append(markdown);
        document.body.append(demo);
        await customElements.whenDefined("markdown-block");
        await document.fonts.ready;
        await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
        try {
          const heading = demo.querySelector("th");
          const priority = demo.querySelector("td");
          const prose = demo.querySelector("td:nth-child(2)");
          const wrapper = demo.querySelector(".pi-md-table-wrap");
          if (!heading || !priority || !prose || !wrapper) throw new Error("Table did not render");
          const lineCount = (element: Element) => {
            const range = document.createRange();
            range.selectNodeContents(element);
            return range.getClientRects().length;
          };
          return {
            headingLines: lineCount(heading),
            priorityLines: lineCount(priority),
            proseLines: lineCount(prose),
            wrapperWidth: wrapper.getBoundingClientRect().width,
            hostWidth: demo.getBoundingClientRect().width,
            hostOverflow: demo.scrollWidth - demo.clientWidth,
          };
        } finally {
          demo.remove();
        }
      }, width);
      assert.equal(metrics.headingLines, 1, `Priority wraps at ${width}px`);
      assert.equal(metrics.priorityLines, 1, `P0 wraps at ${width}px`);
      assert.equal(metrics.hostOverflow, 0, `table widens its container at ${width}px`);
      assert.ok(metrics.proseLines > 1, `prose does not wrap at ${width}px`);
      assert.ok(metrics.wrapperWidth <= metrics.hostWidth, `table wrapper overflows at ${width}px`);
    }
  } finally {
    await opened.finish();
  }
});
