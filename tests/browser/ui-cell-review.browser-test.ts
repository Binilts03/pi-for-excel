import assert from "node:assert/strict";
import { after, before, test } from "node:test";
import { openTaskpane, startTaskpaneServer, type TaskpaneServer } from "./harness.ts";

let env: TaskpaneServer;
before(async () => { env = await startTaskpaneServer(); });
after(async () => { await env.close(); });

void test("the approval preview shows current and proposed cell content before acting", async () => {
  const { page, finish } = await openTaskpane(env, { viewport: { width: 335, height: 720 }, clientId: "ui-cell-review" });
  try {
    await page.evaluate(async () => {
      const approvalPath = "/src/ui/approval-dialog.ts";
      const reviewPath = "/src/ui/render-cell-review.ts";
      const { requestApproval } = await import(/* @vite-ignore */ approvalPath) as typeof import("../../src/ui/approval-dialog.ts");
      const { renderCellReview } = await import(/* @vite-ignore */ reviewPath) as typeof import("../../src/ui/render-cell-review.ts");
      const receipt = document.createElement("output");
      receipt.id = "review-receipt";
      document.body.append(receipt);
      void requestApproval({
        title: "Review worksheet edit", confirmLabel: "Apply",
        details: renderCellReview({
          address: "Data!A1:A14", kind: "fill", count: 14,
          rows: [
            { address: "Data!A1", before: { text: "<prior>", kind: "text" }, proposed: { text: "=B1*2", kind: "formula" } },
            { address: "Data!A2", before: { text: "9", kind: "number" }, proposed: { text: "", kind: "relative" } },
            ...Array.from({ length: 12 }, (_, index) => ({ address: `Data!A${index + 3}`, before: { text: index === 11 ? "x".repeat(160) + "End of full value" : "prior", kind: "text" as const }, proposed: { text: "", kind: "relative" as const } })),
          ],
        }),
      }).then((answer) => { receipt.textContent = String(answer); });
    });
    const dialog = page.getByRole("dialog", { name: "Review worksheet edit" });
    await dialog.getByRole("columnheader", { name: "Proposed" }).waitFor();
    assert.equal(await dialog.getByRole("cell", { name: "Text <prior>", exact: true }).count(), 1);
    assert.equal(await dialog.getByRole("cell", { name: "Formula =B1*2", exact: true }).count(), 1);
    assert.equal(await dialog.getByRole("rowheader").count(), 12);
    await dialog.getByRole("button", { name: "Next page" }).press("Enter");
    await dialog.getByRole("rowheader", { name: "Data!A14", exact: true }).waitFor();
    assert.equal(await dialog.getByRole("rowheader").count(), 2);
    const finalRow = dialog.getByRole("row", { name: /Data!A14/u });
    assert.equal(await finalRow.getByText(/End of full value/u).isVisible(), false);
    await finalRow.locator("summary").click();
    assert.equal(await finalRow.getByText(/End of full value/u).isVisible(), true);
    await dialog.getByRole("button", { name: "Previous page" }).click();
    await dialog.getByRole("rowheader", { name: "Data!A1", exact: true }).waitFor();
    assert.equal(await dialog.getByRole("cell", { name: "Adjusted by Excel on fill", exact: true }).count(), 11);
    assert.equal(await page.locator("#review-receipt").textContent(), "");
    await dialog.getByRole("button", { name: "Decline" }).click();
    await page.waitForFunction(() => document.querySelector("#review-receipt")?.textContent === "false");
  } finally {
    await finish();
  }
});
