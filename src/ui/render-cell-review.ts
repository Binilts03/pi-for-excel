import { html, type TemplateResult } from "lit";
import { t } from "../language/index.js";
import type { CellWriteReview } from "../tools/mutation/cell-review.js";

export function renderCellReview(review: CellWriteReview): TemplateResult {
  return html`
    <div class="pi-tool-card__diff">
      <p>${t("approval.review.summary", { address: review.address, shown: review.rows.length, count: review.count })}</p>
      <table class="pi-tool-card__diff-table">
        <thead><tr>
          <th scope="col">${t("tool-card.diff.cell")}</th>
          <th scope="col">${t("tool-card.diff.before")}</th>
          <th scope="col">${t("approval.review.proposed")}</th>
        </tr></thead>
        <tbody>${review.rows.map((row) => html`
          <tr>
            <th scope="row">${row.address}</th>
            <td><div class="pi-tool-card__diff-value">${row.before || "∅"}</div></td>
            <td><div class="pi-tool-card__diff-value">${row.proposed === null ? t("approval.review.relative") : (row.proposed || "∅")}</div></td>
          </tr>
        `)}</tbody>
      </table>
    </div>
  `;
}
