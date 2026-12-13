import { html, LitElement, type TemplateResult } from "lit";
import { property, state } from "lit/decorators.js";

import { t } from "../language/index.js";
import type { CellWriteReview, ReviewCell } from "../tools/mutation/cell-review.js";

const PAGE_SIZE = 12;
const PREVIEW_LENGTH = 160;

function cellKindLabel(kind: ReviewCell["kind"]): string {
  switch (kind) {
    case "blank": return t("approval.review.blank");
    case "clear": return t("approval.review.clear");
    case "formula": return t("approval.review.formula");
    case "ambiguous": return t("approval.review.ambiguous");
    case "literal": return t("approval.review.literal");
    case "text": return t("approval.review.text");
    case "number": return t("approval.review.number");
    case "boolean": return t("approval.review.boolean");
    case "relative": return t("approval.review.relative");
    case "unknown": return t("approval.review.unknown");
  }
}

function renderCell({ kind, text }: ReviewCell): TemplateResult {
  const label = cellKindLabel(kind);
  if (text === "") return html`<span>${label}</span>`;
  const value = text.length > PREVIEW_LENGTH
    ? html`<details><summary>${text.slice(0, PREVIEW_LENGTH)}…</summary><div>${text}</div></details>`
    : html`<div>${text}</div>`;
  return html`<span class="pi-tool-card__diff-formula">${label}</span><div class="pi-tool-card__diff-value">${value}</div>`;
}

class CellWriteReviewElement extends LitElement {
  @property({ attribute: false }) review?: CellWriteReview;
  @state() private page = 0;

  protected override createRenderRoot(): HTMLElement { return this; }

  protected override render(): TemplateResult | null {
    const review = this.review;
    if (!review) return null;
    const start = this.page * PAGE_SIZE;
    const rows = review.rows.slice(start, start + PAGE_SIZE);
    const canPrevious = start > 0;
    const canNext = start + rows.length < review.rows.length;
    return html`
      <div class="pi-tool-card__diff">
        <p role="status">${t("approval.review.page", {
          address: review.address, first: rows.length ? start + 1 : 0, last: start + rows.length, count: review.count,
        })}</p>
        ${review.rows.length > PAGE_SIZE ? html`
          <div>
            <button type="button" aria-disabled=${String(!canPrevious)}
              @click=${() => { if (canPrevious) this.page--; }}>${t("approval.review.previous")}</button>
            <button type="button" aria-disabled=${String(!canNext)}
              @click=${() => { if (canNext) this.page++; }}>${t("approval.review.next")}</button>
          </div>
        ` : null}
        <table class="pi-tool-card__diff-table">
          <thead><tr>
            <th scope="col">${t("tool-card.diff.cell")}</th>
            <th scope="col">${t("tool-card.diff.before")}</th>
            <th scope="col">${t("approval.review.proposed")}</th>
          </tr></thead>
          <tbody>${rows.map((row) => html`
            <tr>
              <th scope="row">${row.address}</th>
              <td>${renderCell(row.before)}</td>
              <td>${renderCell(row.proposed)}</td>
            </tr>
          `)}</tbody>
        </table>
      </div>
    `;
  }
}

customElements.define("pi-cell-write-review", CellWriteReviewElement);

export function renderCellReview(review: CellWriteReview): TemplateResult {
  return html`<pi-cell-write-review .review=${review}></pi-cell-write-review>`;
}
