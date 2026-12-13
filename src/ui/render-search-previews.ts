import { html, type TemplateResult } from "lit";
import { ref } from "lit/directives/ref.js";
import { cellAddress, colToLetter, qualifiedAddress } from "../excel/helpers.js";
import { t } from "../language/index.js";
import type { SearchWorkbookDetails } from "../tools/tool-details.js";
import { cellRef, followCellLink } from "./cell-link.js";
import { createOverlayDialog, createOverlayHeader } from "./overlay-dialog.js";

const centered = new WeakSet<HTMLElement>();

function centerMatch(scroller?: Element): void {
  if (!(scroller instanceof HTMLElement) || centered.has(scroller)) return;
  requestAnimationFrame(() => {
    if (!scroller.isConnected || centered.has(scroller) || !scroller.clientWidth) return;
    const match = scroller.querySelector(".pi-search-preview__match");
    if (!match) return;
    const cell = match.getBoundingClientRect();
    const window = scroller.getBoundingClientRect();
    scroller.scrollLeft += cell.left + cell.width / 2 - window.left - scroller.clientWidth / 2;
    scroller.scrollTop += cell.top + cell.height / 2 - window.top - scroller.clientHeight / 2;
    centered.add(scroller);
  });
}

function showCellValue(address: string, value: string): void {
  const dialog = createOverlayDialog({
    overlayId: "pi-search-value-overlay",
    cardClassName: "pi-welcome-card pi-overlay-card pi-overlay-card--m",
  });
  const { header } = createOverlayHeader({ title: address, onClose: dialog.close, closeLabel: t("dialog.close") });
  const textarea = document.createElement("textarea");
  textarea.className = "pi-overlay-textarea";
  textarea.readOnly = true;
  textarea.rows = 8;
  textarea.value = value;
  textarea.setAttribute("aria-label", address);
  const body = document.createElement("div");
  body.className = "pi-overlay-body";
  body.append(textarea);
  dialog.card.append(header, body);
  dialog.mount();
}

export function renderSearchPreviews(details: SearchWorkbookDetails): TemplateResult {
  return html`
    <div class="pi-tool-card__markdown" data-tool-name="search_workbook">
      <markdown-block .content=${details.summary}></markdown-block>
      ${details.previews.map((preview) => {
        const { sheet, firstCol, firstRow, matchRow, matchCol, rows } = preview;
        const matchedAddress = qualifiedAddress(sheet, cellAddress(firstCol + matchCol, firstRow + matchRow));
        return html`
          <p>${cellRef(matchedAddress)}</p>
          <div class="pi-md-table-wrap pi-search-preview" tabindex="0" aria-label=${matchedAddress} ${ref(centerMatch)}>
            <table>
              <thead><tr><th scope="col">#</th>
                ${(rows[0] ?? []).map((_, c) => html`<th scope="col">${colToLetter(firstCol + c)}</th>`)}
              </tr></thead>
              <tbody>
                ${rows.map((row, r) => html`<tr><td>${firstRow + r}</td>
                  ${row.map((cell, c) => {
                    const matched = r === matchRow && c === matchCol;
                    const address = qualifiedAddress(sheet, cellAddress(firstCol + c, firstRow + r));
                    const full = cell.full;
                    const activate = () => full === undefined ? void followCellLink(address) : showCellValue(address, full);
                    return html`<td class=${matched ? "pi-search-preview__match" : ""}>
                      ${cell.text.length > 20 ? html`
                        <button type="button" class="pi-search-preview__value"
                          aria-label=${full === undefined ? `Open ${address} in Excel` : `Show full value at ${address}`}
                          @click=${activate}>${cell.text}</button>` : cell.text}
                    </td>`;
                  })}
                </tr>`)}
              </tbody>
            </table>
          </div>
        `;
      })}
    </div>
  `;
}
