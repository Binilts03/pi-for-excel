import type { ToolResultMessage } from "@earendil-works/pi-ai";
import { decodeToolDetails, type ExcelToolDetails } from "../tools/tool-details.js";

const decoded = new WeakMap<ToolResultMessage, { raw: ToolResultMessage["details"]; value: ExcelToolDetails | undefined }>();

export function readToolResultDetails(result: ToolResultMessage | undefined): ExcelToolDetails | undefined {
  if (!result) return undefined;
  const raw = result.details;
  const cached = decoded.get(result);
  if (cached && cached.raw === raw) return cached.value;
  const value = decodeToolDetails(raw);
  decoded.set(result, { raw, value });
  return value;
}
