import { parseDocument, DocumentError } from "../src/document.js";

export function readCaptureResult(results, providerId) {
  const frame = results.find(item => item.frameId === 0);
  if (frame?.error) throw new DocumentError("CAPTURE_EXECUTION_FAILED", `The page collector could not run: ${frame.error.message || "browser execution failed"}. Reload the conversation and retry.`);
  if (!frame || frame.result == null) throw new DocumentError("CAPTURE_NO_RESULT", "The browser returned no capture result. Reload this tab after reloading ISC4, open the conversation, then capture again.");
  const value = frame.result;
  if (value.captureError) throw new DocumentError(value.captureError.code || "CAPTURE_FAILED", value.captureError.message || "The conversation could not be read.");
  const document = parseDocument(value);
  if (document.provider !== providerId) throw new DocumentError("CAPTURE_PROVIDER_MISMATCH", "Captured provider identity does not match the selected tab.");
  return document;
}
