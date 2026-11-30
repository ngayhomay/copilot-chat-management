export function unwrapRpcResult(result) {
  if (!result?.ok) {
    const error = new Error(result?.error || "The extension worker did not complete the operation.");
    error.code = result?.code || "WORKER_UNAVAILABLE";
    error.outcome = result?.outcome || "unknown";
    throw error;
  }
  return result;
}
export function notionCreateError(error) {
  return error.outcome === "unknown" ?
    "Notion creation outcome is unknown. The page may already have been created. Inspect Notion before sending again. No automatic retry was sent." : error.message;
}
export function notionConnectionError(code) {
  if (code === 'object_not_found' || code === 'restricted_resource') return 'Token is valid but cannot access this destination. Open the page in Notion, then Connections > Add connection, or choose a page shared with this connection. Reconnecting the same token will not grant access.';
  if (code === 'unauthorized' || code === 'invalid_token') return 'Token is invalid, expired or revoked. Paste a new API token and connect.';
  if (code === 'rate_limited') return 'Notion rate limit reached. Wait before making another explicit request; no automatic retry was sent.';
  return '';
}
