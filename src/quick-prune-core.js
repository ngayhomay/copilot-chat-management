import { cleanId, canonicalId, clone, freeze } from "./data.js";

export const QuickPruneCore = (() => {
  "use strict";
  const fault = (code, message) => Object.assign(new Error(message), {code, outcome: "failed", postSent: false});
  const safeError = e => String(e?.message || e || "Unknown error").replace(/Bearer\s+\S+/gi, "[redacted]").replace(/\beyJ[\w-]+\.[\w-]+\.[\w-]+\b/g, "[redacted]").slice(0, 1000);
  function createSession(deps, settings = {}) {
    for (const name of ["getAccountGuard", "assertAccountGuard", "deleteConversation"]) {
      if (typeof deps?.[name] !== "function") throw new Error("Prune requires " + name + ".");
    }
    const spacingMs = Number.isFinite(settings.spacingMs) ? Math.max(0, Math.min(30000, settings.spacingMs)) : 600;
    const pause = deps.sleep || (ms => new Promise(resolve => setTimeout(resolve, ms)));
    let phase = "idle", guard = null, targets = [], results = [], cancelled = false, accepted = false;
    let scope = "known-ids-only", coverage = "unknown", warnings = [], error = null, errorCode = null;
    let startedAt = null, acceptedAt = null, finishedAt = null;
    const emit = data => { try { deps.onEvent?.(freeze(clone(data))); } catch { /* Never replay because an observer failed. */ } };
    const setPhase = value => { phase = value; emit({type: "phase", phase, mode: "quick-prune"}); };
    const requirePhase = value => {
      if (cancelled) throw fault("CANCELLED", "This prune was cancelled. Start again.");
      if (phase !== value) throw fault("INVALID_PHASE", "This action is not available during " + phase + ".");
    };
    const assertGuard = async () => {
      if (!guard || await deps.assertAccountGuard(guard) !== true) throw fault("ACCOUNT_CHANGED", "The active account changed. Start a new prune confirmation.");
    };
    function snapshot() {
      return freeze(clone({phase, mode: "quick-prune", scope, coverage, warnings, total: targets.length,
        totalRecords: null, recordsFetched: false, contentChecked: false, backup: null, confirmationCount: accepted ? 1 : 0,
        targets, results, cancelled, startedAt, acceptedAt, finishedAt, error, errorCode,
        canAccept: phase === "awaiting-accept" && !cancelled && targets.length > 0,
        accepted: results.filter(r => ["accepted", "deleted"].includes(r.outcome)).length,
        verifiedDeleted: results.filter(r => r.verified === true && ["accepted", "deleted"].includes(r.outcome)).length,
        failed: results.filter(r => ["failed", "blocked"].includes(r.outcome)).length,
        unknown: results.filter(r => r.outcome === "unknown").length,
        notAttempted: targets.length - results.length,
        requestsNotSent: targets.length - results.filter(r => r.postSent !== false).length}));
    }
    async function prepare(rows, options = {}) {
      requirePhase("idle");
      if (!Array.isArray(rows) || !rows.length || rows.length > 10000) throw fault("INVALID_TARGETS", "Prune needs between 1 and 10,000 live IDs.");
      const seen = new Set();
      targets = rows.flatMap(row => {
        const id = cleanId(row?.id || row?.conversationId || row?.summary?.conversationId);
        if (!id || row?.record || String(row?.key || "").startsWith("archive:")) throw fault("INVALID_TARGET", "Only live conversation IDs may be pruned.");
        const key = canonicalId(id);
        if (seen.has(key)) return [];
        seen.add(key);
        return [{id, key: "live:" + id, title: String(row.summary?.chatName || row.title || id).slice(0, 2000), status: "pending"}];
      });
      scope = ["api-list", "api-and-known", "known-ids-only"].includes(options.scope) ? options.scope : "known-ids-only";
      coverage = options.coverage === "complete" && scope === "api-list" ? "complete" : "unknown";
      warnings = (Array.isArray(options.warnings) ? options.warnings : []).filter(v => typeof v === "string").slice(0, 20);
      startedAt = new Date().toISOString(); setPhase("preparing");
      try {
        guard = await deps.getAccountGuard();
        if (!cancelled) await assertGuard();
        setPhase(cancelled ? "cancelled" : "awaiting-accept");
      } catch (err) {
        error = safeError(err); errorCode = err.code || "PREPARATION_FAILED";
        setPhase(cancelled ? "cancelled" : "blocked");
      }
      if (["blocked", "cancelled"].includes(phase)) finishedAt = new Date().toISOString();
      return snapshot();
    }
    function accept() {
      requirePhase("awaiting-accept");
      accepted = true; acceptedAt = new Date().toISOString(); setPhase("confirmed");
      return snapshot();
    }
    async function execute(options = {}) {
      requirePhase("confirmed");
      if (!accepted) throw fault("ACCEPT_REQUIRED", "Accept this exact prune scope first.");
      setPhase("executing");
      const stopped = () => cancelled || options.shouldStop?.() === true;
      try {
        for (let index = 0; index < targets.length; index++) {
          if (stopped()) { cancelled = true; setPhase("cancelled"); break; }
          const target = targets[index];
          emit({type: "progress", completed: index, total: targets.length, conversationId: target.id});
          let dispatched = false, result;
          try {
            await assertGuard();
            if (stopped()) { cancelled = true; setPhase("cancelled"); break; }
            target.status = "deleting"; dispatched = true;
            const response = await deps.deleteConversation(target.id, {accountGuard: guard, shouldStop: stopped});
            if (!response || response.conversationId !== target.id || !["accepted", "deleted"].includes(response.outcome)) {
              throw Object.assign(new Error("Delete response is uncertain. No automatic retry will be sent."), {code: "DELETE_OUTCOME_UNKNOWN", outcome: "unknown", postSent: true});
            }
            result = {conversationId: target.id, key: target.key, outcome: response.outcome, verified: response.verified === true,
              httpStatus: response.httpStatus ?? null, postSent: true, errorCode: null, error: null};
          } catch (err) {
            if (err.code === "CANCELLED" && err.postSent === false) { cancelled = true; setPhase("cancelled"); break; }
            error = safeError(err); errorCode = err.code || "PRUNE_FAILED";
            const postSent = typeof err.postSent === "boolean" ? err.postSent : dispatched ? null : false;
            result = {conversationId: target.id, key: target.key,
              outcome: postSent === false ? "blocked" : err.outcome === "failed" ? "failed" : "unknown",
              verified: false, httpStatus: err.httpStatus ?? null, postSent, errorCode, error};
          }
          results.push(result); target.status = result.outcome;
          emit({type: "result", ...result});
          try { options.onResult?.(freeze(clone(result))); } catch { /* Completed POST must not be replayed. */ }
          emit({type: "progress", completed: index + 1, total: targets.length, conversationId: target.id});
          if (!["accepted", "deleted"].includes(result.outcome)) { setPhase("stopped"); break; }
          if (stopped()) { cancelled = true; setPhase("cancelled"); break; }
          if (index < targets.length - 1 && spacingMs) await pause(spacingMs);
        }
        if (phase === "executing") setPhase("completed");
      } catch (err) {
        error = safeError(err); errorCode = err.code || "PRUNE_FAILED"; setPhase(cancelled ? "cancelled" : "stopped");
      } finally { finishedAt = new Date().toISOString(); }
      return snapshot();
    }
    function cancel() {
      cancelled = true;
      if (!["executing", "preparing", "completed", "stopped", "blocked"].includes(phase)) {
        setPhase("cancelled"); finishedAt = new Date().toISOString();
      }
      return snapshot();
    }
    return Object.freeze({prepare, accept, execute, cancel, snapshot});
  }
  return Object.freeze({createSession, canonicalId});
})();
