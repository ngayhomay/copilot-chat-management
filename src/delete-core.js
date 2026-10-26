import { cleanId, clone, freeze as frozen } from "./data.js";

export function remainingReviewRows(snapshot) {
  return snapshot.targets.filter(target => {
    const result = snapshot.results.find(item => item.conversationId === target.id);
    return !result || result.outcome === "blocked" && result.errorCode === "CONTENT_CHANGED" && result.postSent === false;
  }).map(target => ({id: target.id, key: target.key, summary: {conversationId: target.id, chatName: target.title}, source: "previous review remaining"}));
}

export const DeleteCore = (() => {
  "use strict";
  const MODES = new Set(["direct", "backup"]);
  function stable(value) {
    if (value === null || typeof value !== "object") return JSON.stringify(value);
    if (Array.isArray(value)) return "[" + value.map(item => stable(item) ?? "null").join(",") + "]";
    return "{" + Object.keys(value).sort().filter(key => value[key] !== undefined)
      .map(key => JSON.stringify(key) + ":" + stable(value[key])).join(",") + "}";
  }
  function safeError(error) {
    return String(error?.message || error || "Operation failed.")
      .replace(/Bearer\s+[^\s,;"']+/gi, "Bearer [redacted]")
      .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]")
      .slice(0, 1000);
  }
  function fault(code, message) {
    const error = new Error(message); error.code = code; return error;
  }

  function describeChanges(before, after) {
    const a = before.conversation, b = after.conversation;
    const safeKeys = new Set(["conversationId", "chatName", "messages", "messageId", "id", "author", "role", "text", "hiddenText",
      "messageType", "contentOrigin", "adaptiveCards", "body", "type", "content", "items", "columns", "facts", "title", "value",
      "url", "targetLink", "references", "citations", "sourceAttributions", "metadata", "timestamp", "createdAt", "updatedAt",
      "requestId", "traceId", "responseId", "conversationSignature", "signature", "attachments", "files", "links", "name",
      "status", "statusCode", "isFinal", "isStreaming", "suggestedResponses", "messageAnnotations", "filesAndLinksContextMetadata"]);
    const paths = []; let visited = 0, truncated = false;
    const typ = value => value === null ? "null" : Array.isArray(value) ? "array" : typeof value;
    const add = (path, av, bv, kind) => {
      if (paths.length < 40) paths.push({path, kind, beforeType: typ(av), afterType: typ(bv)});
      else truncated = true;
    };
    function walk(av, bv, path, depth) {
      if (av === bv) return;
      if (++visited > 50000 || depth > 30 || paths.length >= 40) { truncated = true; return; }
      if (typ(av) !== typ(bv) || av === null || bv === null || typeof av !== "object") {
        add(path, av, bv, av === undefined ? "added" : bv === undefined ? "removed" : "value-changed"); return;
      }
      if (Array.isArray(av)) {
        if (av.length !== bv.length) add(path + ".length", av.length, bv.length, "length-changed");
        const n = Math.max(av.length, bv.length);
        for (let i = 0; i < n; i++) { if (visited > 50000 || paths.length >= 40) {truncated = true; break;} walk(av[i], bv[i], path + "[" + i + "]", depth + 1); }
      } else {
        const keys = [...new Set([...Object.keys(av), ...Object.keys(bv)])].sort();
        for (const key of keys) {
          if (visited > 50000 || paths.length >= 40) {truncated = true; break;}
          walk(av[key], bv[key], path + (safeKeys.has(key) ? "." + key : ".[other-field]"), depth + 1);
        }
      }
    }
    walk({conversationId:a.conversationId, chatName:a.chatName || "", messages:a.messages},
         {conversationId:b.conversationId, chatName:b.chatName || "", messages:b.messages}, "$", 0);
    return {beforeRecordCount:a.messages.length, afterRecordCount:b.messages.length,
      titleChanged:(a.chatName || "") !== (b.chatName || ""), messagesChanged:stable(a.messages) !== stable(b.messages),
      changedPathCount:paths.length, diffTruncated:truncated, paths};
  }

  function createSession(deps, settings = {}) {
    for (const name of ["getAccountGuard", "assertAccountGuard", "fetchConversation", "createRecord", "deleteConversation"]) {
      if (typeof deps?.[name] !== "function") throw new Error("Delete workflow requires " + name + ".");
    }
    const spacingMs = Number.isFinite(settings.spacingMs) ? Math.max(0, Math.min(30000, settings.spacingMs)) : 600;
    const pause = typeof deps.sleep === "function" ? deps.sleep : ms => new Promise(resolve => setTimeout(resolve, ms));
    let phase = "idle", mode = "direct", coverage = "unknown", warnings = [], accountGuard = null;
    let targets = [], error = null, errorCode = null, cancelled = false, firstConfirmed = false, finalConfirmed = false;
    let backup = null, results = [], startedAt = null, finishedAt = null, changePolicy = "stop";
    const privateRecords = new Map(), signatures = new Map();
    const event = data => {
      if (typeof deps.onEvent === "function") {
        try { deps.onEvent(frozen(clone(data))); } catch { /* UI observers cannot change the guard state. */ }
      }
    };
    const setPhase = value => { phase = value; event({type: "phase", phase, mode}); };
    const phrase = () => "DELETE " + targets.length;
    function snapshot() {
      return frozen(clone({
        phase, mode, coverage, warnings, changePolicy, phrase: phrase(),
        total: targets.length, totalRecords: targets.reduce((n, t) => n + (t.count || 0), 0),
        targets: targets.map(target => ({...target})),
        firstConfirmed, finalConfirmed, cancelled,
        backup, backupReceipt: backup, results, error, errorCode, startedAt, finishedAt,
        canConfirmFirst: phase === "review" && !cancelled && targets.every(target => target.status === "ready" && target.count !== null && (!target.needsReview || target.approved)),
        canPrepareBackup: phase === "awaiting-backup" && !cancelled,
        canConfirmFinal: phase === "final-review" && !cancelled,
        accepted: results.filter(result => result.outcome === "accepted" || result.outcome === "deleted").length,
        verifiedDeleted: results.filter(result => result.verified === true && ["accepted", "deleted"].includes(result.outcome)).length,
        skippedChanged: results.filter(result => result.changedSkipped === true).length,
        unknown: results.filter(result => result.outcome === "unknown").length,
        failed: results.filter(result => result.outcome === "failed" || result.outcome === "blocked").length,
        notAttempted: targets.filter(target => !results.some(result => result.conversationId === target.id)).length
      }));
    }
    function requirePhase(expected) {
      if (cancelled) throw fault("CANCELLED", "This delete review was cancelled. Start a new review.");
      if (!expected.includes(phase)) throw fault("INVALID_PHASE", "This action is not allowed during the " + phase + " phase.");
    }
    function recordFor(raw, target) {
      const record = clone(deps.createRecord(raw, {
        conversationId: target.id, chatName: target.title
      }));
      const conversation = record?.conversation;
      if (!conversation || !Array.isArray(conversation.messages)) throw fault("UNREADABLE_RECORDS", "The fresh response has no recognized message records.");
      if (String(conversation.conversationId || "") !== target.id) throw fault("ID_MISMATCH", "The fresh response belongs to a different conversation.");
      if (!conversation.messages.every(message => message && typeof message === "object" && !Array.isArray(message))) {
        throw fault("UNREADABLE_RECORDS", "A record in the fresh response is invalid.");
      }
      if (record.provenance?.source && record.provenance.source !== "api") {
        throw fault("STALE_SNAPSHOT", "Deletion requires a fresh API response; a cached or imported snapshot is not enough.");
      }
      return record;
    }
    async function fingerprint(record) {
      const signature = typeof deps.fingerprint === "function" ? await deps.fingerprint(clone(record)) : stable({
        conversationId: record.conversation.conversationId,
        chatName: record.conversation.chatName || "",
        messages: record.conversation.messages
      });
      if (typeof signature !== "string" || !signature.length) throw fault("INVALID_FINGERPRINT", "Could not compare the reviewed conversation content.");
      return signature;
    }
    async function assertGuard() {
      if (!accountGuard) throw fault("ACCOUNT_GUARD_MISSING", "The account was not bound to this delete review.");
      const valid = await deps.assertAccountGuard(accountGuard);
      if (valid !== true) throw fault("ACCOUNT_CHANGED", "The active account changed. Start a new delete review.");
    }
    function cancelledDuringWait() {
      if (!cancelled) return false;
      setPhase("cancelled"); finishedAt = new Date().toISOString();
      return true;
    }
    async function prepare(rows, options = {}) {
      requirePhase(["idle"]);
      if (!Array.isArray(rows) || !rows.length || rows.length > 10000) throw fault("INVALID_TARGETS", "Select between 1 and 10,000 live conversations.");
      mode = options.mode || "direct";
      if (!MODES.has(mode)) throw fault("INVALID_MODE", "Unknown deletion mode.");
      coverage = ["complete", "partial", "unknown"].includes(options.coverage) ? options.coverage : "unknown";
      warnings = Array.isArray(options.warnings) ? options.warnings.filter(value => typeof value === "string").map(value => safeError(value)) : [];
      const seen = new Set();
      targets = rows.flatMap(row => {
        const id = cleanId(row?.id || row?.conversationId || row?.summary?.conversationId);
        if (!id || String(row?.key || "").startsWith("archive:") || row?.record) {
          throw fault("INVALID_TARGET", "Only live Copilot conversation IDs may be deleted.");
        }
        if (seen.has(id)) return [];
        seen.add(id);
        return [{id, key: typeof row.key === "string" ? row.key : "live:" + id,
          title: String(row.summary?.chatName || row.title || id).slice(0, 2000),
          count: null, needsReview: false, approved: false, status: "pending", error: null, errorCode: null}];
      });
      if (!targets.length) throw fault("INVALID_TARGETS", "No unique conversation IDs were selected.");
      startedAt = new Date().toISOString(); setPhase("preparing");
      try {
        accountGuard = await deps.getAccountGuard();
        if (cancelledDuringWait()) return snapshot();
        await assertGuard();
        for (let index = 0; index < targets.length; index++) {
          if (cancelledDuringWait()) return snapshot();
          const target = targets[index];
          await assertGuard();
          if (cancelledDuringWait()) return snapshot();
          target.status = "fetching";
          event({type: "progress", stage: "prepare", completed: index, total: targets.length, id: target.id});
          try {
            const raw = await deps.fetchConversation(target.id);
            if (cancelledDuringWait()) return snapshot();
            await assertGuard();
            if (cancelledDuringWait()) return snapshot();
            const record = recordFor(raw, target), signature = await fingerprint(record);
            if (cancelledDuringWait()) return snapshot();
            privateRecords.set(target.id, record); signatures.set(target.id, signature);
            target.count = record.conversation.messages.length;
            target.title = String(record.conversation.chatName || target.title).slice(0, 2000);
            target.needsReview = target.count > 10; target.status = "ready";
          } catch (err) {
            target.status = "blocked"; target.error = safeError(err); target.errorCode = err?.code || "FETCH_FAILED";
            // A global authentication/account problem is not a per-chat failure.
            // Stop now; remaining counts stay unknown and no approval can unlock them.
            if (err?.httpStatus === 401 || ["HTTP_401", "AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "API_APPLICATION_ERROR", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE",
                "ACCOUNT_CHANGED", "ACCOUNT_GUARD_INVALID", "ACCOUNT_UNVERIFIED", "AMBIGUOUS_ACCOUNT"].includes(err?.code)) {
              for (const remaining of targets.slice(index + 1)) {
                remaining.status = "not-attempted"; remaining.errorCode = "AUTH_OR_ACCOUNT_STOP";
              }
              throw err;
            }
          }
          event({type: "progress", stage: "prepare", completed: index + 1, total: targets.length,
            id: target.id, count: target.count, outcome: target.status, errorCode: target.errorCode});
          if (index < targets.length - 1 && !cancelled && spacingMs) await pause(spacingMs);
        }
        if (cancelledDuringWait()) return snapshot();
        await assertGuard();
        if (cancelledDuringWait()) return snapshot();
        if (targets.some(target => target.status !== "ready")) {
          error = "Some conversations could not be fetched and counted. No conversation in this review can be deleted.";
          errorCode = "INCOMPLETE_REVIEW"; setPhase("blocked");
        } else setPhase("review");
      } catch (err) {
        error = safeError(err); errorCode = err?.code || "PREPARATION_FAILED";
        firstConfirmed = false; finalConfirmed = false;
        for (const target of targets) target.approved = false;
        finishedAt = new Date().toISOString();
        setPhase(cancelled ? "cancelled" : "blocked");
      }
      return snapshot();
    }

    function approve(id, value = true) {
      requirePhase(["review"]);
      const target = targets.find(item => item.id === id);
      if (!target) throw fault("UNKNOWN_TARGET", "This conversation is not in the frozen delete review.");
      target.approved = value === true;
      event({type: "review", conversationId: target.id, records: target.count, approved: target.approved});
      return snapshot();
    }
    function setChangePolicy(value) {
      requirePhase(["review"]);
      if (!["stop", "skip"].includes(value)) throw fault("INVALID_CHANGE_POLICY", "Choose stop or skip changed conversations.");
      changePolicy = value;
      event({type: "policy", phase, outcome: value === "skip" ? "skip-changed" : "stop-on-change"});
      return snapshot();
    }
    function confirmFirst() {
      requirePhase(["review"]);
      if (targets.some(target => target.count === null || target.status !== "ready")) throw fault("INCOMPLETE_REVIEW", "Every conversation must be fetched and counted before deletion.");
      if (targets.some(target => target.needsReview && !target.approved)) throw fault("REVIEW_REQUIRED", "Approve each conversation containing more than 10 records before continuing.");
      firstConfirmed = true; setPhase(mode === "backup" ? "awaiting-backup" : "final-review");
      return snapshot();
    }
    async function prepareBackup() {
      requirePhase(["awaiting-backup"]);
      if (mode !== "backup" || typeof deps.backup !== "function") throw fault("BACKUP_UNAVAILABLE", "The backup callback is unavailable.");
      setPhase("backing-up");
      try {
        await assertGuard();
        if (cancelledDuringWait()) return snapshot();
        const records = targets.map(target => clone(privateRecords.get(target.id)));
        if (records.length !== targets.length || records.some(record => !record)) throw fault("BACKUP_INCOMPLETE", "A selected conversation is missing from the backup.");
        const rows = targets.map(target => ({id: target.id, key: target.key, summary: {conversationId: target.id, chatName: target.title}}));
        const result = await deps.backup(records, rows);
        if (cancelledDuringWait()) return snapshot();
        if (!result || result.downloadInitiated !== true) throw fault("BACKUP_NOT_DOWNLOADED", "The complete backup download was not initiated. Deletion is blocked.");
        if (result.failed > 0 || result.failures?.length || result.succeeded != null && result.succeeded !== targets.length ||
            result.backup?.failures?.length || result.backup?.summary?.failed > 0 ||
            result.backup?.summary?.succeeded != null && result.backup.summary.succeeded !== targets.length) {
          throw fault("BACKUP_INCOMPLETE", "The backup reported missing conversations. Deletion is blocked.");
        }
        await assertGuard();
        if (cancelledDuringWait()) return snapshot();
        backup = {downloadInitiated: true, filename: typeof result.filename === "string" ? result.filename.slice(0, 300) : null,
          conversations: targets.length, savedAcknowledged: false};
        setPhase("final-review");
      } catch (err) {
        error = safeError(err); errorCode = err?.code || "BACKUP_FAILED";
        setPhase(cancelled ? "cancelled" : "blocked");
      }
      return snapshot();
    }
    function confirmFinal(confirmation = {}) {
      requirePhase(["final-review"]);
      if (!firstConfirmed) throw fault("FIRST_CONFIRMATION_REQUIRED", "The first confirmation is missing.");
      if (confirmation.phrase !== phrase()) throw fault("PHRASE_MISMATCH", "Type exactly " + phrase() + " to confirm the frozen selection.");
      if (mode === "backup" && (!backup?.downloadInitiated || confirmation.backupSaved !== true)) {
        throw fault("BACKUP_ACK_REQUIRED", "Check the downloaded backup and confirm that it was saved before deleting.");
      }
      if (backup) backup.savedAcknowledged = true;
      finalConfirmed = true; setPhase("confirmed");
      return snapshot();
    }

    function stopped(shouldStop) {
      if (cancelled) return true;
      if (typeof shouldStop === "function" && shouldStop()) { cancelled = true; return true; }
      return false;
    }
    function addResult(target, result, onResult) {
      const safe = {conversationId: target.id, key: target.key, records: target.count,
        outcome: result.outcome, verified: result.verified === true,
        httpStatus: Number.isInteger(result.httpStatus) ? result.httpStatus : null,
        errorCode: result.errorCode || null, error: result.error ? safeError(result.error) : null,
        postSent: result.postSent === true ? true : result.postSent === false ? false : null, changedSkipped: result.changedSkipped === true,
        changeEvidence: target.changeEvidence || null};
      results.push(safe);
      target.status = safe.outcome;
      target.error = safe.error; target.errorCode = safe.errorCode;
      event({type: "result", stage: "execute", ...safe});
      if (typeof onResult === "function") { try { onResult(frozen(clone(safe))); } catch { /* Do not repeat a completed POST due to a UI exception. */ } }
    }
    async function execute(options = {}) {
      requirePhase(["confirmed"]);
      if (!firstConfirmed || !finalConfirmed) throw fault("TWO_CONFIRMATIONS_REQUIRED", "Two separate confirmations are required.");
      setPhase("executing");
      try {
        for (let index = 0; index < targets.length; index++) {
          if (stopped(options.shouldStop)) { setPhase("cancelled"); break; }
          const target = targets[index];
          event({type: "progress", stage: "execute", completed: index, total: targets.length, id: target.id});
          let posted = false;
          try {
            await assertGuard();
            if (stopped(options.shouldStop)) { setPhase("cancelled"); break; }
            // This read detects conversations edited after review or after backup.
            const raw = await deps.fetchConversation(target.id);
            if (stopped(options.shouldStop)) { setPhase("cancelled"); break; }
            await assertGuard();
            if (stopped(options.shouldStop)) { setPhase("cancelled"); break; }
            const record = recordFor(raw, target);
            if (await fingerprint(record) !== signatures.get(target.id)) {
              target.changeEvidence = describeChanges(privateRecords.get(target.id), record);
              event({type: "content-diff", stage: "execute", conversationId: target.id, errorCode: "CONTENT_CHANGED",
                outcome: changePolicy === "skip" ? "skip-changed" : "stop-on-change", ...target.changeEvidence});
              throw fault("CONTENT_CHANGED", "Conversation content changed after review. This conversation was not deleted. " +
                (changePolicy === "skip" ? "It was skipped; only unchanged reviewed conversations may continue." : "The batch stopped.") +
                " See changed fields and start a new review (with a new backup in backup mode).");
            }
            await assertGuard();
            if (stopped(options.shouldStop)) { setPhase("cancelled"); break; }
            target.status = "deleting";
            posted = true;
            const response = await deps.deleteConversation(target.id, {accountGuard, shouldStop: () => stopped(options.shouldStop)});
            if (!response || !["accepted", "deleted"].includes(response.outcome) || response.conversationId !== target.id) {
              const uncertain = fault("DELETE_OUTCOME_UNKNOWN", "The delete result could not be verified. Check Copilot before trying again.");
              uncertain.outcome = "unknown"; throw uncertain;
            }
            addResult(target, {...response, postSent: true}, options.onResult);
          } catch (err) {
            if (err.code === "CANCELLED" && err.postSent === false) {
              cancelled = true; target.status = "ready"; setPhase("cancelled"); break;
            }
            error = safeError(err); errorCode = err?.code || (posted ? "DELETE_FAILED" : "PREDELETE_CHECK_FAILED");
            const outcome = posted ? (err?.outcome === "failed" ? "failed" : "unknown") : "blocked";
            const changedSkipped = !posted && errorCode === "CONTENT_CHANGED" && changePolicy === "skip";
            addResult(target, {outcome, verified: false, httpStatus: err?.httpStatus, errorCode, error,
              postSent: posted ? null : false, changedSkipped}, options.onResult);
            if (!changedSkipped) { setPhase("stopped"); break; }
            // Only a local content mismatch is skippable. Auth/network/identity and POST errors stop the batch.
            error = null; errorCode = null;
          }
          event({type: "progress", stage: "execute", completed: index + 1, total: targets.length, id: target.id});
          if (stopped(options.shouldStop)) { setPhase("cancelled"); break; }
          if (index < targets.length - 1 && spacingMs) await pause(spacingMs);
        }
        if (phase === "executing") setPhase("completed");
      } catch (err) {
        error = safeError(err); errorCode = err?.code || "DELETE_WORKFLOW_FAILED";
        setPhase(cancelled ? "cancelled" : "stopped");
      } finally { finishedAt = new Date().toISOString(); }
      return snapshot();
    }
    function cancel() {
      if (["completed", "stopped", "cancelled"].includes(phase)) return snapshot();
      cancelled = true;
      // An already sent HTTP request may finish; no subsequent request is made.
      if (phase !== "executing") { setPhase("cancelled"); finishedAt = new Date().toISOString(); }
      else event({type: "cancel-requested", phase, mode});
      return snapshot();
    }
    return Object.freeze({prepare, approve, setChangePolicy, confirmFirst, prepareBackup, confirmFinal, execute, cancel, snapshot,
      getRecord(id) { const record = privateRecords.get(id); return record ? frozen(clone(record)) : null; }
    });
  }
  return Object.freeze({createSession, describeChanges});
})();
