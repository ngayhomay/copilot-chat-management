import { parseDocument, stableDocumentId } from "../src/document.js";

export function createLibrary(storage) {
  const key = "isc4.library.v1";
  // Capture time changes on every read; the rest is immutable snapshot identity.
  const signature = doc => JSON.stringify([doc.provider, doc.title, doc.url, doc.messages, doc.raw, doc.coverage, doc.origins]);
  let queue = Promise.resolve();
  async function read() {
    const stored = (await storage.get(key))[key];
    if (stored === undefined) return [];
    if (!stored || stored.schemaVersion !== 1 || !Array.isArray(stored.documents)) throw new Error("Unsupported local library schema. Export your backup before resetting it.");
    const documents = stored.documents.map(parseDocument);
    if (new Set(documents.map(doc => doc.id)).size !== documents.length) throw new Error("Duplicate local document IDs. Export your backup before repairing it.");
    return documents;
  }
  function update(change) {
    const pending = queue.then(async () => {
      const documents = await read();
      const next = change(documents);
      await storage.set({[key]: {schemaVersion: 1, documents: next}});
      return next;
    });
    queue = pending.catch(() => {});
    return pending;
  }
  return {
    read,
    save(inputs) {
      const parsed = inputs.map(parseDocument);
      const savedIds = [];
      return update(documents => {
        for (const doc of parsed) {
          const existing = documents.findIndex(item => item.id === doc.id);
          if (existing < 0) { documents.unshift(doc); savedIds.push(doc.id); }
          else {
            const previous = documents[existing];
            const value = signature(doc);
            if (signature(previous) === value) { savedIds.push(previous.id); continue; }
            const priorSnapshot = documents.find(item => item.id.startsWith(doc.id + ":snapshot:") && signature(item) === value);
            if (priorSnapshot) { savedIds.push(priorSnapshot.id); continue; }
            const base = doc.id + ":snapshot:" + stableDocumentId(value);
            let id = base, suffix = 1;
            let existingSnapshot = documents.find(item => item.id === id);
            while (existingSnapshot && signature(existingSnapshot) !== value) {
              id = base + ":" + suffix++;
              existingSnapshot = documents.find(item => item.id === id);
            }
            const snapshot = {...doc, id};
            if (!existingSnapshot) documents.unshift(snapshot);
            savedIds.push(snapshot.id);
          }
        }
        return documents;
      }).then(documents => ({documents, savedIds}));
    },
    remove(id) { return update(documents => documents.filter(doc => doc.id !== id)); },
    reorder(ids) {
      return update(documents => {
        if (new Set(ids).size !== documents.length || ids.length !== documents.length || ids.some(id => !documents.some(doc => doc.id === id))) throw new Error("Library order must contain every document exactly once.");
        return ids.map(id => documents.find(doc => doc.id === id));
      });
    }
  };
}
