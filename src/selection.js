// Selection snapshots contain live rows only; they never discover or request IDs.
export function selectKnownRows(rows) {
  return rows.filter(row => !row.record && !String(row.key || "").startsWith("archive:"));
}
