const encoder = new TextEncoder();
export function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

// ZIP32, UTF-8 names, STORE compression, DOS epoch timestamps. Returns a Blob.
// Entries: {name, data: string | Uint8Array | ArrayBuffer | Blob}.
export async function zipFiles(entries, type = "application/zip") {
  if (entries.length > 65535) throw new RangeError("Too many ZIP entries.");
  const chunks = [], central = [], names = new Set();
  let offset = 0, centralSize = 0;
  const header = size => { const bytes = new Uint8Array(size); return [bytes, new DataView(bytes.buffer)]; };
  for (const entry of entries) {
    if (!entry.name || /[\\\u0000-\u001f]/.test(entry.name) || entry.name.startsWith("/") || entry.name.split("/").some(part => part === ".." || part === "." || !part) || names.has(entry.name)) throw new Error("Unsafe or duplicate ZIP entry name.");
    names.add(entry.name);
    const name = encoder.encode(entry.name), data = typeof entry.data === "string" ? encoder.encode(entry.data) : entry.data instanceof Blob ? new Uint8Array(await entry.data.arrayBuffer()) : entry.data instanceof Uint8Array ? entry.data : new Uint8Array(entry.data);
    if (name.length > 65535 || data.length > 0xffffffff || offset + data.length + name.length + 30 > 0xffffffff) throw new RangeError("ZIP32 size limit exceeded.");
    const crc = crc32(data), [local, lv] = header(30), [directory, dv] = header(46);
    lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, 0x800, true); lv.setUint16(12, 33, true); lv.setUint32(14, crc, true); lv.setUint32(18, data.length, true); lv.setUint32(22, data.length, true); lv.setUint16(26, name.length, true);
    dv.setUint32(0, 0x02014b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 20, true); dv.setUint16(8, 0x800, true); dv.setUint16(14, 33, true); dv.setUint32(16, crc, true); dv.setUint32(20, data.length, true); dv.setUint32(24, data.length, true); dv.setUint16(28, name.length, true); dv.setUint32(42, offset, true);
    chunks.push(local, name, data); central.push(directory, name); offset += local.length + name.length + data.length; centralSize += directory.length + name.length;
  }
  if (offset + centralSize > 0xffffffff) throw new RangeError("ZIP32 size limit exceeded.");
  const [end, ev] = header(22); ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, entries.length, true); ev.setUint16(10, entries.length, true); ev.setUint32(12, centralSize, true); ev.setUint32(16, offset, true);
  return new Blob([...chunks, ...central, end], { type });
}
