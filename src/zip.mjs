// Pure-JS Zero-Dependency ZIP Reader & Writer (Browser + Node 22+)
// Preserves unmodified entries byte-for-byte (exact raw compressed bytes & flags)
// so non-patched OOXML parts (styles.xml, calcChain.xml, themes, hidden sheets) are NEVER touched.

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    table[i] = c >>> 0;
  }
  return table;
})();

export function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

const td = new TextDecoder("utf-8");
const te = new TextEncoder();

async function inflateRaw(data) {
  const ds = new DecompressionStream("deflate-raw");
  const writer = ds.writable.getWriter();
  writer.write(data);
  writer.close();
  const chunks = [];
  const reader = ds.readable.getReader();
  let total = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.length;
  }
  const out = new Uint8Array(total);
  let off = 0;
  for (const ch of chunks) {
    out.set(ch, off);
    off += ch.length;
  }
  return out;
}

async function deflateRaw(data) {
  const cs = new CompressionStream("deflate-raw");
  const writer = cs.writable.getWriter();
  writer.write(data);
  writer.close();
  const chunks = [];
  const reader = cs.readable.getReader();
  let total = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.length;
  }
  const out = new Uint8Array(total);
  let off = 0;
  for (const ch of chunks) {
    out.set(ch, off);
    off += ch.length;
  }
  return out;
}

function readU16(v, o) { return v.getUint16(o, true); }
function readU32(v, o) { return v.getUint32(o, true); }

// Parse ZIP into ordered entry list; keeps raw compressed bytes for untouched entries
export async function readZip(buffer) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // Locate End of Central Directory (0x06054b50)
  let eocd = -1;
  const minPos = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (readU32(view, i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("Invalid ZIP/XLSX archive: EOCD not found");

  const entryCount = readU16(view, eocd + 10);
  const cdOffset = readU32(view, eocd + 16);
  const entries = [];
  let pos = cdOffset;

  for (let i = 0; i < entryCount; i++) {
    if (readU32(view, pos) !== 0x02014b50) throw new Error("Invalid ZIP central directory");
    const method = readU16(view, pos + 10);
    const modTime = readU16(view, pos + 12);
    const modDate = readU16(view, pos + 14);
    const crc = readU32(view, pos + 16);
    const compSize = readU32(view, pos + 20);
    const uncompSize = readU32(view, pos + 24);
    const nameLen = readU16(view, pos + 28);
    const extraLen = readU16(view, pos + 30);
    const commentLen = readU16(view, pos + 32);
    const localOffset = readU32(view, pos + 42);
    const nameBytes = bytes.subarray(pos + 46, pos + 46 + nameLen);
    const name = td.decode(nameBytes);

    if (readU32(view, localOffset) !== 0x04034b50) throw new Error("Invalid ZIP local header");
    const lNameLen = readU16(view, localOffset + 26);
    const lExtraLen = readU16(view, localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const rawCompressed = bytes.slice(dataStart, dataStart + compSize);

    entries.push({
      name,
      method,
      modTime,
      modDate,
      crc,
      compSize,
      uncompSize,
      rawCompressed,
      modifiedBytes: null,
    });
    pos += 46 + nameLen + extraLen + commentLen;
  }

  return entries;
}

export async function getEntryBytes(entry) {
  if (entry.modifiedBytes) return entry.modifiedBytes;
  if (entry.method === 0) return entry.rawCompressed;
  if (entry.method === 8) return inflateRaw(entry.rawCompressed);
  throw new Error(`Unsupported ZIP compression method ${entry.method} for ${entry.name}`);
}

export async function getEntryText(entry) {
  return td.decode(await getEntryBytes(entry));
}

export function setEntryText(entry, text) {
  entry.modifiedBytes = te.encode(text);
}

// Re-pack ZIP: untouched entries keep original rawCompressed bytes verbatim; modified entries use deflate-raw
export async function writeZip(entries) {
  const localParts = [];
  const cdParts = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = te.encode(entry.name);
    let method = entry.method ?? 8;
    let crc = entry.crc ?? 0;
    let uncompSize = entry.uncompSize ?? 0;
    let compBytes = entry.rawCompressed;

    if (entry.modifiedBytes) {
      const plain = entry.modifiedBytes;
      uncompSize = plain.length;
      crc = crc32(plain);
      if (plain.length === 0) {
        method = 0;
        compBytes = plain;
      } else {
        method = 8;
        compBytes = await deflateRaw(plain);
      }
    }

    const compSize = compBytes.length;
    const modTime = entry.modTime ?? 0;
    const modDate = entry.modDate ?? 0x5821; // 2024-01-01 fallback

    // Local File Header (30 bytes + name)
    const lh = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(lh.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true); // version needed
    lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
    lv.setUint16(8, method, true);
    lv.setUint16(10, modTime, true);
    lv.setUint16(12, modDate, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, compSize, true);
    lv.setUint32(22, uncompSize, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    lh.set(nameBytes, 30);

    // Central Directory Header (46 bytes + name)
    const cd = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, method, true);
    cv.setUint16(12, modTime, true);
    cv.setUint16(14, modDate, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, compSize, true);
    cv.setUint32(24, uncompSize, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    cd.set(nameBytes, 46);

    localParts.push(lh, compBytes);
    cdParts.push(cd);
    offset += lh.length + compBytes.length;
  }

  let cdSize = 0;
  for (const c of cdParts) cdSize += c.length;

  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const total = offset + cdSize + 22;
  const out = new Uint8Array(total);
  let p = 0;
  for (const part of localParts) { out.set(part, p); p += part.length; }
  for (const part of cdParts) { out.set(part, p); p += part.length; }
  out.set(eocd, p);
  return out;
}

export function createTextEntry(name, text) {
  return { name, modifiedBytes: te.encode(text), method: 8, modTime: 0, modDate: 0x5821 };
}
