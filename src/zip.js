// A small synchronous ZIP reader and writer for Office Open XML packages.
//
// Reading walks the central directory (data descriptors, ZIP64 sizes and
// offsets, UTF-8 names). Writing builds a fresh archive: entries passed
// through unchanged are copied byte for byte (local header, compressed data
// and data descriptor, in their original method); new or changed entries
// are written deflated with a small fixed-Huffman compressor, or stored when
// that is not smaller. Nothing between or after the entries of the input
// (old central directory, archive comment, gaps) is carried over, nor the
// comment an entry can have in the central directory, nor the extra fields
// that keep a file's times and owner (PERSONAL_EXTRA), also in copied entries.

import { inflate, InflateLimitError, sizeText } from './inflate.js';

export class ZipError extends Error {}

// A part, or all parts read together, would unpack to more than the
// reader's limits. Callers that skip unreadable parts let this one through.
export class ZipLimitError extends ZipError {
  constructor(message) {
    super(message);
    this.name = 'ZipLimitError';
  }
}

// Generous defaults: the parts metaset reads (docProps, relationships, the
// XML it scans for names) are far smaller than this in real files. The total
// grows with the file (perByte times its size): reading every picture of a
// deck full of photos unpacks about the file's own size, so a 600 MB deck
// must not meet a fixed 512 MB. A small crafted file still gets 512 MB.
export const ZIP_LIMITS = { maxPart: 256 * 1024 * 1024, maxTotal: 512 * 1024 * 1024, perByte: 4 };

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_EOCD = 0x06054b50;
const SIG_EOCD64 = 0x06064b50;
const SIG_LOC64 = 0x07064b50;
const SIG_DESCRIPTOR = 0x08074b50;
const MAX32 = 0xffffffff;

// ---------------------------------------------------------------- CRC-32

let CRC_TABLE = null;
export function crc32(data, crc = 0) {
  if (!CRC_TABLE) {
    CRC_TABLE = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      CRC_TABLE[n] = c >>> 0;
    }
  }
  crc = ~crc >>> 0;
  for (let i = 0; i < data.length; i++) crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  return ~crc >>> 0;
}

// ---------------------------------------------------------------- byte helpers

const u16 = (b, o) => b[o] | (b[o + 1] << 8);
const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
const u64 = (b, o) => u32(b, o) + u32(b, o + 4) * 0x100000000;

const utf8 = new TextEncoder();
const utf8Strict = new TextDecoder('utf-8', { fatal: true });

function decodeName(bytes, isUtf8) {
  if (isUtf8) return new TextDecoder('utf-8').decode(bytes);
  try {
    return utf8Strict.decode(bytes);
  } catch {
    return String.fromCharCode(...bytes); // not UTF-8: show as Latin-1
  }
}

class Out {
  constructor(size = 1 << 16) {
    this.buf = new Uint8Array(size);
    this.len = 0;
  }
  ensure(n) {
    if (this.len + n <= this.buf.length) return;
    let size = this.buf.length * 2;
    while (size < this.len + n) size *= 2;
    const b = new Uint8Array(size);
    b.set(this.buf.subarray(0, this.len));
    this.buf = b;
  }
  u8(v) {
    this.ensure(1);
    this.buf[this.len++] = v;
  }
  u16(v) {
    this.ensure(2);
    this.buf[this.len++] = v & 0xff;
    this.buf[this.len++] = (v >>> 8) & 0xff;
  }
  u32(v) {
    this.u16(v & 0xffff);
    this.u16((v >>> 16) & 0xffff);
  }
  u64(v) {
    this.u32(v % 0x100000000);
    this.u32(Math.floor(v / 0x100000000));
  }
  bytes(b) {
    this.ensure(b.length);
    this.buf.set(b, this.len);
    this.len += b.length;
  }
  result() {
    return this.buf.slice(0, this.len);
  }
}

// Extra-field blocks: [{ id, data }].
function parseExtra(b) {
  const out = [];
  for (let o = 0; o + 4 <= b.length; ) {
    const id = u16(b, o);
    const size = u16(b, o + 2);
    out.push({ id, data: b.subarray(o + 4, Math.min(b.length, o + 4 + size)) });
    o += 4 + size;
  }
  return out;
}

// Extra fields that describe the file on the computer it was zipped on: its
// modified, accessed and created times (NTFS 0x000A, extended timestamp
// 0x5455), the owner's user and group IDs (PKWARE Unix 0x000D, Info-ZIP Unix
// 0x5855, 0x7855, 0x7875, ASi Unix 0x756E) and the owner's Windows account
// (NT security descriptor 0x4453). No reader of an Office or OpenDocument
// file needs them; zip tools such as Info-ZIP's add them.
const PERSONAL_EXTRA = new Set([0x000a, 0x000d, 0x4453, 0x5455, 0x5855, 0x7855, 0x7875, 0x756e]);

function writeExtra(out, blocks) {
  for (const x of blocks) {
    out.u16(x.id);
    out.u16(x.data.length);
    out.bytes(x.data);
  }
}

// ---------------------------------------------------------------- reading

function findEocd(b) {
  const stop = Math.max(0, b.length - 22 - 0xffff);
  for (let o = b.length - 22; o >= stop; o--) {
    if (u32(b, o) === SIG_EOCD && o + 22 + u16(b, o + 20) <= b.length) return o;
  }
  for (let o = b.length - 22; o >= stop; o--) if (u32(b, o) === SIG_EOCD) return o; // comment length off
  return -1;
}

/**
 * Read a ZIP archive. Returns { entries, comment } where each entry is
 * { name, nameBytes, method, flags, crc, compressedSize, size, time, date,
 *   localOffset, dataOffset, rawEnd, versionMadeBy, versionNeeded,
 *   internalAttr, externalAttr, extra, comment, zip64 } and
 * entry.read() returns the uncompressed bytes (CRC-checked), and
 * entry.head(n) up to the first n of them (unchecked, outside the limits).
 * limits: { maxPart, maxTotal } in bytes (defaults in ZIP_LIMITS): the most
 * one entry may unpack to, and the most all read() calls together may.
 */
export function readZip(bytes, limits = {}) {
  const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const l = { ...ZIP_LIMITS, ...limits };
  const maxTotal = Math.max(l.maxTotal, l.perByte * b.length);
  const budget = { maxPart: l.maxPart, maxTotal, left: maxTotal };
  const eocd = findEocd(b);
  if (eocd < 0) throw new ZipError('not a ZIP archive (no end of central directory)');
  let count = u16(b, eocd + 10);
  let cdSize = u32(b, eocd + 12);
  let cdOffset = u32(b, eocd + 16);
  const comment = b.subarray(eocd + 22, Math.min(b.length, eocd + 22 + u16(b, eocd + 20)));
  if (eocd >= 20 && u32(b, eocd - 20) === SIG_LOC64) {
    const z = u64(b, eocd - 12);
    if (z + 56 <= b.length && u32(b, z) === SIG_EOCD64) {
      count = u64(b, z + 32);
      cdSize = u64(b, z + 40);
      cdOffset = u64(b, z + 48);
    }
  }
  // Data prepended to the archive (self-extractors) shifts every offset.
  let shift = 0;
  if (u32(b, cdOffset) !== SIG_CENTRAL && count > 0) {
    const guess = eocd - cdSize;
    if (guess >= 0 && u32(b, guess) === SIG_CENTRAL) shift = guess - cdOffset;
    else throw new ZipError('central directory not found');
  }

  const entries = [];
  let o = cdOffset + shift;
  for (let i = 0; i < count; i++) {
    if (o + 46 > b.length || u32(b, o) !== SIG_CENTRAL) throw new ZipError(`bad central directory record ${i}`);
    const flags = u16(b, o + 8);
    const nameLen = u16(b, o + 28);
    const extraLen = u16(b, o + 30);
    const commentLen = u16(b, o + 32);
    const nameBytes = b.slice(o + 46, o + 46 + nameLen);
    const extra = b.slice(o + 46 + nameLen, o + 46 + nameLen + extraLen);
    const e = {
      name: decodeName(nameBytes, (flags & 0x800) !== 0),
      nameBytes,
      versionMadeBy: u16(b, o + 4),
      versionNeeded: u16(b, o + 6),
      flags,
      method: u16(b, o + 10),
      time: u16(b, o + 12),
      date: u16(b, o + 14),
      crc: u32(b, o + 16),
      compressedSize: u32(b, o + 20),
      size: u32(b, o + 24),
      internalAttr: u16(b, o + 36),
      externalAttr: u32(b, o + 38),
      localOffset: u32(b, o + 42),
      extra,
      comment: b.slice(o + 46 + nameLen + extraLen, o + 46 + nameLen + extraLen + commentLen),
      zip64: { size: false, compressedSize: false, localOffset: false },
    };
    const z = parseExtra(extra).find((x) => x.id === 0x0001);
    if (z) {
      let p = 0;
      for (const key of ['size', 'compressedSize', 'localOffset']) {
        if (e[key] === MAX32 && p + 8 <= z.data.length) {
          e[key] = u64(z.data, p);
          e.zip64[key] = true;
          p += 8;
        }
      }
    }
    e.localOffset += shift;
    locate(b, e, budget);
    entries.push(e);
    o += 46 + nameLen + extraLen + commentLen;
  }
  checkOverlap(entries);
  return { entries, comment };
}

// Entries whose data overlap let a small file unpack the same bytes over
// and over (an overlapping zip bomb). Real archives never do this.
function checkOverlap(entries) {
  const sorted = entries.slice().sort((x, y) => x.localOffset - y.localOffset);
  for (let i = 1; i < sorted.length; i++) {
    const a = sorted[i - 1];
    const b = sorted[i];
    if (b.localOffset < a.dataOffset + a.compressedSize) {
      throw new ZipError(`${a.name} and ${b.name} share the same bytes in the archive. Real Office files never do this, so the file is damaged or built to unpack far more than its size.`);
    }
  }
}

// Find where an entry's data starts and where its raw record (local header,
// data, data descriptor) ends.
function locate(b, e, budget) {
  const lo = e.localOffset;
  if (lo + 30 > b.length || u32(b, lo) !== SIG_LOCAL) throw new ZipError(`${e.name}: bad local header`);
  const nameLen = u16(b, lo + 26);
  const extraLen = u16(b, lo + 28);
  e.dataOffset = lo + 30 + nameLen + extraLen;
  let end = e.dataOffset + e.compressedSize;
  if (end > b.length) throw new ZipError(`${e.name}: data runs past the end of the file`);
  if (e.flags & 0x08) {
    const localZip64 = parseExtra(b.subarray(lo + 30 + nameLen, e.dataOffset)).some((x) => x.id === 0x0001);
    const body = localZip64 || e.zip64.size || e.zip64.compressedSize ? 20 : 12;
    const withSig = end + 4 <= b.length && u32(b, end) === SIG_DESCRIPTOR;
    const sigLen = withSig ? 4 : 0;
    // A 32-bit descriptor in a zip64 archive (or the reverse) also happens.
    if (withSig && body === 20 && u32(b, end + 4) === e.crc && u32(b, end + 8) === e.compressedSize % 0x100000000 && u32(b, end + 16) !== e.size) end += 16;
    else end += sigLen + (body === 20 ? 20 : 12);
    e.rawEnd = Math.min(end, b.length);
  } else e.rawEnd = end;
  e.read = () => readEntry(b, e, budget);
  e.head = (n) => readHead(b, e, n);
}

// Up to the first n uncompressed bytes of an entry, without unpacking the
// rest and outside the budget: enough to tell a picture from a video.
// Empty when the entry cannot be read.
function readHead(b, e, n) {
  const raw = b.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
  if (e.flags & 0x01) return new Uint8Array(0);
  if (e.method === 0) return raw.slice(0, n);
  if (e.method !== 8) return new Uint8Array(0);
  try {
    // A stored deflate block writes up to 65535 bytes at once, so this limit
    // still leaves at least n bytes when the entry has them.
    // The zlib header (as in readEntry) so raw data is never taken for one.
    const z = new Uint8Array(raw.length + 2);
    z[0] = 0x78;
    z[1] = 0x01;
    z.set(raw, 2);
    return inflate(z, { max: n + 65535, partial: true }).slice(0, n);
  } catch {
    return new Uint8Array(0);
  }
}

function readEntry(b, e, budget) {
  if (e.flags & 0x01) throw new ZipError(`${e.name}: encrypted ZIP entries are not supported`);
  if (e.size > budget.maxPart) {
    throw new ZipLimitError(`${e.name} unpacks to ${sizeText(e.size)}, more than the ${sizeText(budget.maxPart)} metaset will read from one part.`);
  }
  if (e.size > budget.left) {
    throw new ZipLimitError(`The parts metaset reads from this file unpack to more than ${sizeText(budget.maxTotal)} together, more than it will hold in memory.`);
  }
  budget.left -= e.size;
  const raw = b.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
  let data;
  if (e.method === 0) data = raw.slice();
  else if (e.method === 8) {
    // Force raw-deflate decoding: a 2-byte zlib header the inflater skips.
    const z = new Uint8Array(raw.length + 2);
    z[0] = 0x78;
    z[1] = 0x01;
    z.set(raw, 2);
    try {
      // The declared size is the most it may unpack to; anything past it is
      // damage or a zip bomb, and would fail the size check below anyway.
      data = raw.length ? inflate(z, { max: e.size, size: e.size }) : new Uint8Array(0);
    } catch (err) {
      if (!(err instanceof InflateLimitError)) throw err;
      throw new ZipError(`${e.name} unpacks to more than the ${sizeText(e.size)} its header declares, so the file is damaged or built to exhaust memory.`);
    }
  } else throw new ZipError(`${e.name}: unsupported compression method ${e.method}`);
  if (data.length !== e.size) throw new ZipError(`${e.name}: size mismatch (${data.length} != ${e.size})`);
  if (crc32(data) !== e.crc) throw new ZipError(`${e.name}: CRC-32 mismatch`);
  return data;
}

// ---------------------------------------------------------------- deflate (fixed Huffman)

const LEN_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const LEN_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const DIST_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const DIST_EXTRA = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];

let LEN_CODE = null; // match length -> index into LEN_BASE
function lenTable() {
  if (!LEN_CODE) {
    LEN_CODE = new Uint8Array(259);
    for (let i = 0; i < 29; i++) {
      const top = i === 28 ? 258 : LEN_BASE[i + 1] - 1;
      for (let l = LEN_BASE[i]; l <= top; l++) LEN_CODE[l] = i;
    }
    LEN_CODE[258] = 28;
  }
  return LEN_CODE;
}

function distCode(d) {
  let i = 29;
  while (DIST_BASE[i] > d) i--;
  return i;
}

const reverse = (code, len) => {
  let r = 0;
  for (let i = 0; i < len; i++) {
    r = (r << 1) | (code & 1);
    code >>>= 1;
  }
  return r;
};

/** Raw DEFLATE (RFC 1951) with one fixed-Huffman block and greedy LZ77. */
export function deflateRaw(data) {
  const lens = lenTable();
  const out = new Out(Math.max(64, data.length >> 1));
  let bitBuf = 0;
  let bitCnt = 0;
  const bits = (v, n) => {
    bitBuf |= v << bitCnt;
    bitCnt += n;
    while (bitCnt >= 8) {
      out.u8(bitBuf & 0xff);
      bitBuf >>>= 8;
      bitCnt -= 8;
    }
  };
  const huff = (code, n) => bits(reverse(code, n), n);
  const lit = (sym) => {
    if (sym < 144) huff(0x30 + sym, 8);
    else if (sym < 256) huff(0x190 + sym - 144, 9);
    else if (sym < 280) huff(sym - 256, 7);
    else huff(0xc0 + sym - 280, 8);
  };

  bits(1, 1); // final block
  bits(1, 2); // fixed Huffman
  const WIN = 32768;
  const HASH = 1 << 15;
  const head = new Int32Array(HASH).fill(-1);
  const prev = new Int32Array(WIN);
  const hash = (i) => ((data[i] << 10) ^ (data[i + 1] << 5) ^ data[i + 2]) & (HASH - 1);
  const insert = (i) => {
    if (i + 2 >= data.length) return;
    const h = hash(i);
    prev[i & (WIN - 1)] = head[h];
    head[h] = i;
  };
  const n = data.length;
  let i = 0;
  while (i < n) {
    let bestLen = 0;
    let bestDist = 0;
    if (i + 2 < n) {
      let cand = head[hash(i)];
      let chain = 64;
      const maxLen = Math.min(258, n - i);
      while (cand >= 0 && i - cand <= WIN && chain-- > 0) {
        if (data[cand + bestLen] === data[i + bestLen]) {
          let l = 0;
          while (l < maxLen && data[cand + l] === data[i + l]) l++;
          if (l > bestLen) {
            bestLen = l;
            bestDist = i - cand;
            if (l === maxLen) break;
          }
        }
        const p = prev[cand & (WIN - 1)];
        if (p >= cand) break;
        cand = p;
      }
    }
    if (bestLen >= 3) {
      const li = lens[bestLen];
      lit(257 + li);
      if (LEN_EXTRA[li]) bits(bestLen - LEN_BASE[li], LEN_EXTRA[li]);
      const di = distCode(bestDist);
      huff(di, 5);
      if (DIST_EXTRA[di]) bits(bestDist - DIST_BASE[di], DIST_EXTRA[di]);
      for (let k = 0; k < bestLen; k++) insert(i + k);
      i += bestLen;
    } else {
      lit(data[i]);
      insert(i);
      i++;
    }
  }
  lit(256);
  if (bitCnt > 0) bits(0, 8 - bitCnt);
  return out.result();
}

// ---------------------------------------------------------------- writing

// 1980-01-01 00:00, what Office itself writes for every part.
export const DOS_EPOCH = { time: 0, date: (0 << 9) | (1 << 5) | 1 };

// The 0xA220 extra field Office puts in some local headers ("growth hint"):
// a 0xA028 signature, the padding size, then that many zero bytes, so the
// part can grow in place. Excel writes 512 for [Content_Types].xml and
// _rels/.rels and 256 for docProps/core.xml and docProps/app.xml.
export function growthHint(padding) {
  const b = new Uint8Array(8 + padding);
  b.set([0x20, 0xa2, (padding + 4) & 0xff, (padding + 4) >>> 8, 0x28, 0xa0, padding & 0xff, padding >>> 8]);
  return b;
}

/**
 * Write a ZIP archive. items: array of
 *   { entry }                     an entry from readZip of `source`, copied byte for byte
 *   { name, data, time?, date?, method? }   a new entry (method 8 or 0; default: smaller)
 *     with optionally versionMadeBy (default 20), flags (added to the UTF-8
 *     flag; default 0) and localExtra (bytes for the local header only)
 * Returns a Uint8Array.
 */
export function writeZip(items, source) {
  const src = source ? (source instanceof Uint8Array ? source : new Uint8Array(source)) : null;
  const out = new Out(src ? src.length + 4096 : 1 << 16);
  const central = [];

  for (const item of items) {
    const offset = out.len;
    if (item.entry) {
      const e = item.entry;
      if (!src) throw new ZipError('writeZip: copying an entry needs the source bytes');
      // Byte for byte, unless the local header has extra fields to leave out.
      const head = e.localOffset + 30 + u16(src, e.localOffset + 26);
      const local = parseExtra(src.subarray(head, e.dataOffset));
      const keep = local.filter((x) => !PERSONAL_EXTRA.has(x.id));
      if (keep.length === local.length) out.bytes(src.subarray(e.localOffset, e.rawEnd));
      else {
        const header = src.slice(e.localOffset, head);
        const extra = new Out(64);
        writeExtra(extra, keep);
        header[28] = extra.len & 0xff;
        header[29] = extra.len >>> 8;
        out.bytes(header);
        out.bytes(extra.result());
        out.bytes(src.subarray(e.dataOffset, e.rawEnd));
      }
      central.push({ ...e, localOffset: offset, zip64: { ...e.zip64 } });
      continue;
    }
    const data = item.data instanceof Uint8Array ? item.data : utf8.encode(String(item.data));
    const nameBytes = utf8.encode(item.name);
    const crc = crc32(data);
    let method = item.method;
    let body = data;
    if (method !== 0) {
      const d = deflateRaw(data);
      if (method === 8 || d.length < data.length) {
        method = 8;
        body = d;
      } else method = 0;
    }
    if (body.length >= MAX32 || data.length >= MAX32) throw new ZipError(`${item.name}: too large`);
    const flags = (nameBytes.some((x) => x > 0x7f) ? 0x800 : 0) | (item.flags ?? 0);
    const localExtra = item.localExtra ?? new Uint8Array(0);
    const time = item.time ?? DOS_EPOCH.time;
    const date = item.date ?? DOS_EPOCH.date;
    out.u32(SIG_LOCAL);
    out.u16(20);
    out.u16(flags);
    out.u16(method);
    out.u16(time);
    out.u16(date);
    out.u32(crc);
    out.u32(body.length);
    out.u32(data.length);
    out.u16(nameBytes.length);
    out.u16(localExtra.length);
    out.bytes(nameBytes);
    out.bytes(localExtra);
    out.bytes(body);
    central.push({
      nameBytes, versionMadeBy: item.versionMadeBy ?? 20, versionNeeded: 20, flags, method, time, date, crc,
      compressedSize: body.length, size: data.length, internalAttr: 0, externalAttr: 0,
      localOffset: offset, extra: new Uint8Array(0), comment: new Uint8Array(0),
      zip64: { size: false, compressedSize: false, localOffset: false },
    });
  }

  const cdStart = out.len;
  for (const e of central) {
    const z = {};
    for (const key of ['size', 'compressedSize', 'localOffset']) z[key] = e.zip64[key] || e[key] >= MAX32;
    const z64 = new Out(32);
    for (const key of ['size', 'compressedSize', 'localOffset']) if (z[key]) z64.u64(e[key]);
    const kept = parseExtra(e.extra).filter((x) => x.id !== 0x0001 && !PERSONAL_EXTRA.has(x.id));
    const extra = new Out(64);
    if (z64.len) writeExtra(extra, [{ id: 0x0001, data: z64.result() }]);
    writeExtra(extra, kept);
    out.u32(SIG_CENTRAL);
    out.u16(e.versionMadeBy);
    out.u16(e.versionNeeded);
    out.u16(e.flags);
    out.u16(e.method);
    out.u16(e.time);
    out.u16(e.date);
    out.u32(e.crc);
    out.u32(z.compressedSize ? MAX32 : e.compressedSize);
    out.u32(z.size ? MAX32 : e.size);
    out.u16(e.nameBytes.length);
    out.u16(extra.len);
    out.u16(0); // no entry comment: a writer can put any text there
    out.u16(0);
    out.u16(e.internalAttr);
    out.u32(e.externalAttr);
    out.u32(z.localOffset ? MAX32 : e.localOffset);
    out.bytes(e.nameBytes);
    out.bytes(extra.result());
  }
  const cdEnd = out.len;
  const cdLen = cdEnd - cdStart;
  const need64 = central.length >= 0xffff || cdStart >= MAX32 || cdLen >= MAX32;
  if (need64) {
    out.u32(SIG_EOCD64);
    out.u64(44);
    out.u16(45);
    out.u16(45);
    out.u32(0);
    out.u32(0);
    out.u64(central.length);
    out.u64(central.length);
    out.u64(cdLen);
    out.u64(cdStart);
    out.u32(SIG_LOC64);
    out.u32(0);
    out.u64(cdEnd);
    out.u32(1);
  }
  out.u32(SIG_EOCD);
  out.u16(0);
  out.u16(0);
  out.u16(need64 ? 0xffff : central.length);
  out.u16(need64 ? 0xffff : central.length);
  out.u32(need64 ? MAX32 : cdLen);
  out.u32(need64 ? MAX32 : cdStart);
  out.u16(0); // no archive comment
  return out.result();
}
