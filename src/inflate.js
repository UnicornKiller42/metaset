// A small synchronous inflate (RFC 1950 zlib / RFC 1951 deflate), so the
// core stays synchronous in the browser and in Node without dependencies.
// It is lenient the way PDF readers are: a missing or wrong Adler-32
// checksum and data cut off mid-block return what was decoded so far.

const LEN_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const LEN_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const DIST_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const DIST_EXTRA = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

class Truncated extends Error {}

// Thrown when the output would grow past the caller's limit. A few hundred
// bytes of deflate data can unpack to gigabytes, so every caller sets one.
export class InflateLimitError extends Error {
  constructor(limit) {
    super(`The compressed data unpacks to more than ${sizeText(limit)}, more than metaset will hold in memory.`);
    this.name = 'InflateLimitError';
    this.limit = limit;
  }
}

// 256 MB by default: far above any metadata, object or cross-reference stream.
export const MAX_INFLATE = 256 * 1024 * 1024;

export function sizeText(n) {
  if (n >= 1024 * 1024) return `${+(n / (1024 * 1024)).toFixed(1)} MB`;
  if (n >= 1024) return `${+(n / 1024).toFixed(1)} KB`;
  return n === 1 ? '1 byte' : `${n} bytes`;
}

// Canonical Huffman table: counts per length and symbols sorted by code.
function huffman(lengths, n) {
  const counts = new Uint16Array(16);
  for (let i = 0; i < n; i++) counts[lengths[i]]++;
  counts[0] = 0;
  const offs = new Uint16Array(16);
  for (let i = 1; i < 16; i++) offs[i] = offs[i - 1] + counts[i - 1];
  const symbols = new Uint16Array(n);
  for (let i = 0; i < n; i++) if (lengths[i]) symbols[offs[lengths[i]]++] = i;
  return { counts, symbols };
}

let FIXED_LIT = null;
let FIXED_DIST = null;
function fixedTables() {
  if (!FIXED_LIT) {
    const l = new Uint8Array(288);
    l.fill(8, 0, 144);
    l.fill(9, 144, 256);
    l.fill(7, 256, 280);
    l.fill(8, 280, 288);
    FIXED_LIT = huffman(l, 288);
    FIXED_DIST = huffman(new Uint8Array(30).fill(5), 30);
  }
  return [FIXED_LIT, FIXED_DIST];
}

class Output {
  constructor(size, max) {
    this.max = max;
    this.buf = new Uint8Array(Math.min(max, Math.max(1024, size)));
    this.len = 0;
  }
  ensure(n) {
    if (this.len + n <= this.buf.length) return;
    if (this.len + n > this.max) throw new InflateLimitError(this.max);
    let cap = this.buf.length * 2;
    while (cap < this.len + n) cap *= 2;
    cap = Math.min(cap, this.max);
    const b = new Uint8Array(cap);
    b.set(this.buf.subarray(0, this.len));
    this.buf = b;
  }
  push(byte) {
    this.ensure(1);
    this.buf[this.len++] = byte;
  }
  copy(dist, len) {
    if (dist > this.len) throw new Error('inflate: distance too far back');
    this.ensure(len);
    const b = this.buf;
    for (let i = 0, p = this.len - dist; i < len; i++) b[this.len++] = b[p + i];
  }
}

// Raw deflate data from `src` starting at byte `start`.
function inflateRaw(src, start, out) {
  let pos = start;
  let bitBuf = 0;
  let bitCnt = 0;
  const bits = (n) => {
    while (bitCnt < n) {
      if (pos >= src.length) throw new Truncated();
      bitBuf |= src[pos++] << bitCnt;
      bitCnt += 8;
    }
    const v = bitBuf & ((1 << n) - 1);
    bitBuf >>>= n;
    bitCnt -= n;
    return v;
  };
  const decode = (t) => {
    let code = 0, first = 0, index = 0;
    for (let len = 1; len < 16; len++) {
      code |= bits(1);
      const count = t.counts[len];
      if (code - count < first) return t.symbols[index + (code - first)];
      index += count;
      first += count;
      first <<= 1;
      code <<= 1;
    }
    throw new Error('inflate: bad code');
  };
  let last = 0;
  while (!last) {
    last = bits(1);
    const type = bits(2);
    if (type === 0) {
      bitBuf = 0;
      bitCnt = 0;
      if (pos + 4 > src.length) throw new Truncated();
      const len = src[pos] | (src[pos + 1] << 8);
      pos += 4;
      const n = Math.min(len, src.length - pos);
      out.ensure(n);
      out.buf.set(src.subarray(pos, pos + n), out.len);
      out.len += n;
      pos += n;
      if (n < len) throw new Truncated();
    } else if (type === 1 || type === 2) {
      let lit, dist;
      if (type === 1) [lit, dist] = fixedTables();
      else {
        const hlit = bits(5) + 257;
        const hdist = bits(5) + 1;
        const hclen = bits(4) + 4;
        const cl = new Uint8Array(19);
        for (let i = 0; i < hclen; i++) cl[CL_ORDER[i]] = bits(3);
        const clt = huffman(cl, 19);
        const lens = new Uint8Array(hlit + hdist);
        for (let i = 0; i < hlit + hdist; ) {
          const sym = decode(clt);
          if (sym < 16) lens[i++] = sym;
          else {
            let rep, val = 0;
            if (sym === 16) {
              if (!i) throw new Error('inflate: repeat with no previous length');
              val = lens[i - 1];
              rep = 3 + bits(2);
            } else if (sym === 17) rep = 3 + bits(3);
            else rep = 11 + bits(7);
            if (i + rep > hlit + hdist) throw new Error('inflate: too many lengths');
            lens.fill(val, i, i + rep);
            i += rep;
          }
        }
        lit = huffman(lens.subarray(0, hlit), hlit);
        dist = huffman(lens.subarray(hlit), hdist);
      }
      for (;;) {
        const sym = decode(lit);
        if (sym < 256) out.push(sym);
        else if (sym === 256) break;
        else {
          const li = sym - 257;
          if (li >= 29) throw new Error('inflate: bad length symbol');
          const len = LEN_BASE[li] + bits(LEN_EXTRA[li]);
          const di = decode(dist);
          if (di >= 30) throw new Error('inflate: bad distance symbol');
          out.copy(DIST_BASE[di] + bits(DIST_EXTRA[di]), len);
        }
      }
    } else throw new Error('inflate: bad block type');
  }
  return pos - (bitCnt >> 3); // the first byte after the stream
}

// Inflate zlib data (or raw deflate when there is no valid zlib header).
// Throws only when nothing at all could be decoded, or with
// InflateLimitError when the output would pass `max` bytes. `size` is the
// expected output size, when known, so the buffer is allocated once.
// partial: at the limit, return what was unpacked so far instead of throwing
// (to look at the first bytes of a part without unpacking all of it).
// used: an object whose `end` is set to where the stream ended in src, only
// when it ended cleanly (not cut off, damaged or stopped at the limit).
export function inflate(src, { max = MAX_INFLATE, size = 0, partial = false, used = null } = {}) {
  if (!(src instanceof Uint8Array)) src = new Uint8Array(src);
  const out = new Output(size || src.length * 4, max);
  const zlib = src.length >= 2 && (src[0] & 0x0f) === 8 && ((src[0] << 8) | src[1]) % 31 === 0;
  try {
    const end = inflateRaw(src, zlib ? 2 : 0, out);
    if (used) used.end = end;
  } catch (err) {
    if (err instanceof InflateLimitError && !partial) throw err;
    if (!(err instanceof Truncated) && out.len === 0) throw err;
  }
  if (out.len === out.buf.length) return out.buf;
  return out.buf.slice(0, out.len);
}
