// A TIFF can keep a reduced-resolution copy of its picture (NewSubfileType
// 254 with bit 0 set): as the next IFD in the chain (IFD1, as cameras and
// scanners write it) or in SubIFDs. Like a JPEG's EXIF or JFIF thumbnail, it
// can show the picture as it was before a crop or an edit. metaset reports
// it as a thumbnail and, without moving any offset of the main picture,
// unlinks its IFD and zeroes the IFD, its values and its strips or tiles.
// Full-resolution pages of a multi-page TIFF (bit 0 clear, or bit 1 set for
// a page) stay, and so does a DNG, whose previews the format expects.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { tiffMetadata, stripTiff } from '../src/image-meta.js';

const L = (s) => Buffer.from(s, 'latin1');
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));
const MAIN = L('MAIN-PICTURE-PIXELS!'); // 20 bytes
const THUMB = L('THUMB-BEFORE-CROP'); // 17 bytes

// A classic TIFF from pages: { tags: [[tag, type, numbers | string]], strip,
// subs: [pages] }. Each page gets StripOffsets and StripByteCounts for its
// strip; subs become a SubIFDs (330) entry. The chain links the top pages.
function buildTiff(le, pages) {
  const out = new Uint8Array(4096);
  const u16 = (o, v) => out.set(le ? [v & 0xff, v >> 8] : [v >> 8, v & 0xff], o);
  const u32 = (o, v) => out.set(le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff], o);
  out.set(le ? [0x49, 0x49] : [0x4d, 0x4d]);
  u16(2, 42);
  let end = 8;
  const put = (bytes) => {
    const at = end;
    out.set(bytes, at);
    end += bytes.length + (bytes.length % 2);
    return at;
  };
  const place = (page) => {
    const strip = put(page.strip);
    const subs = (page.subs ?? []).map(place);
    const tags = [...page.tags, [273, 4, [strip]], [279, 4, [page.strip.length]]];
    if (subs.length) tags.push([330, 4, subs]);
    tags.sort((a, b) => a[0] - b[0]);
    const values = tags.map(([, type, v]) => {
      if (typeof v === 'string') return new Uint8Array([...L(v), 0]);
      const w = type === 3 ? 2 : 4;
      const b = new Uint8Array(v.length * w);
      v.forEach((n, k) => b.set(w === 2 ? (le ? [n & 0xff, n >> 8] : [n >> 8, n & 0xff])
        : le ? [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, n >>> 24] : [n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff], k * w));
      return b;
    });
    const far = values.map((b) => (b.length > 4 ? put(b) : null));
    const at = end;
    end = at + 2 + tags.length * 12 + 4;
    u16(at, tags.length);
    tags.forEach(([tag, type], i) => {
      const e = at + 2 + i * 12;
      u16(e, tag);
      u16(e + 2, type);
      u32(e + 4, values[i].length / (type === 2 ? 1 : type === 3 ? 2 : 4));
      if (far[i] === null) out.set(values[i], e + 8);
      else u32(e + 8, far[i]);
    });
    page.at = at;
    return at;
  };
  let prev = 4;
  for (const page of pages) {
    const at = place(page);
    u32(prev, at);
    prev = at + 2 + (le ? out[at] | (out[at + 1] << 8) : (out[at] << 8) | out[at + 1]) * 12;
  }
  return out.slice(0, end);
}

// The IFDs a reader finds: the chain, and the SubIFDs of each.
function readIfds(d) {
  const le = d[0] === 0x49;
  const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
  const u32 = (o) => (le ? (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0 : ((d[o] << 24) | (d[o + 1] << 16) | (d[o + 2] << 8) | d[o + 3]) >>> 0);
  const read = (at) => {
    const tags = {};
    for (let n = 0; n < u16(at); n++) {
      const e = at + 2 + n * 12;
      const type = u16(e + 2);
      const count = u32(e + 4);
      const w = type === 3 ? 2 : 4;
      const off = count * w > 4 ? u32(e + 8) : e + 8;
      tags[u16(e)] = Array.from({ length: count }, (_, k) => (w === 2 ? u16(off + k * 2) : u32(off + k * 4)));
    }
    return { at, tags, subs: (tags[330] ?? []).map(read), strip: d.subarray(tags[273][0], tags[273][0] + tags[279][0]) };
  };
  const chain = [];
  for (let at = u32(4); at; at = u32(at + 2 + u16(at) * 12)) chain.push(read(at));
  return chain;
}

const PICTURE = [[256, 3, [4]], [257, 3, [5]], [258, 3, [8]], [259, 3, [1]], [262, 3, [1]], [277, 3, [1]], [278, 3, [5]]];
const THUMBNAIL = () => ({ tags: [[254, 4, [1]], [256, 3, [2]], [257, 3, [2]], [258, 3, [8]], [259, 3, [1]], [262, 3, [1]], [270, 2, 'Thumb caption'], [277, 3, [1]], [278, 3, [2]]], strip: THUMB });

for (const le of [true, false]) {
  const order = le ? 'II' : 'MM';

  test(`a thumbnail in IFD1 is reported, unlinked and zeroed (${order})`, () => {
    const pages = [{ tags: PICTURE, strip: MAIN }, THUMBNAIL()];
    const d = buildTiff(le, pages);
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
    const out = stripTiff(d);
    assert.ok(out, 'stripped');
    assert.equal(out.length, d.length, 'no byte moves');
    assert.ok(!has(out, 'THUMB-BEFORE'), 'the thumbnail strip is zeroed');
    assert.ok(!has(out, 'Thumb caption'), 'its values are zeroed');
    const chain = readIfds(out);
    assert.equal(chain.length, 1, 'IFD1 is unlinked');
    assert.equal(chain[0].at, pages[0].at, 'IFD0 stays where it was');
    assert.deepEqual(Buffer.from(chain[0].strip), MAIN, 'the picture stays');
    const ifd0 = pages[0].at;
    const size = 2 + PICTURE.length * 12 + 24;
    assert.deepEqual(Buffer.from(out.subarray(ifd0, ifd0 + size)), Buffer.from(d.subarray(ifd0, ifd0 + size)), 'the entries of IFD0 stay');
    assert.ok(out.subarray(pages[1].at, pages[1].at + 2 + 11 * 12 + 4).every((b) => b === 0), 'the thumbnail IFD is zeroed');
    assert.deepEqual(tiffMetadata(out), []);
    assert.equal(stripTiff(out), null);
  });

  test(`a thumbnail in IFD1 goes with the text tags of IFD0 (${order})`, () => {
    const d = buildTiff(le, [{ tags: [...PICTURE, [315, 2, 'Jane Doe']], strip: MAIN }, THUMBNAIL()]);
    assert.deepEqual(tiffMetadata(d).sort(), ['EXIF', 'thumbnail']);
    const out = stripTiff(d);
    assert.ok(!has(out, 'Jane Doe') && !has(out, 'THUMB-BEFORE'));
    const chain = readIfds(out);
    assert.equal(chain.length, 1);
    assert.equal(chain[0].tags[315], undefined);
    assert.deepEqual(Buffer.from(chain[0].strip), MAIN);
  });

  test(`a thumbnail in SubIFDs is reported and its entry goes (${order})`, () => {
    const pages = [{ tags: PICTURE, strip: MAIN, subs: [THUMBNAIL()] }];
    const d = buildTiff(le, pages);
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
    const out = stripTiff(d);
    assert.equal(out.length, d.length);
    assert.ok(!has(out, 'THUMB-BEFORE') && !has(out, 'Thumb caption'));
    const [ifd0, ...rest] = readIfds(out);
    assert.equal(rest.length, 0);
    assert.equal(ifd0.at, pages[0].at);
    assert.equal(ifd0.tags[330], undefined, 'the SubIFDs entry goes');
    assert.deepEqual(Buffer.from(ifd0.strip), MAIN);
    assert.deepEqual(tiffMetadata(out), []);
  });

  test(`a thumbnail next to a full-resolution SubIFD: only the thumbnail goes (${order})`, () => {
    const full = { tags: [[254, 4, [0]], ...PICTURE], strip: L('SUBIFD-FULL-PAGE') };
    const pages = [{ tags: PICTURE, strip: MAIN, subs: [THUMBNAIL(), full] }];
    const d = buildTiff(le, pages);
    const out = stripTiff(d);
    assert.ok(!has(out, 'THUMB-BEFORE'));
    const [ifd0] = readIfds(out);
    assert.deepEqual(ifd0.tags[330], [full.at], 'SubIFDs now holds the full page alone');
    assert.deepEqual(Buffer.from(ifd0.subs[0].strip), L('SUBIFD-FULL-PAGE'));
    assert.deepEqual(tiffMetadata(out), []);
  });

  test(`a two-page TIFF of full-resolution pages stays as it is (${order})`, () => {
    for (const types of [[null, [0]], [[2], [2]], [[2], [3]]]) {
      const page = (t, s) => ({ tags: t ? [[254, 4, t], ...PICTURE] : PICTURE, strip: L(s) });
      const d = buildTiff(le, [page(types[0], 'FIRST-PAGE-PIXELS'), page(types[1], 'SECOND-PAGE-PIXEL')]);
      assert.deepEqual(tiffMetadata(d), [], JSON.stringify(types));
      assert.equal(stripTiff(d), null);
    }
    // With an artist on page 2, that tag goes and both pages stay linked.
    const d = buildTiff(le, [{ tags: [[254, 4, [2]], ...PICTURE], strip: L('FIRST-PAGE-PIXELS') },
      { tags: [[254, 4, [2]], ...PICTURE, [315, 2, 'Jane Doe']], strip: L('SECOND-PAGE-PIXEL') }]);
    const chain = readIfds(stripTiff(d));
    assert.equal(chain.length, 2);
    assert.deepEqual(Buffer.from(chain[1].strip), L('SECOND-PAGE-PIXEL'));
  });

  test(`a DNG keeps its previews (${order})`, () => {
    const dng = [[50706, 1, [1, 4, 0, 0]]];
    const raw = { tags: [[254, 4, [0]], ...PICTURE], strip: L('DNG-RAW-SENSOR-DATA!') };
    const d = buildTiff(le, [{ tags: [[254, 4, [1]], ...PICTURE, ...dng.map(([t]) => [t, 4, [0x01040000]])], strip: MAIN, subs: [raw, THUMBNAIL()] }, THUMBNAIL()]);
    assert.ok(!tiffMetadata(d).includes('thumbnail'));
    const out = stripTiff(d) ?? d;
    assert.ok(has(out, 'THUMB-BEFORE') && has(out, 'DNG-RAW-SENSOR'));
    assert.equal(readIfds(out).length, 2);
  });
}

// Pointers that other IFDs keep into a thumbnail, and the tags that say what
// a page is: a saved file never points into zeroed bytes.
const setU32 = (d, le, o, v) => d.set(le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff], o);
const nextAt = (d, le, at) => at + 2 + (le ? d[at] | (d[at + 1] << 8) : (d[at] << 8) | d[at + 1]) * 12;

for (const le of [true, false]) {
  const order = le ? 'II' : 'MM';

  test(`a thumbnail that is both IFD1 and a SubIFD is unlinked from both (${order})`, () => {
    const thumb = THUMBNAIL();
    const pages = [{ tags: PICTURE, strip: MAIN, subs: [thumb] }];
    const d = buildTiff(le, pages);
    setU32(d, le, nextAt(d, le, pages[0].at), thumb.at);
    assert.equal(readIfds(d).length, 2);
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
    const out = stripTiff(d);
    assert.ok(!has(out, 'THUMB-BEFORE'));
    const chain = readIfds(out);
    assert.equal(chain.length, 1, 'IFD0 no longer points at the zeroed IFD');
    assert.equal(chain[0].tags[330], undefined);
    assert.deepEqual(Buffer.from(chain[0].strip), MAIN);
  });

  test(`a thumbnail in IFD1 whose next IFD is itself ends the chain (${order})`, () => {
    const pages = [{ tags: PICTURE, strip: MAIN }, THUMBNAIL()];
    const d = buildTiff(le, pages);
    setU32(d, le, nextAt(d, le, pages[1].at), pages[1].at);
    const out = stripTiff(d);
    assert.ok(out && !has(out, 'THUMB-BEFORE'));
    assert.equal(readIfds(out).length, 1);
  });

  test(`NewSubfileType decides when SubfileType disagrees (${order})`, () => {
    const page = (t, s) => ({ tags: [...t, ...PICTURE].sort((a, b) => a[0] - b[0]), strip: L(s) });
    // A full-resolution page by NewSubfileType, though its SubfileType says reduced.
    let d = buildTiff(le, [page([], 'FIRST-PAGE-PIXELS'), page([[254, 4, [0]], [255, 3, [2]]], 'SECOND-PAGE-PIXEL')]);
    assert.deepEqual(tiffMetadata(d), []);
    assert.equal(stripTiff(d), null);
    // A thumbnail by NewSubfileType, though its SubfileType says full.
    d = buildTiff(le, [page([], 'FIRST-PAGE-PIXELS'), page([[254, 4, [1]], [255, 3, [1]]], 'THUMB-BEFORE-CROP')]);
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
    // SubfileType alone still counts.
    d = buildTiff(le, [page([], 'FIRST-PAGE-PIXELS'), page([[255, 3, [2]]], 'THUMB-BEFORE-CROP')]);
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
  });

  test(`a thumbnail sharing the EXIF IFD of IFD0 leaves IFD0 a cleaned EXIF IFD (${order})`, () => {
    // IFD0's EXIF IFD, which the SubIFD thumbnail points to as well.
    const thumb = THUMBNAIL();
    const pages = [{ tags: [...PICTURE, [34665, 4, [0]]], strip: MAIN, subs: [thumb] }];
    const d = buildTiff(le, pages);
    const exif = d.length;
    const ex = new Uint8Array(2 + 2 * 12 + 4);
    const w16 = (o, v) => ex.set(le ? [v & 0xff, v >> 8] : [v >> 8, v & 0xff], o);
    w16(0, 2);
    w16(2, 0x9000); w16(4, 7); ex.set(le ? [4, 0, 0, 0] : [0, 0, 0, 4], 6); ex.set(L('0232'), 10);
    w16(14, 0xa002); w16(16, 3); ex.set(le ? [1, 0, 0, 0] : [0, 0, 0, 1], 18); w16(22, 4);
    const e = Buffer.concat([Buffer.from(d), Buffer.from(ex)]);
    const u16 = (o) => (le ? e[o] | (e[o + 1] << 8) : (e[o] << 8) | e[o + 1]);
    for (let n = 0; n < u16(pages[0].at); n++) if (u16(pages[0].at + 2 + n * 12) === 34665) setU32(e, le, pages[0].at + 2 + n * 12 + 8, exif);
    // The thumbnail gets the same EXIF pointer in place of its caption.
    for (let n = 0; n < u16(thumb.at); n++) {
      const at = thumb.at + 2 + n * 12;
      if (u16(at) === 270) {
        e.set(le ? [0x69, 0x87, 4, 0, 1, 0, 0, 0] : [0x87, 0x69, 0, 4, 0, 0, 0, 1], at);
        setU32(e, le, at + 8, exif);
      }
    }
    const out = stripTiff(new Uint8Array(e));
    assert.ok(out && !has(out, 'THUMB-BEFORE'));
    const o16 = (o) => (le ? out[o] | (out[o + 1] << 8) : (out[o] << 8) | out[o + 1]);
    assert.equal(o16(exif), 2, 'the EXIF IFD IFD0 points to keeps its entries');
    assert.equal(o16(exif + 2), 0x9000);
  });

  test(`SubIFDs of two SHORT offsets in the entry lose the thumbnail (${order})`, () => {
    const full = { tags: [[254, 4, [0]], ...PICTURE], strip: L('SUBIFD-FULL-PAGE') };
    const thumb = THUMBNAIL();
    const pages = [{ tags: PICTURE, strip: MAIN, subs: [thumb, full] }];
    const d = buildTiff(le, pages);
    const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
    const w16 = (o, v) => d.set(le ? [v & 0xff, v >> 8] : [v >> 8, v & 0xff], o);
    for (let n = 0; n < u16(pages[0].at); n++) {
      const at = pages[0].at + 2 + n * 12;
      if (u16(at) === 330) {
        w16(at + 2, 3);
        w16(at + 8, thumb.at);
        w16(at + 10, full.at);
      }
    }
    assert.ok(thumb.at < 0x10000 && full.at < 0x10000);
    const out = stripTiff(d);
    assert.ok(out, 'stripped');
    assert.ok(!has(out, 'THUMB-BEFORE'));
    assert.deepEqual(readIfds(out)[0].tags[330], [full.at]);
  });
}

for (const le of [true, false]) {
  const order = le ? 'II' : 'MM';

  test(`a later page's SubIFDs that hold the IFD1 thumbnail lose it too (${order})`, () => {
    const thumb = THUMBNAIL();
    const page2 = { tags: [[254, 4, [2]], ...PICTURE], strip: L('SECOND-PAGE-PIXEL'), subs: [{ tags: [[254, 4, [0]], ...PICTURE], strip: L('PLACEHOLDER-SUB') }] };
    const pages = [{ tags: PICTURE, strip: MAIN }, thumb, page2];
    const d = buildTiff(le, pages);
    // page 2's SubIFDs entry points at the thumbnail, IFD1.
    const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
    for (let n = 0; n < u16(page2.at); n++) if (u16(page2.at + 2 + n * 12) === 330) setU32(d, le, page2.at + 2 + n * 12 + 8, thumb.at);
    const out = stripTiff(d);
    assert.ok(!has(out, 'THUMB-BEFORE'));
    const chain = readIfds(out);
    assert.equal(chain.length, 2);
    assert.equal(chain[1].tags[330], undefined, 'the SubIFDs entry goes');
    assert.deepEqual(Buffer.from(chain[1].strip), L('SECOND-PAGE-PIXEL'));
  });

  // An IFD1 thumbnail is often an old-style JPEG (Compression 6), kept by
  // JPEGInterchangeFormat (513) and its length (514) rather than strips.
  // Those bytes go with it; a JPEG the kept picture also points to stays.
  const withJpeg = (pages, page, jpeg, shared) => {
    const d = buildTiff(le, pages);
    const out = new Uint8Array(d.length + jpeg.length + 1);
    out.set(d);
    out.set(jpeg, d.length);
    const at = shared ?? d.length;
    const u32 = (o, v) => out.set(le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff], o);
    const tag = (o) => (le ? out[o] | (out[o + 1] << 8) : (out[o] << 8) | out[o + 1]);
    for (let n = 0; n < tag(page.at); n++) {
      const e = page.at + 2 + n * 12;
      if (tag(e) === 513) u32(e + 8, at);
      if (tag(e) === 514) u32(e + 8, jpeg.length);
    }
    return out;
  };
  const JPEG_THUMBNAIL = () => ({ tags: [[254, 4, [1]], [256, 3, [2]], [257, 3, [2]], [259, 3, [6]], [513, 4, [0]], [514, 4, [0]]], strip: L('X') });

  test(`an old-style JPEG thumbnail in IFD1 loses its JPEG bytes (${order})`, () => {
    const pages = [{ tags: PICTURE, strip: MAIN }, JPEG_THUMBNAIL()];
    const d = withJpeg(pages, pages[1], L('JPEG-THUMB-BEFORE-CROP'));
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
    const out = stripTiff(d);
    assert.equal(out.length, d.length);
    assert.ok(!has(out, 'JPEG-THUMB-BEFORE'), 'the JPEG is zeroed');
    const chain = readIfds(out);
    assert.equal(chain.length, 1);
    assert.deepEqual(Buffer.from(chain[0].strip), MAIN);
  });

  test(`a JPEG the kept picture also points to stays (${order})`, () => {
    const jpeg = L('MAIN-OLD-STYLE-JPEG!');
    const main = { tags: [...PICTURE, [513, 4, [0]], [514, 4, [0]]], strip: MAIN };
    const pages = [main, JPEG_THUMBNAIL()];
    const base = buildTiff(le, pages).length;
    const d = withJpeg(pages, pages[1], jpeg, base);
    const both = withJpeg(pages, main, jpeg, base);
    both.set(d.subarray(pages[1].at, pages[1].at + 2 + 6 * 12 + 4), pages[1].at);
    const out = stripTiff(both);
    assert.ok(has(out, 'MAIN-OLD-STYLE-JPEG!'), 'the JPEG of IFD0 stays');
    assert.equal(readIfds(out).length, 1);
  });
}

// A next-IFD offset or a SubIFDs list that metaset rewrites never points
// back to an IFD it already read, so the saved chain always ends.
function boundedChain(d, le) {
  const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
  const u32 = (o) => (le ? (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0 : ((d[o] << 24) | (d[o + 1] << 16) | (d[o + 2] << 8) | d[o + 3]) >>> 0);
  const chain = [];
  for (let at = u32(4); at && chain.length < 8; at = u32(at + 2 + u16(at) * 12)) chain.push(at);
  return chain;
}

for (const le of [true, false]) {
  const order = le ? 'II' : 'MM';

  test(`a thumbnail in IFD1 whose next IFD is IFD0 ends the chain (${order})`, () => {
    const pages = [{ tags: PICTURE, strip: MAIN }, THUMBNAIL()];
    const d = buildTiff(le, pages);
    setU32(d, le, nextAt(d, le, pages[1].at), pages[0].at);
    assert.deepEqual(tiffMetadata(d), ['thumbnail']);
    const out = stripTiff(d);
    assert.ok(out && !has(out, 'THUMB-BEFORE'));
    assert.deepEqual(boundedChain(out, le), [pages[0].at], 'IFD0 does not point to itself');
    assert.deepEqual(Buffer.from(readIfds(out)[0].strip), MAIN);
  });

  test(`a thumbnail after a second page that points back to it ends the chain (${order})`, () => {
    const page2 = { tags: [[254, 4, [2]], ...PICTURE], strip: L('SECOND-PAGE-PIXEL') };
    const pages = [{ tags: PICTURE, strip: MAIN }, page2, THUMBNAIL()];
    const d = buildTiff(le, pages);
    setU32(d, le, nextAt(d, le, pages[2].at), page2.at);
    const out = stripTiff(d);
    assert.ok(out && !has(out, 'THUMB-BEFORE'));
    assert.deepEqual(boundedChain(out, le), [pages[0].at, page2.at]);
    const chain = readIfds(out);
    assert.deepEqual(Buffer.from(chain[0].strip), MAIN);
    assert.deepEqual(Buffer.from(chain[1].strip), L('SECOND-PAGE-PIXEL'));
  });

  test(`SubIFDs that lose a thumbnail do not keep IFD0 itself (${order})`, () => {
    const full = { tags: [[254, 4, [0]], ...PICTURE], strip: L('SUBIFD-FULL-PAGE') };
    const thumb = THUMBNAIL();
    const pages = [{ tags: PICTURE, strip: MAIN, subs: [thumb, full, full] }];
    const d = buildTiff(le, pages);
    // The SubIFDs array becomes [thumbnail, full page, IFD0].
    const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
    const u32 = (o) => (le ? (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0 : ((d[o] << 24) | (d[o + 1] << 16) | (d[o + 2] << 8) | d[o + 3]) >>> 0);
    let kept = 0;
    for (let n = 0; n < u16(pages[0].at); n++) {
      const e = pages[0].at + 2 + n * 12;
      if (u16(e) === 330) {
        kept = u32(u32(e + 8) + 4);
        setU32(d, le, u32(e + 8) + 8, pages[0].at);
      }
    }
    const out = stripTiff(d);
    assert.ok(out && !has(out, 'THUMB-BEFORE'));
    assert.deepEqual(boundedChain(out, le), [pages[0].at]);
    const o16 = (o) => (le ? out[o] | (out[o + 1] << 8) : (out[o] << 8) | out[o + 1]);
    const o32 = (o) => (le ? (out[o] | (out[o + 1] << 8) | (out[o + 2] << 16) | (out[o + 3] << 24)) >>> 0 : ((out[o] << 24) | (out[o + 1] << 16) | (out[o + 2] << 8) | out[o + 3]) >>> 0);
    let subs = null;
    for (let n = 0; n < o16(pages[0].at); n++) {
      const e = pages[0].at + 2 + n * 12;
      if (o16(e) === 330) subs = Array.from({ length: o32(e + 4) }, (_, k) => o32(o32(e + 4) > 1 ? o32(e + 8) + k * 4 : e + 8));
    }
    assert.deepEqual(subs, [kept], 'only the full-resolution SubIFD stays');
    const [ifd0] = readIfds(out);
    assert.deepEqual(Buffer.from(ifd0.strip), MAIN);
    assert.deepEqual(Buffer.from(ifd0.subs[0].strip), L('SUBIFD-FULL-PAGE'));
  });
}
