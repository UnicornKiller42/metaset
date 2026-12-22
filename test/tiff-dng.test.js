// A DNG (and a TIFF a raw converter writes) keeps in IFD0 the camera's
// serial number (CameraSerialNumber, 50735), the name of the raw file it was
// made from (OriginalRawFileName, 50827) and that file whole
// (OriginalRawFileData, 50828, with all of its own metadata), the camera
// model again (UniqueCameraModel 50708, LocalizedCameraModel 50709), an ID
// of the raw file (RawDataUniqueID, 50781) and a copy of the maker note
// (DNGPrivateData, 50740). They go as the other text tags do: their entries
// leave the IFD and their values become zeros, so no offset moves.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { tiffMetadata, stripTiff } from '../src/image-meta.js';

const L = (s) => Buffer.from(s, 'latin1');
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));
const SIZE = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 7: 1 };
const PIXELS = [0xff, 0x00, 0x00, 0x00, 0x00, 0xff]; // 2x1 RGB, at offset 8

// A classic TIFF: header, the strip at 8, then each IFD and its values.
// An entry is [tag, type, value]: a string (ASCII, with its NUL), bytes,
// numbers, { ifd: entries } (a pointer) or { ifds: [entries] } (SubIFDs).
function buildTiff(le, chain) {
  const out = new Uint8Array(8192);
  const u16 = (o, v) => out.set(le ? [v & 0xff, v >> 8] : [v >> 8, v & 0xff], o);
  const u32 = (o, v) => out.set(le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff], o);
  out.set(le ? [0x49, 0x49] : [0x4d, 0x4d]);
  u16(2, 42);
  out.set(PIXELS, 8);
  let end = 14;
  const place = (entries) => {
    const at = end;
    const list = [...entries].sort((a, b) => a[0] - b[0]);
    end = at + 2 + list.length * 12 + 4;
    u16(at, list.length);
    list.forEach(([tag, type, v], i) => {
      const e = at + 2 + i * 12;
      let bytes;
      if (typeof v === 'string') bytes = new Uint8Array([...L(v), 0]);
      else if (v instanceof Uint8Array) bytes = v;
      else if (v.ifd || v.ifds) {
        const offs = (v.ifds ?? [v.ifd]).map(place);
        bytes = new Uint8Array(offs.length * 4);
        offs.forEach((o, k) => {
          const t = new Uint8Array(4);
          t.set(le ? [o & 0xff, (o >>> 8) & 0xff, (o >>> 16) & 0xff, o >>> 24] : [o >>> 24, (o >>> 16) & 0xff, (o >>> 8) & 0xff, o & 0xff]);
          bytes.set(t, k * 4);
        });
      } else {
        const w = type === 5 ? 4 : SIZE[type];
        bytes = new Uint8Array(v.length * w);
        v.forEach((n, k) => {
          const b = w === 1 ? [n] : w === 2 ? (le ? [n & 0xff, n >> 8] : [n >> 8, n & 0xff])
            : le ? [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, n >>> 24] : [n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff];
          bytes.set(b, k * w);
        });
      }
      u16(e, tag);
      u16(e + 2, type);
      u32(e + 4, bytes.length / SIZE[type]);
      if (bytes.length <= 4) out.set(bytes, e + 8);
      else {
        u32(e + 8, end);
        out.set(bytes, end);
        end += bytes.length + (bytes.length % 2);
      }
    });
    return at;
  };
  let prev = 4;
  for (const entries of chain) {
    const at = place(entries);
    u32(prev, at);
    const n = (le ? out[at] | (out[at + 1] << 8) : (out[at] << 8) | out[at + 1]);
    prev = at + 2 + n * 12;
  }
  return out.slice(0, end);
}

const PICTURE = [[256, 3, [2]], [257, 3, [1]], [258, 3, [8, 8, 8]], [259, 3, [1]], [262, 3, [2]], [273, 4, [8]],
  [274, 3, [6]], [277, 3, [3]], [278, 3, [1]], [279, 4, [6]]];
const DNG = [...PICTURE, [50706, 1, [1, 4, 0, 0]], [50708, 2, 'Jane Dng Model X'], [50709, 2, 'Jane Dng Localized'],
  [50735, 2, 'SN-JANE-0042'], [50740, 1, L('Adobe\0MakNJane Dng MakerNote')], [50781, 1, L('JANE-DNG-UNIQUE!')],
  [50827, 2, 'IMG_JANE_0042.CR3'], [50828, 7, L('Jane Dng original raw file bytes')]];
const LEAKS = ['Jane Dng', 'SN-JANE', 'JANE-DNG', 'IMG_JANE'];

for (const le of [true, false]) {
  test(`DNG tags that name the camera, its owner or the raw file are reported and zeroed (${le ? 'II' : 'MM'})`, () => {
    const d = buildTiff(le, [DNG]);
    assert.deepEqual(tiffMetadata(d), ['EXIF']);
    const out = stripTiff(d);
    assert.ok(out, 'stripped');
    assert.equal(out.length, d.length, 'no byte moves');
    for (const s of LEAKS) assert.ok(!has(out, s), s);
    assert.deepEqual(tiffMetadata(out), []);
    assert.deepEqual([...out.subarray(8, 14)], PIXELS, 'the picture stays');
    // The DNG version (50706) stays: a reader needs it.
    assert.ok(Buffer.from(out).includes(Buffer.from(le ? [0x12, 0xc6] : [0xc6, 0x12])), 'DNGVersion entry kept');
  });
}
