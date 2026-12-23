// Photoshop saves a layered TIFF with its layers in ImageSourceData (tag
// 37724, "Adobe Photoshop Document Data Block"): every layer whole, with its
// name, the pixels of hidden layers and whatever a crop left outside the
// canvas. Only Photoshop reads it; other apps draw the flattened picture in
// the strips. It goes as Photoshop's other data does: the entry leaves the
// IFD and its value becomes zeros, so no offset moves.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { tiffMetadata, stripTiff, fileMetadata, stripFile } from '../src/image-meta.js';

const L = (s) => Buffer.from(s, 'latin1');
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));
const SIZE = { 1: 1, 2: 1, 3: 2, 4: 4, 7: 1 };
const PIXELS = [0xff, 0x00, 0x00, 0x00, 0x00, 0xff]; // 2x1 RGB, at offset 8

// A classic TIFF with one IFD: header, the strip at 8, the IFD at 14, then
// the values that do not fit in their entry. An entry is [tag, type, value]:
// bytes or numbers.
function buildTiff(le, entries) {
  const out = new Uint8Array(4096);
  const u16 = (o, v) => out.set(le ? [v & 0xff, v >> 8] : [v >> 8, v & 0xff], o);
  const u32 = (o, v) => out.set(le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff], o);
  out.set(le ? [0x49, 0x49] : [0x4d, 0x4d]);
  u16(2, 42);
  u32(4, 14);
  out.set(PIXELS, 8);
  const list = [...entries].sort((a, b) => a[0] - b[0]);
  let end = 14 + 2 + list.length * 12 + 4;
  u16(14, list.length);
  list.forEach(([tag, type, v], i) => {
    const e = 16 + i * 12;
    let bytes = v;
    if (!(v instanceof Uint8Array)) {
      const w = SIZE[type];
      bytes = new Uint8Array(v.length * w);
      v.forEach((n, k) => bytes.set(w === 2 ? (le ? [n & 0xff, n >> 8] : [n >> 8, n & 0xff])
        : le ? [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, n >>> 24] : [n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff], k * w));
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
  return out.slice(0, end);
}

const PICTURE = [[256, 3, [2]], [257, 3, [1]], [258, 3, [8, 8, 8]], [259, 3, [1]], [262, 3, [2]], [273, 4, [8]],
  [277, 3, [3]], [278, 3, [1]], [279, 4, [6]]];
const LAYERS = L('Adobe Photoshop Document Data Block\0MIB8ryaL\0\0\0\x40Jane Hidden Layer\0C:/Users/jdoe/Pictures/before-crop.psd\0');

for (const le of [true, false]) {
  test(`Photoshop layers in a TIFF are reported and zeroed (${le ? 'II' : 'MM'})`, () => {
    const d = buildTiff(le, [...PICTURE, [37724, 7, LAYERS]]);
    assert.deepEqual(tiffMetadata(d), ['Photoshop layers']);
    assert.deepEqual(fileMetadata(d), ['Photoshop layers']);
    const out = stripTiff(d);
    assert.ok(out, 'stripped');
    assert.equal(out.length, d.length, 'no byte moves');
    for (const s of ['Jane Hidden Layer', 'C:/Users/jdoe', 'Document Data Block']) assert.ok(!has(out, s), s);
    assert.deepEqual([...out.subarray(8, 14)], PIXELS, 'the picture stays');
    assert.deepEqual(tiffMetadata(out), []);
    assert.equal(stripTiff(out), null);
    assert.deepEqual(stripFile(d), out);
  });
}

test('a TIFF without layers reports none', () => {
  assert.deepEqual(tiffMetadata(buildTiff(true, PICTURE)), []);
  assert.equal(stripTiff(buildTiff(true, PICTURE)), null);
});
