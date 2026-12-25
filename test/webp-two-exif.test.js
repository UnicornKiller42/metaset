// A WebP may hold one EXIF chunk, but a file can carry two. Viewers read the
// first, so a save keeps at most one EXIF chunk: the Orientation of the first
// one, and nothing else from any of them. A later EXIF chunk goes whole, even
// with only an Orientation, as in a JPEG or a PNG.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { webpMetadata, stripWebp } from '../src/image-meta.js';

const chunk = (type, body) => {
  const b = Buffer.from(body, 'latin1');
  const head = Buffer.alloc(8);
  head.write(type, 0, 'latin1');
  head.writeUInt32LE(b.length, 4);
  return Buffer.concat([head, b, Buffer.alloc(b.length % 2)]);
};
const riff = (...chunks) => {
  const body = Buffer.concat([Buffer.from('WEBP'), ...chunks]);
  const head = Buffer.alloc(8);
  head.write('RIFF', 0, 'latin1');
  head.writeUInt32LE(body.length, 4);
  return Buffer.concat([head, body]);
};
const VP8L = chunk('VP8L', '\x2f\0\0\0\x10\x07\x10\x11\x11\x88\x88\xfe\x07\0');
const vp8x = (flags) => chunk('VP8X', `${String.fromCharCode(flags)}\0\0\0\0\0\0\0\0\0`);

// Big-endian TIFF with only Orientation v, as stripWebp writes it.
const orientationOnly = (v) => `MM\0\x2a\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0${String.fromCharCode(v)}\0\0\0\0\0\0`;
// Big-endian TIFF with Artist "Jane Two Exif" and Orientation v when given.
const fullExif = (v) => (v
  ? `MM\0\x2a\0\0\0\x08\0\x02\x01\x12\0\x03\0\0\0\x01\0${String.fromCharCode(v)}\0\0\x01\x3b\0\x02\0\0\0\x0e\0\0\0\x26\0\0\0\0Jane Two Exif\0`
  : `MM\0\x2a\0\0\0\x08\0\x01\x01\x3b\0\x02\0\0\0\x0e\0\0\0\x1a\0\0\0\0Jane Two Exif\0`);

const webp = (...exif) => riff(vp8x(exif.length ? 0x08 : 0), VP8L, ...exif.map((t) => chunk('EXIF', t)));
const exifCount = (d) => {
  let n = 0;
  for (let p = 12; p + 8 <= d.length; p += 8 + d.readUInt32LE(p + 4) + (d.readUInt32LE(p + 4) % 2)) if (d.toString('latin1', p, p + 4) === 'EXIF') n++;
  return n;
};

describe('a WebP with two EXIF chunks', () => {
  test('Artist and Orientation first, Orientation-only second: one EXIF chunk with the first Orientation', () => {
    const d = webp(fullExif(6), orientationOnly(3));
    assert.deepEqual(webpMetadata(d), ['EXIF']);
    const out = Buffer.from(stripWebp(d));
    assert.ok(!out.includes('Jane'));
    assert.equal(exifCount(out), 1);
    assert.deepEqual(out, webp(orientationOnly(6)));
    assert.deepEqual(webpMetadata(out), []);
    assert.equal(stripWebp(out), null, 'a second pass changes nothing');
  });

  test('an upright first chunk keeps no Orientation from a later one', () => {
    const d = webp(fullExif(), orientationOnly(3));
    assert.deepEqual(Buffer.from(stripWebp(d)), webp());
  });

  test('two Orientation-only chunks: the later one is reported and goes', () => {
    const d = webp(orientationOnly(6), orientationOnly(3));
    assert.deepEqual(webpMetadata(d), ['EXIF']);
    assert.deepEqual(Buffer.from(stripWebp(d)), webp(orientationOnly(6)));
  });

  test('one Orientation-only EXIF chunk stays as it is', () => {
    assert.deepEqual(webpMetadata(webp(orientationOnly(5))), []);
    assert.equal(stripWebp(webp(orientationOnly(5))), null);
  });
});
