// EXIF in a PNG under the chunk names used before eXIf was registered in
// 2017: ImageMagick and ExifTool wrote "exIf" (the TIFF block as in eXIf) and
// a compressed "zxIf". Some writers also start an eXIf block with the
// "Exif\0\0" header a JPEG has. All of it is camera data, and a turned
// picture keeps its Orientation in an eXIf chunk of its own.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { stripPng, pngMetadata } from '../src/image-meta.js';

const crc32 = (bytes) => {
  let c = ~0;
  for (const b of bytes) {
    c ^= b;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  return ~c >>> 0;
};
const chunk = (type, body) => {
  const b = Buffer.isBuffer(body) ? body : Buffer.from(body, 'latin1');
  const head = Buffer.alloc(8);
  head.writeUInt32BE(b.length, 0);
  head.write(type, 4, 'latin1');
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), b])), 0);
  return Buffer.concat([head, b, crc]);
};
const SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const IHDR = chunk('IHDR', '\0\0\0\x01\0\0\0\x01\x08\0\0\0\0');
const IDAT = chunk('IDAT', '\x78\x9c\x63\x68\x00\x00\x00\x82\x00\x81');
const IEND = chunk('IEND', '');
const png = (...mid) => new Uint8Array(Buffer.concat([SIG, IHDR, ...mid, IDAT, IEND]));

// Little-endian TIFF: Make "Jane Camera" and Orientation 6.
const tiff = () => {
  const t = Buffer.alloc(8 + 2 + 2 * 12 + 4 + 12);
  t.write('II*\0', 0, 'latin1');
  t.writeUInt32LE(8, 4);
  t.writeUInt16LE(2, 8);
  t.writeUInt16LE(0x010f, 10); t.writeUInt16LE(2, 12); t.writeUInt32LE(12, 14); t.writeUInt32LE(38, 18);
  t.writeUInt16LE(0x0112, 22); t.writeUInt16LE(3, 24); t.writeUInt32LE(1, 26); t.writeUInt16LE(6, 30);
  t.write('Jane Camera\0', 38, 'latin1');
  return t;
};
const minimal = Buffer.from([0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]);
const has = (bytes, s) => Buffer.from(bytes).includes(Buffer.from(s, 'latin1'));

describe('PNG EXIF under older chunk names', () => {
  test('an exIf chunk is reported and goes, keeping the Orientation in an eXIf chunk', () => {
    const d = png(chunk('exIf', tiff()));
    assert.deepEqual(pngMetadata(d), ['EXIF']);
    const out = stripPng(d);
    assert.ok(out, 'something to remove');
    assert.ok(!has(out, 'Jane Camera'));
    assert.deepEqual(Buffer.from(out), Buffer.from(png(chunk('eXIf', minimal))));
    assert.deepEqual(pngMetadata(out), []);
    assert.equal(stripPng(out), null, 'a second pass changes nothing');
  });

  test('a compressed zxIf chunk is reported and goes', () => {
    const d = png(chunk('zxIf', '\0\x78\x9cJane compressed EXIF'));
    assert.deepEqual(pngMetadata(d), ['EXIF']);
    assert.deepEqual(Buffer.from(stripPng(d)), Buffer.from(png()));
  });

  test('an eXIf block with an "Exif\\0\\0" header keeps its Orientation', () => {
    const d = png(chunk('eXIf', Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), tiff()])));
    assert.deepEqual(pngMetadata(d), ['EXIF']);
    const out = stripPng(d);
    assert.ok(!has(out, 'Jane Camera'));
    assert.deepEqual(Buffer.from(out), Buffer.from(png(chunk('eXIf', minimal))));
  });

  test('an Orientation-only eXIf with an "Exif\\0\\0" header is not metadata', () => {
    const d = png(chunk('eXIf', Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), minimal])));
    assert.deepEqual(pngMetadata(d), []);
    assert.equal(stripPng(d), null);
  });
});
