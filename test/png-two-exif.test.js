// A PNG may hold one eXIf chunk, but files that went through ImageMagick and
// ExifTool can carry two EXIF chunks (eXIf, or the older exIf, or both).
// Viewers read the eXIf chunk, the first one when there are two, so a save
// keeps at most one eXIf chunk: the Orientation of the EXIF chunk that counts
// (the first eXIf, else the first exIf), and nothing else from any of them.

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
  const b = Buffer.from(body, 'latin1');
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
const png = (...mid) => Buffer.concat([SIG, IHDR, ...mid, IDAT, IEND]);

// Big-endian TIFF with only Orientation v, as stripPng writes it.
const orientationOnly = (v) => `MM\0\x2a\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0${String.fromCharCode(v)}\0\0\0\0\0\0`;
// Big-endian TIFF with Make "Jane Camera" and Orientation v.
const fullExif = (v) => `MM\0\x2a\0\0\0\x08\0\x02\x01\x0f\0\x02\0\0\0\x0c\0\0\0\x26`
  + `\x01\x12\0\x03\0\0\0\x01\0${String.fromCharCode(v)}\0\0\0\0\0\0Jane Camera\0`;

const chunkTypes = (d) => {
  const types = [];
  for (let p = 8; p + 12 <= d.length; p += 12 + d.readUInt32BE(p)) types.push(d.toString('latin1', p + 4, p + 8));
  return types;
};

describe('a PNG with two EXIF chunks', () => {
  test('two full eXIf and exIf chunks: one eXIf chunk with the first Orientation', () => {
    const d = png(chunk('eXIf', fullExif(6)), chunk('exIf', fullExif(3)));
    assert.deepEqual(pngMetadata(d), ['EXIF']);
    const out = Buffer.from(stripPng(d));
    assert.deepEqual(chunkTypes(out), ['IHDR', 'eXIf', 'IDAT', 'IEND']);
    assert.deepEqual(out, png(chunk('eXIf', orientationOnly(6))));
    assert.ok(!out.includes('Jane'));
    assert.deepEqual(pngMetadata(out), []);
    assert.equal(stripPng(out), null, 'a second pass changes nothing');
  });

  test('a later Orientation-only eXIf chunk is reported and goes too', () => {
    const d = png(chunk('eXIf', fullExif(6)), chunk('eXIf', orientationOnly(3)));
    assert.deepEqual(pngMetadata(d), ['EXIF']);
    assert.deepEqual(Buffer.from(stripPng(d)), png(chunk('eXIf', orientationOnly(6))));
    const kept = png(chunk('eXIf', orientationOnly(6)), chunk('eXIf', orientationOnly(3)));
    assert.deepEqual(pngMetadata(kept), ['EXIF']);
    assert.deepEqual(Buffer.from(stripPng(kept)), png(chunk('eXIf', orientationOnly(6))));
  });

  test('an older exIf chunk before an eXIf one: the eXIf Orientation is the one kept', () => {
    const d = png(chunk('exIf', fullExif(3)), chunk('eXIf', orientationOnly(6)));
    assert.deepEqual(pngMetadata(d), ['EXIF']);
    const out = Buffer.from(stripPng(d));
    assert.deepEqual(out, png(chunk('eXIf', orientationOnly(6))));
    assert.equal(stripPng(out), null);
  });

  test('one EXIF chunk is cleaned as before', () => {
    assert.deepEqual(Buffer.from(stripPng(png(chunk('exIf', fullExif(8))))), png(chunk('eXIf', orientationOnly(8))));
    assert.equal(stripPng(png(chunk('eXIf', orientationOnly(5)))), null);
  });
});
