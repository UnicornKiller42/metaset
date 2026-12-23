// A JPEG can hold more than one EXIF (APP1 "Exif\0\0") segment. Viewers use
// the first and ignore the rest, so a later one is data nobody sees: it is
// reported, and a save keeps at most one EXIF segment, with the Orientation
// of the first, and nothing else from any of them. The picture stays as it is.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { jpegMetadata, stripJpeg } from '../src/image-meta.js';

const seg = (marker, body) => {
  const b = Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};

// A 1x1 grey baseline JPEG, as in image-meta.test.js.
const SOI = Buffer.from([0xff, 0xd8]);
const JFIF = seg(0xe0, 'JFIF\0\x01\x01\0\0\x01\0\x01\0\0');
const DQT = seg(0xdb, `\0${'\x01'.repeat(64)}`);
const SOF0 = seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0');
const DHT_DC = seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`);
const DHT_AC = seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`);
const SOS = seg(0xda, '\x01\x01\x00\x00\x3f\x00');
const SCAN = Buffer.from([0x3f]);
const EOI = Buffer.from([0xff, 0xd9]);
const picture = Buffer.concat([DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);

// Big-endian EXIF with only Orientation v.
const orientationOnly = (v) => seg(0xe1, `Exif\0\0MM\0\x2a\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0${String.fromCharCode(v)}\0\0\0\0\0\0`);
// Little-endian EXIF with Make "Jane Camera", Artist "Jane Doe" and Orientation v.
const fullExif = (v) => {
  const make = 'Jane Camera\0';
  const artist = 'Jane Doe\0';
  const ifd = 8;
  const values = ifd + 2 + 3 * 12 + 4;
  const le16 = (n) => String.fromCharCode(n & 0xff, n >> 8);
  const le32 = (n) => le16(n & 0xffff) + le16(n >>> 16);
  const entry = (tag, type, count, value) => le16(tag) + le16(type) + le32(count) + value;
  const tiff = `II\x2a\0${le32(ifd)}${le16(3)}`
    + entry(0x010f, 2, make.length, le32(values))
    + entry(0x0112, 3, 1, le16(v) + '\0\0')
    + entry(0x013b, 2, artist.length, le32(values + make.length))
    + le32(0) + make + artist;
  return seg(0xe1, `Exif\0\0${tiff}`);
};

const exifSegments = (d) => {
  const found = [];
  for (let p = 2; p + 4 <= d.length && d[p] === 0xff && d[p + 1] !== 0xda;) {
    const len = (d[p + 2] << 8) | d[p + 3];
    if (d[p + 1] === 0xe1 && d.subarray(p + 4, p + 10).toString('latin1') === 'Exif\0\0') found.push(Buffer.from(d.subarray(p, p + 2 + len)));
    p += 2 + len;
  }
  return found;
};
const endsWithPicture = (out) => assert.deepEqual(Buffer.from(out.subarray(out.length - picture.length)), picture, 'the picture bytes are unchanged');

describe('a JPEG with two EXIF segments', () => {
  test('Orientation-only first, full EXIF second: one EXIF segment with the first Orientation', () => {
    const jpeg = Buffer.concat([SOI, JFIF, orientationOnly(6), fullExif(3), picture]);
    assert.deepEqual(jpegMetadata(jpeg), ['EXIF'], 'the second segment is reported');
    const out = Buffer.from(stripJpeg(jpeg));
    assert.deepEqual(exifSegments(out), [orientationOnly(6)]);
    assert.ok(!out.includes('Jane'), 'nothing from the second segment is left');
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, orientationOnly(6), picture]));
    endsWithPicture(out);
    assert.deepEqual(jpegMetadata(out), []);
    assert.equal(stripJpeg(out), null, 'a second pass changes nothing');
  });

  test('full EXIF first, Orientation-only second: the second goes too', () => {
    const jpeg = Buffer.concat([SOI, JFIF, fullExif(6), orientationOnly(3), picture]);
    assert.deepEqual(jpegMetadata(jpeg), ['EXIF']);
    const out = Buffer.from(stripJpeg(jpeg));
    assert.deepEqual(exifSegments(out), [orientationOnly(6)]);
    assert.ok(!out.includes('Jane'));
    endsWithPicture(out);
  });

  test('two Orientation-only segments: a later one is reported and goes', () => {
    const jpeg = Buffer.concat([SOI, JFIF, orientationOnly(8), orientationOnly(3), picture]);
    assert.deepEqual(jpegMetadata(jpeg), ['EXIF']);
    const out = Buffer.from(stripJpeg(jpeg));
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, orientationOnly(8), picture]));
  });

  test('an upright first segment keeps no Orientation from a later one', () => {
    const jpeg = Buffer.concat([SOI, JFIF, fullExif(1), fullExif(6), picture]);
    assert.deepEqual(jpegMetadata(jpeg), ['EXIF']);
    const out = Buffer.from(stripJpeg(jpeg));
    assert.deepEqual(exifSegments(out), []);
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, picture]));
  });

  test('three segments: only the first one\'s Orientation stays', () => {
    const jpeg = Buffer.concat([SOI, JFIF, orientationOnly(5), fullExif(6), fullExif(7), picture]);
    const out = Buffer.from(stripJpeg(jpeg));
    assert.deepEqual(exifSegments(out), [orientationOnly(5)]);
    assert.ok(!out.includes('Jane'));
    endsWithPicture(out);
  });
});

// The EXIF kept for a turned photo is the camera's own when it holds only
// the Orientation. Bytes between the TIFF header and IFD0, or after the IFD,
// could hold text, so such a block counts as full EXIF: it is reported, and
// a save writes a new one with the Orientation alone.
describe('an Orientation-only EXIF with bytes of its own', () => {
  const gap = seg(0xe1, 'Exif\0\0MM\0\x2a\0\0\0\x10Jane Doe\0\x01\x01\x12\0\x03\0\0\0\x01\0\x06\0\0\0\0\0\0\0\0');
  const after = seg(0xe1, 'Exif\0\0MM\0\x2a\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0\x06\0\0\0\0\0\0Jane Doe');

  for (const [name, exif] of [['before IFD0', gap], ['after the IFD', after]]) {
    test(`${name}: reported, and only the Orientation stays`, () => {
      const jpeg = Buffer.concat([SOI, JFIF, exif, picture]);
      assert.deepEqual(jpegMetadata(jpeg), ['EXIF']);
      assert.deepEqual(Buffer.from(stripJpeg(jpeg)), Buffer.concat([SOI, JFIF, orientationOnly(6), picture]));
    });
  }

  test('a plain Orientation-only EXIF stays as it is', () => {
    const jpeg = Buffer.concat([SOI, JFIF, orientationOnly(6), picture]);
    assert.deepEqual(jpegMetadata(jpeg), []);
    assert.equal(stripJpeg(jpeg), null);
  });
});
