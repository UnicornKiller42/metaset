// OPI ImageID (32781) holds the path of the original picture a placed
// low-resolution copy stands for, such as a scan on someone's drive. In a
// TIFF it is reported and goes like DocumentName; in a JPEG it sits in the
// EXIF block, which goes whole but for the Orientation.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { tiffMetadata, stripTiff, jpegMetadata, stripJpeg } from '../src/image-meta.js';

const PATH = 'C:\\Users\\jdoe\\scans\\a.tif\0';
// Little-endian TIFF: IFD0 with Orientation 6 and ImageID, its value after the IFD.
function tiff() {
  const value = Buffer.from(PATH, 'latin1');
  const ifd = Buffer.alloc(2 + 2 * 12 + 4);
  ifd.writeUInt16LE(2, 0);
  ifd.writeUInt16LE(0x0112, 2);
  ifd.writeUInt16LE(3, 4);
  ifd.writeUInt32LE(1, 6);
  ifd.writeUInt16LE(6, 10);
  ifd.writeUInt16LE(32781, 14);
  ifd.writeUInt16LE(2, 16);
  ifd.writeUInt32LE(value.length, 18);
  ifd.writeUInt32LE(8 + ifd.length, 22);
  return Buffer.concat([Buffer.from('II*\0\x08\0\0\0', 'latin1'), ifd, value]);
}
const has = (bytes, s) => Buffer.from(bytes).includes(Buffer.from(s, 'latin1'));

describe('OPI ImageID', () => {
  test('a TIFF: reported, and the path goes while Orientation stays', () => {
    const d = tiff();
    assert.deepEqual(tiffMetadata(d), ['EXIF']);
    const out = stripTiff(d);
    assert.ok(out);
    assert.ok(!has(out, 'jdoe'));
    assert.equal(out.length, d.length);
    assert.equal(Buffer.from(out).readUInt16LE(8), 1, 'only Orientation is left in IFD0');
    assert.equal(Buffer.from(out).readUInt16LE(10), 0x0112);
    assert.deepEqual(tiffMetadata(out), []);
    assert.equal(stripTiff(out), null, 'a second pass changes nothing');
  });

  test('a JPEG with ImageID in EXIF IFD0: the path goes, the Orientation stays', () => {
    const body = Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), tiff()]);
    const app1 = Buffer.concat([Buffer.from([0xff, 0xe1, (body.length + 2) >> 8, (body.length + 2) & 0xff]), body]);
    const d = Buffer.concat([Buffer.from([0xff, 0xd8]), app1, Buffer.from([0xff, 0xda, 0, 2, 0, 0xff, 0xd9])]);
    assert.deepEqual(jpegMetadata(d), ['EXIF']);
    const out = stripJpeg(d);
    assert.ok(!has(out, 'jdoe'));
    assert.ok(has(out, 'Exif\0\0MM'));
    assert.deepEqual(jpegMetadata(out), []);
  });
});
