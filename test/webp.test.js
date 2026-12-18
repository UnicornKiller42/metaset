// WebP pictures keep EXIF (camera, serial number, GPS position, owner) and
// XMP in chunks of their own. Office keeps an inserted WebP as it is, so
// metaset reports them in media parts and leaves them out of the new copy,
// with the VP8X flags and the RIFF size matching what is left.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { webpMetadata, stripWebp, fileMetadata, pictureType } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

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

// A 1x1 lossless picture, and the VP8X header of an extended file with the
// given flags (ICC 0x20, alpha 0x10, EXIF 0x08, XMP 0x04) and a 1x1 canvas.
const VP8L = chunk('VP8L', '\x2f\0\0\0\x10\x07\x10\x11\x11\x88\x88\xfe\x07\0');
const vp8x = (flags) => chunk('VP8X', `${String.fromCharCode(flags)}\0\0\0\0\0\0\0\0\0`);
const ICCP = chunk('ICCP', 'fake profile bytes');

// EXIF as a little-endian TIFF: Artist, and Orientation when given.
function tiff(orient) {
  const artist = Buffer.from('Jane Webp Artist SN 4711\0', 'latin1');
  const entries = orient ? 2 : 1;
  const ifd = Buffer.alloc(2 + entries * 12 + 4);
  ifd.writeUInt16LE(entries, 0);
  let at = 2;
  if (orient) {
    ifd.writeUInt16LE(0x0112, at);
    ifd.writeUInt16LE(3, at + 2);
    ifd.writeUInt32LE(1, at + 4);
    ifd.writeUInt16LE(orient, at + 8);
    at += 12;
  }
  ifd.writeUInt16LE(0x013b, at);
  ifd.writeUInt16LE(2, at + 2);
  ifd.writeUInt32LE(artist.length, at + 4);
  ifd.writeUInt32LE(8 + ifd.length, at + 8);
  return Buffer.concat([Buffer.from('II*\0\x08\0\0\0', 'latin1'), ifd, artist]).toString('latin1');
}
const XMP = chunk('XMP ', '<x:xmpmeta><dc:creator>Jane Webp Xmp</dc:creator></x:xmpmeta>');

const leakyWebp = () => riff(vp8x(0x2c), ICCP, VP8L, chunk('EXIF', tiff()), XMP);
const keptWebp = () => riff(vp8x(0x20), ICCP, VP8L);
const plainWebp = () => riff(VP8L);
const LEAKS = ['Jane Webp Artist', 'Jane Webp Xmp'];
const has = (bytes, s) => Buffer.from(bytes).includes(Buffer.from(s, 'latin1'));

describe('WebP chunks', () => {
  test('stripWebp drops EXIF and XMP, clears their VP8X flags and fixes the RIFF size', () => {
    const input = new Uint8Array(leakyWebp());
    assert.equal(pictureType(input), 'webp');
    assert.deepEqual(webpMetadata(input).sort(), ['EXIF', 'XMP']);
    assert.deepEqual(fileMetadata(input).sort(), ['EXIF', 'XMP']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), keptWebp());
    assert.equal(Buffer.from(out).readUInt32LE(4), out.length - 8);
    assert.deepEqual(webpMetadata(out), []);
  });

  test('an "Exif\\0\\0" prefix, as some writers add, is found too', () => {
    const input = new Uint8Array(riff(vp8x(0x08), VP8L, chunk('EXIF', `Exif\0\0${tiff()}`)));
    assert.deepEqual(webpMetadata(input), ['EXIF']);
    assert.deepEqual(Buffer.from(stripWebp(input)), riff(vp8x(0), VP8L));
  });

  test('a turned picture keeps its Orientation alone, with the EXIF flag still set', () => {
    const input = new Uint8Array(riff(vp8x(0x0c), VP8L, chunk('EXIF', tiff(6)), XMP));
    const out = Buffer.from(stripWebp(input));
    for (const v of LEAKS) assert.ok(!has(out, v), v);
    assert.equal(out[20], 0x08, 'EXIF flag kept, XMP flag cleared');
    const exif = out.indexOf('EXIF');
    assert.ok(exif > 0);
    const block = out.subarray(exif + 8, exif + 8 + out.readUInt32LE(exif + 4));
    assert.deepEqual([...block.subarray(0, 4)], [0x4d, 0x4d, 0, 42]);
    assert.equal(block.readUInt16BE(18), 6);
    assert.deepEqual(webpMetadata(new Uint8Array(out)), [], 'an Orientation alone is not reported');
    assert.equal(stripWebp(new Uint8Array(out)), null);
  });

  test('a clean, simple or broken WebP is left alone', () => {
    assert.equal(stripWebp(new Uint8Array(plainWebp())), null);
    assert.equal(stripWebp(new Uint8Array(keptWebp())), null);
    const cut = leakyWebp().subarray(0, 60);
    assert.equal(stripWebp(new Uint8Array(cut)), null, 'shorter than its RIFF size');
    assert.deepEqual(webpMetadata(new Uint8Array(cut)), []);
  });

  test('bytes appended after the RIFF end are reported and left out', () => {
    const input = new Uint8Array(Buffer.concat([plainWebp(), Buffer.from('Jane Webp Appended')]));
    assert.deepEqual(webpMetadata(input), ['appended data']);
    assert.deepEqual(Buffer.from(stripWebp(input)), plainWebp());
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="webp" ContentType="image/webp"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Jane Doe CV</w:t></w:r></w:p></w:body></w:document>';

function webpDocx() {
  const t = { time: 0x6000, date: 0x5a21 };
  return writeZip([
    { name: '[Content_Types].xml', data: CT, ...t },
    { name: '_rels/.rels', data: RELS, ...t },
    { name: 'word/document.xml', data: DOC, ...t },
    { name: 'word/media/image1.webp', data: new Uint8Array(leakyWebp()), method: 8, ...t },
    { name: 'word/media/image2.webp', data: new Uint8Array(plainWebp()), method: 0, ...t },
  ]);
}
const raw = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};

describe('WebP in Office media', () => {
  test('readOfficeMetadata reports a WebP that carries EXIF or XMP', async () => {
    const w = readOfficeMetadata(webpDocx()).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w);
    assert.deepEqual(w.parts, ['word/media/image1.webp']);
    assert.deepEqual(w.kinds, ['EXIF', 'XMP']);
    assert.equal(w.dropped, true);
    const doc = await openFile('cv.docx', webpDocx());
    assert.match(doc.hidden.find((n) => n.type === 'image-camera-data').text, /^A picture in this document carries camera data/);
  });

  test('a save leaves EXIF and XMP out; the clean WebP is copied byte for byte', () => {
    const input = webpDocx();
    for (const options of [{}, { removeAll: true }]) {
      const out = writeOfficeMetadata(input, {}, options);
      const z = readZip(out);
      for (const v of LEAKS) for (const e of z.entries) assert.ok(!has(e.read(), v), `${v} in ${e.name}`);
      assert.deepEqual(Buffer.from(z.entries.find((e) => e.name === 'word/media/image1.webp').read()), keptWebp());
      assert.deepEqual(raw(out, 'word/media/image2.webp'), raw(input, 'word/media/image2.webp'));
      assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
    }
  });

  test('keepImageMeta copies the WebP as it is', () => {
    const input = webpDocx();
    const out = writeOfficeMetadata(input, {}, { keepImageMeta: true });
    assert.deepEqual(raw(out, 'word/media/image1.webp'), raw(input, 'word/media/image1.webp'));
  });
});
