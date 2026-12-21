// JPEG pictures cut short outside their image data: in the tables between
// the scans of a progressive JPEG, in a comment after a scan, or right after
// a segment. A JPEG cut short in a scan was already cleaned up to the cut;
// these are now cleaned the same way once a scan has started: the EXIF, XMP
// and comments before the cut are reported and left out, a cut table stays
// as it is, and a cut metadata segment goes whole. A file cut before its
// first scan is still left alone.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { jpegMetadata, stripJpeg, fileMetadata } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const L = (s) => Buffer.from(s, 'latin1');
const seg = (marker, body) => {
  const b = L(body);
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};
const SOI = Buffer.from([0xff, 0xd8]);
const DQT = seg(0xdb, `\0${'\x01'.repeat(64)}`);
const SOF2 = seg(0xc2, '\x08\0\x01\0\x01\x01\x01\x11\0');
const DHT_DC = seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`);
const DHT_AC = seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`);
const SOS = seg(0xda, '\x01\x01\x00\x00\x3f\x00');
const SCAN = Buffer.from([0x12, 0xff, 0x00, 0x34, 0xff, 0xd0, 0x56]);
const EXIF = seg(0xe1, 'Exif\0\0II*\0\x08\0\0\0\x01\0\x3b\x01\x02\0\x16\0\0\0\x1a\0\0\0\0\0\0\0Jane Cut Jpeg SN 4711\0');
const XMP = seg(0xe1, 'http://ns.adobe.com/xap/1.0/\0<x:xmpmeta><dc:creator>Jane Cut Jpeg Xmp</dc:creator></x:xmpmeta>');
const COM = seg(0xfe, 'Shot by Jane Cut Jpeg');
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));
const u8 = (...pieces) => new Uint8Array(Buffer.concat(pieces));

// The head of a progressive JPEG with metadata, up to the end of its first scan.
const HEAD = [SOI, EXIF, XMP, COM, DQT, SOF2, DHT_DC, SOS, SCAN];
const CLEAN = [SOI, DQT, SOF2, DHT_DC, SOS, SCAN];

describe('a JPEG cut short between its scans', () => {
  test('cut in the tables before the second scan: the metadata goes, the cut table stays', () => {
    const cut = DHT_AC.subarray(0, 9);
    const input = u8(...HEAD, cut);
    assert.deepEqual(jpegMetadata(input).sort(), ['EXIF', 'XMP', 'comment']);
    assert.deepEqual(fileMetadata(input).sort(), ['EXIF', 'XMP', 'comment']);
    const out = stripJpeg(input);
    assert.deepEqual(Buffer.from(out), Buffer.concat([...CLEAN, cut]));
    assert.deepEqual(jpegMetadata(out), []);
  });

  test('cut right after a whole table, or in a marker', () => {
    assert.deepEqual(Buffer.from(stripJpeg(u8(...HEAD, DHT_AC))), Buffer.concat([...CLEAN, DHT_AC]));
    assert.deepEqual(Buffer.from(stripJpeg(u8(...HEAD, DHT_AC.subarray(0, 3)))), Buffer.concat([...CLEAN, DHT_AC.subarray(0, 3)]));
    assert.deepEqual(Buffer.from(stripJpeg(u8(...HEAD, DHT_AC, SOS.subarray(0, 1)))), Buffer.concat([...CLEAN, DHT_AC, SOS.subarray(0, 1)]));
  });

  test('cut in the header of the second scan', () => {
    const cut = SOS.subarray(0, 6);
    assert.deepEqual(Buffer.from(stripJpeg(u8(...HEAD, DHT_AC, cut))), Buffer.concat([...CLEAN, DHT_AC, cut]));
  });

  test('a comment, EXIF or XMP segment cut short after a scan goes whole', () => {
    for (const [last, kind, keep] of [[COM, 'comment', 12], [EXIF, 'EXIF', 30], [XMP, 'XMP', 40]]) {
      const input = u8(...CLEAN, DHT_AC, last.subarray(0, keep));
      assert.deepEqual(jpegMetadata(input), [kind]);
      assert.deepEqual(Buffer.from(stripJpeg(input)), Buffer.concat([...CLEAN, DHT_AC]), kind);
    }
  });

  test('cut before the first scan, or with nothing to leave out: left alone', () => {
    const early = u8(SOI, EXIF, COM, DQT, SOF2, DHT_DC.subarray(0, 9));
    assert.deepEqual(jpegMetadata(early), []);
    assert.equal(stripJpeg(early), null);
    assert.equal(stripJpeg(u8(SOI, EXIF, COM, DQT, SOF2, DHT_DC)), null);
    assert.equal(stripJpeg(u8(...CLEAN, DHT_AC.subarray(0, 9))), null);
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="jpeg" ContentType="image/jpeg"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';

describe('in an Office file', () => {
  test('the picture is reported, and a save leaves its metadata out', () => {
    const input = writeZip([
      { name: '[Content_Types].xml', data: CT },
      { name: '_rels/.rels', data: RELS },
      { name: 'word/document.xml', data: DOC },
      { name: 'word/media/image1.jpeg', data: u8(...HEAD, DHT_AC.subarray(0, 9)), method: 8 },
    ]);
    const w = readOfficeMetadata(input).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w, 'an image-camera-data warning');
    assert.deepEqual(w.parts, ['word/media/image1.jpeg']);
    const out = writeOfficeMetadata(input, { core: { title: 'Cut' } });
    for (const e of readZip(out).entries) assert.ok(!has(e.read(), 'Jane Cut'), e.name);
    assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
  });
});
