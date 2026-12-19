// Besides EXIF (APP1) and Photoshop data (APP13), cameras and apps keep data
// of their own in other JPEG application segments: GoPro (APP6: model,
// firmware and serial number), Kodak "Meta" (APP3), Ricoh "RMETA" (APP5),
// Pentax and Qualcomm camera settings (APP7), FlashPix (APP2 "FPXR"), and a
// JFIF extension (APP0 "JFXX") can hold a thumbnail from before a crop. A
// save leaves them out; JFIF, ICC, SPIFF, JPEG XT and Adobe segments stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { jpegMetadata, stripJpeg } from '../src/image-meta.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { makePdf, stream, findValue } from './helpers.js';

const seg = (marker, body) => {
  const b = Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};

// A 1x1 grey baseline JPEG, as in image-meta.test.js.
const JFIF = seg(0xe0, 'JFIF\0\x01\x01\0\0\x01\0\x01\0\0');
const DQT = seg(0xdb, `\0${'\x01'.repeat(64)}`);
const SOF0 = seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0');
const DHT_DC = seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`);
const DHT_AC = seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`);
const SOS = seg(0xda, '\x01\x01\x00\x00\x3f\x00');
const SCAN = Buffer.from([0x3f]);
const SOI = Buffer.from([0xff, 0xd8]);
const EOI = Buffer.from([0xff, 0xd9]);
const ICC = seg(0xe2, 'ICC_PROFILE\0\x01\x01fake profile bytes');
const SPIFF = seg(0xe8, 'SPIFF\0\x01\x00\x01\x03\x00\x01\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x48\x00\x00\x00\x48');
const XT = seg(0xeb, 'JP\0\x01\0\0\0\x01\0\0\0\x10jumbtest');
const ADOBE = seg(0xee, 'Adobe\0\x64\0\0\0\0\x01');

const THUMB = seg(0xe0, 'JFXX\0\x13\x01\x01Uncropped Thumbnail');
const FPXR = seg(0xe2, 'FPXR\0\0Kodak FlashPix Camera Data');
const KODAK = seg(0xe3, 'META\0\0Kodak DC Serial 4711');
const RICOH = seg(0xe5, 'RMETA\0Ricoh Owner Jane');
const GOPRO = seg(0xe6, 'GoPro\0HERO12 Black C3501325 SN 0815-4711');
const PENTAX = seg(0xe7, 'PENTAX \0Pentax K-3 Settings');
const APP9 = seg(0xe9, 'Media Jukebox\0<Name>Jane Jukebox</Name>');
const APP10 = seg(0xea, 'AROT\0\0Rotation Data');
const APP15 = seg(0xef, 'Q\0Editor Quality Note');
const LEAKS = ['Uncropped Thumbnail', 'Kodak FlashPix', 'Kodak DC Serial 4711', 'Ricoh Owner Jane', 'C3501325 SN 0815-4711', 'Pentax K-3', 'Jane Jukebox', 'Rotation Data', 'Editor Quality Note'];

const body = [DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI];
const keep = [JFIF, ICC, SPIFF, XT, ADOBE];
const leaky = () => Buffer.concat([SOI, JFIF, THUMB, ICC, FPXR, KODAK, RICOH, GOPRO, PENTAX, SPIFF, APP9, APP10, XT, APP15, ADOBE, ...body]);
const kept = () => Buffer.concat([SOI, ...keep, ...body]);

describe('camera and app data in other JPEG segments', () => {
  test('is reported by kind', () => {
    assert.deepEqual(jpegMetadata(leaky()), ['thumbnail', 'FlashPix', 'APP3', 'APP5', 'APP6', 'APP7', 'APP9', 'APP10', 'APP15']);
    assert.deepEqual(jpegMetadata(kept()), []);
  });

  test('is taken out; JFIF, ICC, SPIFF, JPEG XT and Adobe stay', () => {
    assert.deepEqual(Buffer.from(stripJpeg(leaky())), kept());
    assert.equal(stripJpeg(kept()), null, 'nothing to take out');
  });

  test('a PDF save takes it out of a placed photo', () => {
    const image = stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /DCTDecode', leaky());
    const input = makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>'],
        [4, stream('', 'q 100 0 0 100 0 0 cm /Im1 Do Q')],
        [5, image],
        [10, '<< /Author (Jane Doe) >>'],
      ],
      trailer: '/Root 1 0 R /Info 10 0 R',
    }]);
    for (const v of LEAKS) assert.ok(findValue(input, v).length, `the input holds ${v}`);
    const out = writeMetadata(input, { info: { Author: 'Jane Doe' } });
    for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], v);
    assert.ok(Buffer.from(out).includes(kept()), 'the picture itself is the same');
    assert.equal(readMetadata(out).pageCount, 1);
  });

  test('an Office save takes it out of a media part', () => {
    const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
    const input = writeZip([
      ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
      ['_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`],
      ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`],
      ['word/media/image1.jpeg', new Uint8Array(leaky())],
    ].map(([name, data]) => ({ name, data, method: 8, time: 0x6000, date: 0x5a21 })));
    const out = writeOfficeMetadata(input, { core: { title: 'CV' } });
    const media = readZip(out).entries.find((e) => e.name === 'word/media/image1.jpeg').read();
    assert.deepEqual(Buffer.from(media), kept());
  });
});
