// JPEG images that a PDF stores under a text or Flate layer as well as
// their own filter: [/ASCII85Decode /DCTDecode] (how ReportLab writes
// them), [/ASCIIHexDecode /DCTDecode] or [/FlateDecode /DCTDecode]. The
// EXIF, XMP and comments inside are reported and left out like those of a
// plain /DCTDecode image; the new copy keeps the picture under /DCTDecode
// alone.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFStream } from '../src/objects.js';
import { makePdf, pages, stream, findValue, openPdf, pdfjs } from './helpers.js';

const seg = (marker, body) => {
  const b = Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};

// A 1x1 mid-grey baseline JPEG, with and without metadata segments.
const SOI = Buffer.from([0xff, 0xd8]);
const JFIF = seg(0xe0, 'JFIF\0\x01\x01\0\0\x01\0\x01\0\0');
const BODY = Buffer.concat([
  seg(0xdb, `\0${'\x01'.repeat(64)}`), seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0'),
  seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`), seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`),
  seg(0xda, '\x01\x01\x00\x00\x3f\x00'), Buffer.from([0x3f, 0xff, 0xd9]),
]);
const LEAKS = ['Jane Exif Camera', 'Jane Xmp', 'Jane Comment'];
const leaky = Buffer.concat([SOI, JFIF,
  seg(0xe1, 'Exif\0\0MM\0*\0\0\0\x08\0\0\0\0\0\0Jane Exif Camera'),
  seg(0xe1, 'http://ns.adobe.com/xap/1.0/\0<x:xmpmeta><dc:creator>Jane Xmp</dc:creator></x:xmpmeta>'),
  seg(0xfe, 'Shot by Jane Comment'), BODY]);
const clean = Buffer.concat([SOI, JFIF, BODY]);

function ascii85(b) {
  let out = '';
  for (let i = 0; i < b.length; i += 4) {
    const k = Math.min(4, b.length - i);
    const c = Buffer.alloc(4);
    b.copy(c, 0, i, i + k);
    let n = c.readUInt32BE(0);
    if (n === 0 && k === 4) {
      out += 'z';
      continue;
    }
    const d = [];
    for (let j = 0; j < 5; j++) {
      d.unshift(String.fromCharCode(33 + (n % 85)));
      n = Math.floor(n / 85);
    }
    out += d.join('').slice(0, k + 1);
  }
  return Buffer.from(`${out}~>`, 'latin1');
}

const WRAPS = {
  ASCII85: ['/Filter [/ASCII85Decode /DCTDecode]', ascii85],
  ASCIIHex: ['/Filter [/AHx /DCT]', (b) => Buffer.from(`${b.toString('hex')}>`, 'latin1')],
  Flate: ['/Filter [/FlateDecode /DCTDecode] /DecodeParms [null << /ColorTransform 0 >>]', deflateSync],
  // One dictionary for both filters: pdf.js hands it to each of them.
  'ASCII85 with one /DecodeParms dictionary': ['/Filter [/ASCII85Decode /DCTDecode] /DecodeParms << /ColorTransform 0 >>', ascii85],
  // /DecodeParms as an indirect array, and as an indirect dictionary.
  'Flate with an indirect /DecodeParms array': ['/Filter [/FlateDecode /DCTDecode] /DecodeParms 60 0 R', deflateSync],
  'ASCIIHex with an indirect /DecodeParms dictionary': ['/Filter [/ASCIIHexDecode /DCTDecode] /DecodeParms 61 0 R', (b) => Buffer.from(`${b.toString('hex')}>`, 'latin1')],
};
const KEEPS_PARMS = new Set(['Flate', 'ASCII85 with one /DecodeParms dictionary', 'Flate with an indirect /DecodeParms array', 'ASCIIHex with an indirect /DecodeParms dictionary']);

function imagePdf(filter, data) {
  const ps = pages(['Photo page']).map(([n, b]) => {
    if (n === 3) return [n, b.replace('/Resources <<', '/Resources << /XObject << /Im1 50 0 R >>')];
    if (n === 4) return [n, stream('', 'q 10 0 0 10 0 0 cm /Im1 Do Q')];
    return [n, b];
  });
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      [50, stream(`/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 ${filter}`, data)],
      [60, '[null << /ColorTransform 0 >>]'],
      [61, '<< /ColorTransform 0 >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

function imageStream(bytes) {
  const doc = new PDFDocument(bytes);
  for (const n of doc.xref.keys()) {
    const o = doc.getObject(n, 0);
    if (o instanceof PDFStream && o.dict.nameOf('Subtype') === 'Image') return { doc, s: o };
  }
  return null;
}

async function pdfjsPixel(bytes) {
  const doc = await openPdf(bytes);
  try {
    const page = await doc.getPage(1);
    const ops = await page.getOperatorList();
    const i = ops.fnArray.indexOf(pdfjs.OPS.paintImageXObject);
    assert.ok(i >= 0, 'the page paints the image');
    const img = await new Promise((resolve) => page.objs.get(ops.argsArray[i][0], resolve));
    return { width: img.width, first: img.data?.[0] };
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

describe('JPEG images under ASCII85, ASCIIHex or Flate', () => {
  for (const [name, [filter, wrap]] of Object.entries(WRAPS)) {
    test(`${name}: the camera data is reported`, () => {
      const w = readMetadata(imagePdf(filter, wrap(leaky))).warnings.find((x) => x.type === 'image-camera-data');
      assert.ok(w, 'image-camera-data warning');
      assert.equal(w.count, 1);
      assert.match(w.message, /EXIF/);
      assert.match(w.message, /XMP/);
      assert.match(w.message, /comment/);
    });

    test(`${name}: a plain save and remove-all leave it out and keep the picture`, async () => {
      for (const changes of [{ info: { Author: 'Grace Newauthor' } }, { removeAll: true }]) {
        const out = writeMetadata(imagePdf(filter, wrap(leaky)), changes);
        const { doc, s } = imageStream(out);
        assert.equal(s.dict.nameOf('Filter'), 'DCTDecode', 'the picture is under /DCTDecode alone');
        assert.deepEqual(Buffer.from(s.data), clean);
        assert.equal(s.dict.get('Length'), s.data.length);
        for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], `${v} gone`);
        if (KEEPS_PARMS.has(name)) assert.equal(doc.resolve(s.dict.get('DecodeParms')).get('ColorTransform'), 0, 'the JPEG decode parameters stay');
        else assert.equal(s.dict.get('DecodeParms'), undefined);
        assert.equal(readMetadata(out).warnings.some((x) => x.type === 'image-camera-data'), false);
        const px = await pdfjsPixel(out);
        assert.equal(px.width, 1);
        assert.ok(Math.abs(px.first - 128) <= 2, `grey, got ${px.first}`);
      }
    });
  }

  test('keepNestedXmp keeps the wrapped image as it was', () => {
    const data = deflateSync(leaky);
    const { s } = imageStream(writeMetadata(imagePdf(WRAPS.Flate[0], data), { keepNestedXmp: true }));
    assert.deepEqual(Buffer.from(s.data), data);
    assert.ok(Array.isArray(s.dict.get('Filter')));
  });

  test('a wrapped JPEG without metadata is copied as it is', () => {
    const data = ascii85(clean);
    const pdf = imagePdf(WRAPS.ASCII85[0], data);
    assert.equal(readMetadata(pdf).warnings.some((x) => x.type === 'image-camera-data'), false);
    const { s } = imageStream(writeMetadata(pdf, { removeAll: true }));
    assert.deepEqual(Buffer.from(s.data), data);
    assert.deepEqual(s.dict.get('Filter').map((f) => f.name), ['ASCII85Decode', 'DCTDecode']);
  });
});
