// Metadata inside the image data itself: EXIF, XMP and Photoshop segments
// and comments in a JPEG (DCTDecode), XML and UUID boxes in a JPEG 2000
// (JPXDecode), and the file links (/OPI, /Ref, /ID) of placed images and
// forms; in Office files, the same in JPEG and PNG media parts. A plain
// save leaves them out, the picture stays the same.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { stripJpeg, stripJpx, jpegMetadata, jpxMetadata, stripPng, pngMetadata } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { crc32 } from 'node:zlib';
import { PDFDocument } from '../src/document.js';
import { PDFStream } from '../src/objects.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages, stream, findValue, openPdf, pdfjs } from './helpers.js';

const seg = (marker, body) => {
  const b = Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};

// A 1x1 grey baseline JPEG: one Huffman code per table, DC difference 0
// and end of block, so the pixel is mid grey (128).
const JFIF = seg(0xe0, 'JFIF\0\x01\x01\0\0\x01\0\x01\0\0');
const DQT = seg(0xdb, `\0${'\x01'.repeat(64)}`);
const SOF0 = seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0');
const DHT_DC = seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`);
const DHT_AC = seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`);
const SOS = seg(0xda, '\x01\x01\x00\x00\x3f\x00');
const SCAN = Buffer.from([0x3f]);
const SOI = Buffer.from([0xff, 0xd8]);
const EOI = Buffer.from([0xff, 0xd9]);
const plainJpeg = () => Buffer.concat([SOI, JFIF, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);

// EXIF: a little-endian TIFF with Make, Artist and a GPS IFD.
function exifBody() {
  const entries = [];
  const extra = [];
  let extraAt = 8 + 2 + 3 * 12 + 4;
  const ascii = (tag, s) => {
    const b = Buffer.from(`${s}\0`, 'latin1');
    entries.push([tag, 2, b.length, extraAt]);
    extra.push(b);
    extraAt += b.length;
  };
  ascii(0x010f, 'Jane Camera');
  ascii(0x013b, 'Jane Photographer SN 4711-0815');
  const gpsAt = extraAt;
  entries.push([0x8825, 4, 1, gpsAt]);
  const gps = Buffer.alloc(2 + 12 + 4);
  gps.writeUInt16LE(1, 0);
  gps.writeUInt16LE(0x0001, 2); // GPSLatitudeRef
  gps.writeUInt16LE(2, 4);
  gps.writeUInt32LE(2, 6);
  gps.write('N\0', 10, 'latin1');
  const ifd = Buffer.alloc(2 + entries.length * 12 + 4);
  ifd.writeUInt16LE(entries.length, 0);
  entries.forEach(([tag, type, count, value], i) => {
    ifd.writeUInt16LE(tag, 2 + i * 12);
    ifd.writeUInt16LE(type, 4 + i * 12);
    ifd.writeUInt32LE(count, 6 + i * 12);
    ifd.writeUInt32LE(value, 10 + i * 12);
  });
  const tiff = Buffer.concat([Buffer.from('II*\0\x08\0\0\0', 'latin1'), ifd, ...extra, gps, Buffer.from('GPS 52.5200N 13.4050E', 'latin1')]);
  return `Exif\0\0${tiff.toString('latin1')}`;
}

const ICC = seg(0xe2, 'ICC_PROFILE\0\x01\x01fake profile bytes');
const ADOBE = seg(0xee, 'Adobe\0\x64\0\0\0\0\x01');
const EXIF = seg(0xe1, exifBody());
const XMP = seg(0xe1, 'http://ns.adobe.com/xap/1.0/\0<x:xmpmeta><dc:creator>Jane Xmp</dc:creator></x:xmpmeta>');
const IRB = seg(0xed, 'Photoshop 3.0\x008BIM\x04\x04\0\0\0\0\0\x10Jane Photoshop\0\0');
const COM = seg(0xfe, 'Shot by Jane Comment');
const MPF = seg(0xe2, 'MPF\0II*\0');
const leakyJpeg = () => Buffer.concat([SOI, JFIF, EXIF, XMP, ICC, IRB, COM, ADOBE, MPF, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI,
  SOI, seg(0xe1, 'Exif\0\0Jane Appended'), EOI]);
const keptJpeg = () => Buffer.concat([SOI, JFIF, ICC, ADOBE, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);

const LEAKS = ['Jane Camera', 'Jane Photographer', 'GPS 52.5200N', 'Jane Xmp', 'Jane Photoshop', 'Jane Comment', 'Jane Appended'];

function imagePdf(jpeg, imageDict = '') {
  const ps = pages(['Photo page']).map(([n, b]) => (n === 3 ? [n, b.replace('/Resources <<', '/Resources << /XObject << /Im1 50 0 R >>')] : [n, b]));
  // Draw the image after the text.
  const withDraw = ps.map(([n, b]) => (n === 4 ? [n, stream('', 'q 10 0 0 10 0 0 cm /Im1 Do Q')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...withDraw,
      [50, stream(`/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /DCTDecode${imageDict}`, jpeg)],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

// The image stream of a written file, read back with metaset's own parser.
function imageStream(bytes) {
  const doc = new PDFDocument(bytes);
  for (const n of doc.xref.keys()) {
    const o = doc.getObject(n, 0);
    if (o instanceof PDFStream && o.dict.nameOf('Subtype') === 'Image') return o;
  }
  return null;
}

// pdf.js draws the page and decodes the image: its pixel.
async function pdfjsPixel(bytes) {
  const doc = await openPdf(bytes);
  try {
    const page = await doc.getPage(1);
    const ops = await page.getOperatorList();
    const i = ops.fnArray.indexOf(pdfjs.OPS.paintImageXObject);
    assert.ok(i >= 0, 'the page paints the image');
    const id = ops.argsArray[i][0];
    const img = await new Promise((resolve) => page.objs.get(id, resolve));
    return { width: img.width, height: img.height, first: img.data?.[0] };
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

describe('JPEG segments', () => {
  test('the hand-made JPEG decodes in pdf.js as one grey pixel', async () => {
    const px = await pdfjsPixel(imagePdf(plainJpeg()));
    assert.equal(px.width, 1);
    assert.equal(px.height, 1);
    assert.ok(Math.abs(px.first - 128) <= 2, `grey, got ${px.first}`);
  });

  test('stripJpeg drops EXIF, XMP, Photoshop, comments, MPF and appended pictures; keeps JFIF, ICC and Adobe', () => {
    const out = stripJpeg(new Uint8Array(leakyJpeg()));
    assert.ok(out);
    assert.deepEqual(Buffer.from(out), keptJpeg());
    assert.deepEqual(jpegMetadata(new Uint8Array(leakyJpeg())).sort(), ['EXIF', 'MPF', 'Photoshop', 'XMP', 'appended data', 'comment'].sort());
    assert.deepEqual(jpegMetadata(out), []);
  });

  test('a JPEG without metadata, or a broken one, is left as it is', () => {
    assert.equal(stripJpeg(new Uint8Array(plainJpeg())), null);
    const broken = Buffer.concat([SOI, JFIF, Buffer.from([0xff, 0xe1, 0xff, 0xff]), Buffer.from('Exif')]);
    assert.equal(stripJpeg(new Uint8Array(broken)), null);
    assert.equal(stripJpeg(new Uint8Array([1, 2, 3])), null);
  });

  test('progressive-style data: markers between scans are walked, stuffed 0xFF00 is not a marker', () => {
    const scan = Buffer.from([0x12, 0xff, 0x00, 0x34, 0xff, 0xd0, 0x56]);
    const two = Buffer.concat([SOI, COM, DQT, SOF0, DHT_DC, SOS, scan, DHT_AC, COM, SOS, scan, EOI]);
    const out = stripJpeg(new Uint8Array(two));
    assert.deepEqual(Buffer.from(out), Buffer.concat([SOI, DQT, SOF0, DHT_DC, SOS, scan, DHT_AC, SOS, scan, EOI]));
  });
});

describe('Content Credentials and stray bytes', () => {
  // An APP11 JUMBF segment: "JP", box instance En, sequence Z, then a box.
  const app11 = (en, z, box) => {
    const h = Buffer.alloc(8);
    h.write('JP', 0, 'latin1');
    h.writeUInt16BE(en, 2);
    h.writeUInt32BE(z, 4);
    return seg(0xeb, Buffer.concat([h, box]).toString('latin1'));
  };
  const jbox = (type, body) => {
    const b = Buffer.from(body, 'latin1');
    const h = Buffer.alloc(8);
    h.writeUInt32BE(b.length + 8, 0);
    h.write(type, 4, 'latin1');
    return Buffer.concat([h, b]);
  };
  const c2paLabel = jbox('jumd', `c2pa\x00\x11\x00\x10\x80\x00\x00\xaa\x00\x38\x9b\x71\x03c2pa\0`);
  const C2PA1 = app11(1, 1, jbox('jumb', `${c2paLabel.toString('latin1')}Jane C2pa Creator`));
  const C2PA2 = app11(1, 2, jbox('jumb', 'continued Jane C2pa'));
  const XT = app11(2, 1, jbox('jumb', `${jbox('jumd', '\x01\x02\x03\x04xt-label\0').toString('latin1')}hdr data`));

  test('APP11 C2PA segments go, all parts of the same box; other APP11 data stays', () => {
    const jpeg = Buffer.concat([SOI, JFIF, C2PA1, XT, C2PA2, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);
    assert.deepEqual(jpegMetadata(new Uint8Array(jpeg)), ['Content Credentials']);
    const out = Buffer.from(stripJpeg(new Uint8Array(jpeg)));
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, XT, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]));
    assert.equal(stripJpeg(new Uint8Array(out)), null);
  });

  test('a caBX chunk in a PNG goes', () => {
    const png = Buffer.concat([PNG_SIG, IHDR, chunk('caBX', 'jumbJane C2pa'), IDAT, IEND]);
    assert.deepEqual(pngMetadata(new Uint8Array(png)), ['Content Credentials']);
    assert.deepEqual(Buffer.from(stripPng(new Uint8Array(png))), Buffer.concat([PNG_SIG, IHDR, IDAT, IEND]));
  });

  test('stray bytes between segments are skipped as decoders do; EXIF after them is found and goes', () => {
    const junk = Buffer.from('Jane\x00\xff\x00junk');
    const jpeg = Buffer.concat([SOI, JFIF, junk, EXIF, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);
    assert.deepEqual(jpegMetadata(new Uint8Array(jpeg)), ['EXIF']);
    const out = Buffer.from(stripJpeg(new Uint8Array(jpeg)));
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]));
    // Stray bytes alone are not metadata: such a file is left as it is.
    assert.equal(stripJpeg(new Uint8Array(Buffer.concat([SOI, JFIF, junk, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]))), null);
  });
});

describe('JPEG images in a PDF', () => {
  test('a plain save and remove-all leave the camera data out; the image still decodes with the right /Length', async () => {
    for (const changes of [{ info: { Author: 'Grace Newauthor' } }, { removeAll: true }]) {
      const out = writeMetadata(imagePdf(leakyJpeg()), changes);
      for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], `${v} gone (${JSON.stringify(changes)})`);
      const s = imageStream(out);
      assert.deepEqual(Buffer.from(s.data), keptJpeg());
      assert.equal(s.dict.get('Length'), s.data.length);
      const px = await pdfjsPixel(out);
      assert.equal(px.width, 1);
      assert.ok(Math.abs(px.first - 128) <= 2);
    }
  });

  test('keepNestedXmp keeps the image data as it was', () => {
    const out = writeMetadata(imagePdf(leakyJpeg()), { keepNestedXmp: true });
    assert.ok(findValue(out, 'Jane Camera').length);
    assert.deepEqual(Buffer.from(imageStream(out).data), leakyJpeg());
  });

  test('a page thumbnail (an image stream without /Subtype) is cleaned too', () => {
    const ps = pages(['Thumb']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Thumb 60 0 R')] : [n, b]));
    const pdf = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...ps,
        [60, stream('/Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter [/DCTDecode]', leakyJpeg())]],
      trailer: '/Root 1 0 R',
    }]);
    const out = writeMetadata(pdf, { removeAll: true });
    for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], v);
  });

  test('readMetadata warns that images carry camera data; the new copy has none', async () => {
    const before = readMetadata(imagePdf(leakyJpeg()));
    const w = before.warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w);
    assert.equal(w.count, 1);
    assert.equal(w.dropped, true);
    assert.deepEqual(w.names, []);
    assert.doesNotMatch(w.message, /safe/i);
    assert.deepEqual(w.kinds, ['EXIF', 'XMP', 'Photoshop', 'comment', 'MPF', 'appended data'].sort());
    const after = writeMetadata(imagePdf(leakyJpeg()), {});
    assert.equal(readMetadata(after).warnings.find((x) => x.type === 'image-camera-data'), undefined);
    assert.equal(readMetadata(imagePdf(plainJpeg())).warnings.length, 0);

    const doc = await openFile('cv.pdf', imagePdf(leakyJpeg()));
    const note = doc.hidden.find((n) => n.type === 'image-camera-data');
    assert.ok(note.dropped);
    assert.match(note.text, /^An image in this PDF carries camera data/);
    assert.match(note.text, /metaset leaves this out of the new copy\.$/);
    assert.doesNotMatch(note.text, /safe/i);
    const back = await openFile('cv.pdf', after);
    assert.deepEqual(hiddenGone(doc.hidden, back.hidden), ['camera data in images']);
  });
});

describe('JPEG 2000 boxes', () => {
  const box = (type, body) => {
    const b = Buffer.from(body, 'latin1');
    const h = Buffer.alloc(8);
    h.writeUInt32BE(b.length + 8, 0);
    h.write(type, 4, 'latin1');
    return Buffer.concat([h, b]);
  };
  const sig = box('jP  ', '\r\n\x87\n');
  const ftyp = box('ftyp', 'jp2 \0\0\0\0jp2 ');
  const jp2h = box('jp2h', 'ihdr-and-colr');
  const code = Buffer.concat([Buffer.from([0, 0, 0, 0]), Buffer.from('jp2c\xff\x4f\xff\x51codestream', 'latin1')]); // length 0: to the end

  test('xml, uuid, uinf and IPR boxes go; the header and codestream stay byte for byte', () => {
    const leaky = Buffer.concat([sig, ftyp, box('xml ', '<x>Jane Jpx</x>'), jp2h, box('uuid', `${'\x01'.repeat(16)}Jane Uuid`),
      box('uinf', 'Jane Uinf'), box('jp2i', 'Jane Ipr'), code]);
    assert.deepEqual(jpxMetadata(new Uint8Array(leaky)).sort(), ['IPR', 'UUID', 'XML'].sort());
    const out = stripJpx(new Uint8Array(leaky));
    assert.deepEqual(Buffer.from(out), Buffer.concat([sig, ftyp, jp2h, code]));
    assert.deepEqual(jpxMetadata(out), []);
    assert.equal(stripJpx(new Uint8Array(Buffer.concat([sig, ftyp, jp2h, code]))), null);
    assert.equal(stripJpx(new Uint8Array([0xff, 0x4f, 0xff, 0x51])), null, 'a bare codestream has no boxes');
    assert.equal(stripJpx(new Uint8Array(Buffer.concat([sig, Buffer.from([0, 0, 0, 99]), Buffer.from('xml ')]))), null, 'broken: left alone');
  });

  test('a file with a fragment table is left alone: its offsets would point past moved bytes', () => {
    const ftbl = box('ftbl', 'flst-with-file-offsets');
    const leaky = Buffer.concat([sig, ftyp, box('xml ', '<x>Jane Jpx</x>'), jp2h, ftbl, code]);
    assert.equal(stripJpx(new Uint8Array(leaky)), null);
  });

  test('an asoc box with XML in it goes, and C2PA; XML deeper in another box is still reported', () => {
    const asoc = box('asoc', Buffer.concat([box('lbl ', 'Jane Label'), box('xml ', '<x>Jane Asoc</x>')]).toString('latin1'));
    const leaky = Buffer.concat([sig, ftyp, jp2h, asoc, code]);
    assert.deepEqual(jpxMetadata(new Uint8Array(leaky)), ['XML']);
    assert.deepEqual(Buffer.from(stripJpx(new Uint8Array(leaky))), Buffer.concat([sig, ftyp, jp2h, code]));
    const inJpch = box('jpch', Buffer.concat([box('jp2h', 'x'), box('xml ', '<x>Jane Deep</x>')]).toString('latin1'));
    const deep = Buffer.concat([sig, ftyp, jp2h, inJpch, code]);
    assert.deepEqual(jpxMetadata(new Uint8Array(deep)), ['XML'], 'reported');
    assert.equal(stripJpx(new Uint8Array(deep)), null, 'not reachable without rewriting jpch: left as it is');
    const c2pa = box('jumb', `${box('jumd', 'c2pa\x00\x11\x00\x10\x80\x00\x00\xaa\x00\x38\x9b\x71\x03c2pa\0').toString('latin1')}Jane C2pa`);
    const withC2pa = Buffer.concat([sig, ftyp, jp2h, c2pa, code]);
    assert.deepEqual(jpxMetadata(new Uint8Array(withC2pa)), ['Content Credentials']);
    assert.deepEqual(Buffer.from(stripJpx(new Uint8Array(withC2pa))), Buffer.concat([sig, ftyp, jp2h, code]));
    const ftblInJpch = box('jpch', box('ftbl', 'flst').toString('latin1'));
    assert.equal(stripJpx(new Uint8Array(Buffer.concat([sig, ftyp, box('xml ', 'Jane'), jp2h, ftblInJpch, code]))), null);
  });

  test('in a PDF, a JPXDecode image loses its XML box', () => {
    const jpx = Buffer.concat([sig, ftyp, box('xml ', '<x>Jane Jpx</x>'), jp2h, code]);
    const pdf = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['J']),
        [50, stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /Filter /JPXDecode', jpx)]],
      trailer: '/Root 1 0 R',
    }]);
    // Only reachable objects are written: hang the image on the catalog.
    const reach = Buffer.from(Buffer.from(pdf).toString('latin1').replace('<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Catalog /Pages 2 0 R /X 50 0 R >>'), 'latin1');
    const out = writeMetadata(new Uint8Array(reach), { removeAll: true });
    assert.deepEqual(findValue(out, 'Jane Jpx'), []);
    assert.ok(Buffer.from(out).includes(Buffer.from('codestream')));
  });
});

describe('file links on placed images and forms', () => {
  test('/OPI, /Ref and /ID go with app private data; keepPieceInfo keeps them', () => {
    const ps = pages(['Links']).map(([n, b]) => (n === 3 ? [n, b.replace('/Resources <<', '/Resources << /XObject << /Im1 50 0 R /Fm1 52 0 R >>')] : [n, b]));
    const pdf = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...ps,
        [50, stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /ID (JaneWebCaptureId) /OPI << /2.0 51 0 R >>', '\x80')],
        [51, '<< /Type /OPI /Version 2.0 /F (C:\\\\Users\\\\jane.doe\\\\Pictures\\\\portrait-hires.tif) >>'],
        [52, stream('/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Ref << /F 53 0 R /Page 0 >>', '')],
        [53, '<< /Type /Filespec /F (/Users/jane.doe/Documents/letterhead.pdf) >>']],
      trailer: '/Root 1 0 R',
    }]);
    const leaks = ['jane.doe', 'JaneWebCaptureId'];
    const out = writeMetadata(pdf, {});
    for (const v of leaks) assert.deepEqual(findValue(out, v), [], v);
    const s = Buffer.from(out).toString('latin1');
    assert.doesNotMatch(s, /\/OPI|\/Ref|\/Filespec/);
    const kept = writeMetadata(pdf, { keepPieceInfo: true });
    for (const v of leaks) assert.ok(findValue(kept, v).length, v);
  });
});

// ---------------------------------------------------------------- Office media

const chunk = (type, body) => {
  const b = Buffer.from(body, 'latin1');
  const head = Buffer.alloc(8);
  head.writeUInt32BE(b.length, 0);
  head.write(type, 4, 'latin1');
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), b])), 0);
  return Buffer.concat([head, b, crc]);
};
const PNG_SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const IHDR = chunk('IHDR', '\0\0\0\x01\0\0\0\x01\x08\0\0\0\0'); // 1x1 grey
const IDAT = chunk('IDAT', '\x78\x9c\x63\x68\x00\x00\x00\x82\x00\x81');
const IEND = chunk('IEND', '');
const PNG_KEEP = [chunk('iCCP', 'icc\0\0fake'), chunk('sRGB', '\0'), chunk('gAMA', '\0\0\xb1\x8f'), chunk('pHYs', '\0\0\x0b\x13\0\0\x0b\x13\x01')];
const leakyPng = () => Buffer.concat([PNG_SIG, IHDR, PNG_KEEP[0], chunk('tEXt', 'Author\0Jane Png'), PNG_KEEP[1], PNG_KEEP[2],
  chunk('iTXt', 'XML:com.adobe.xmp\0\0\0\0\0<x>Jane Itxt</x>'), chunk('zTXt', 'Comment\0\0x'), chunk('eXIf', 'MM\0*Jane Exif'),
  chunk('tIME', '\x07\xea\x0c\x11\x01\x02\x03'), PNG_KEEP[3], IDAT, IEND]);
const keptPng = () => Buffer.concat([PNG_SIG, IHDR, PNG_KEEP[0], PNG_KEEP[1], PNG_KEEP[2], PNG_KEEP[3], IDAT, IEND]);
const plainPng = () => Buffer.concat([PNG_SIG, IHDR, IDAT, IEND]);

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png" ContentType="image/png"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
  + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Jane Doe CV</w:t></w:r></w:p></w:body></w:document>';
const CORE = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Jane Doe</dc:creator></cp:coreProperties>';

// A CV with a leaky photo and a leaky PNG, a clean JPEG and PNG, and one
// leaky JPEG stored (not deflated).
function cvDocx() {
  const t = { time: 0x6000, date: 0x5a21 };
  return writeZip([
    { name: '[Content_Types].xml', data: CT, ...t },
    { name: '_rels/.rels', data: RELS, ...t },
    { name: 'word/document.xml', data: DOC, ...t },
    { name: 'docProps/core.xml', data: CORE, ...t },
    { name: 'word/media/image1.jpeg', data: new Uint8Array(leakyJpeg()), method: 8, ...t },
    { name: 'word/media/image2.png', data: new Uint8Array(leakyPng()), method: 8, ...t },
    { name: 'word/media/image3.jpeg', data: new Uint8Array(plainJpeg()), method: 8, ...t },
    { name: 'word/media/image4.png', data: new Uint8Array(plainPng()), method: 0, ...t },
    { name: 'word/media/image5.jpg', data: new Uint8Array(leakyJpeg()), method: 0, ...t },
  ]);
}
const OFFICE_LEAKS = [...LEAKS, 'Jane Png', 'Jane Itxt', 'Jane Exif'];
const raw = (bytes, e) => Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
const entry = (bytes, name) => readZip(bytes).entries.find((e) => e.name === name);

describe('PNG chunks', () => {
  test('stripPng drops tEXt, zTXt, iTXt, eXIf and tIME; keeps iCCP, sRGB, gAMA, pHYs and the image', () => {
    assert.deepEqual(pngMetadata(new Uint8Array(leakyPng())).sort(), ['EXIF', 'text', 'time']);
    const out = stripPng(new Uint8Array(leakyPng()));
    assert.deepEqual(Buffer.from(out), keptPng());
    assert.equal(stripPng(new Uint8Array(plainPng())), null);
    assert.equal(stripPng(new Uint8Array(Buffer.concat([PNG_SIG, IHDR]))), null, 'no IEND: left alone');
  });
});

describe('Office media', () => {
  test('readOfficeMetadata warns about the pictures that carry camera data', async () => {
    const m = readOfficeMetadata(cvDocx());
    const w = m.warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w);
    assert.deepEqual(w.parts, ['word/media/image1.jpeg', 'word/media/image2.png', 'word/media/image5.jpg']);
    assert.equal(w.count, 3);
    assert.equal(w.dropped, true);
    assert.deepEqual(w.names, []);
    assert.doesNotMatch(w.message, /safe/i);
    const doc = await openFile('cv.docx', cvDocx());
    const note = doc.hidden.find((n) => n.type === 'image-camera-data');
    assert.ok(note.dropped);
    assert.match(note.text, /^3 pictures in this document carry camera data inside the picture file/);
    assert.match(note.text, /metaset leaves this out of the new copy\.$/);
  });

  test('a save strips the leaky pictures; the clean ones are copied byte for byte', () => {
    const input = cvDocx();
    for (const options of [{}, { removeAll: true }, { zip: { versionMadeBy: 45, flags: 6, dosEpoch: true } }]) {
      const out = writeOfficeMetadata(input, { core: { title: 'CV' } }, options);
      const z = readZip(out);
      const read = (n) => Buffer.from(z.entries.find((e) => e.name === n).read());
      for (const v of OFFICE_LEAKS) for (const e of z.entries) assert.ok(!Buffer.from(e.read()).includes(Buffer.from(v, 'latin1')), `${v} in ${e.name}`);
      assert.deepEqual(read('word/media/image1.jpeg'), keptJpeg());
      assert.deepEqual(read('word/media/image2.png'), keptPng());
      assert.deepEqual(read('word/media/image5.jpg'), keptJpeg());
      for (const n of ['word/media/image3.jpeg', 'word/media/image4.png', 'word/document.xml']) {
        assert.deepEqual(raw(out, entry(out, n)), raw(input, entry(input, n)), `${n} copied as it was`);
      }
      if (options.zip) {
        const e = entry(out, 'word/media/image1.jpeg');
        assert.equal(e.versionMadeBy, 45);
        assert.equal(e.method, 8);
      }
      assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
    }
  });

  test('keepImageMeta keeps the pictures as they were', () => {
    const input = cvDocx();
    const out = writeOfficeMetadata(input, { core: { title: 'CV' } }, { keepImageMeta: true });
    for (const n of ['word/media/image1.jpeg', 'word/media/image2.png', 'word/media/image5.jpg']) {
      assert.deepEqual(raw(out, entry(out, n)), raw(input, entry(input, n)), n);
    }
  });

  test('a file with clean pictures only is copied part for part', () => {
    const input = cvDocx();
    const out = writeOfficeMetadata(input, {}, {});
    const again = writeOfficeMetadata(out, {}, {});
    assert.deepEqual(Buffer.from(again), Buffer.from(out), 'nothing left to strip: the second save changes nothing');
  });
});

describe('EXIF Orientation', () => {
  // EXIF with Make "Jane Camera" and Orientation 6 (turned 90 degrees), little-endian.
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

  test('a turned JPEG keeps only its Orientation, in place of the old EXIF', () => {
    const jpeg = Buffer.concat([SOI, JFIF, seg(0xe1, `Exif\0\0${tiff().toString('latin1')}`), COM, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);
    const out = Buffer.from(stripJpeg(new Uint8Array(jpeg)));
    assert.ok(!out.includes(Buffer.from('Jane Camera')));
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, seg(0xe1, `Exif\0\0${minimal.toString('latin1')}`), DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]));
    assert.deepEqual(jpegMetadata(new Uint8Array(out)), [], 'an Orientation-only EXIF is not reported');
    assert.equal(stripJpeg(new Uint8Array(out)), null, 'a second pass changes nothing');
  });

  test('fill bytes before the EXIF segment do not lose the Orientation', () => {
    // 0xFF fill bytes may come before any marker; the EXIF data starts after them.
    const exif = Buffer.concat([Buffer.from([0xff, 0xff]), seg(0xe1, `Exif\0\0${tiff().toString('latin1')}`)]);
    const jpeg = Buffer.concat([SOI, JFIF, exif, DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);
    const out = Buffer.from(stripJpeg(new Uint8Array(jpeg)));
    assert.ok(!out.includes(Buffer.from('Jane Camera')));
    assert.deepEqual(out, Buffer.concat([SOI, JFIF, seg(0xe1, `Exif\0\0${minimal.toString('latin1')}`), DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]));
  });

  test('a big-endian EXIF keeps its Orientation too', () => {
    const t = Buffer.alloc(8 + 2 + 12 + 4);
    t.write('MM\0*', 0, 'latin1');
    t.writeUInt32BE(8, 4);
    t.writeUInt16BE(1, 8);
    t.writeUInt16BE(0x0112, 10); t.writeUInt16BE(3, 12); t.writeUInt32BE(1, 14); t.writeUInt16BE(6, 18);
    const body = Buffer.concat([t, Buffer.from('Jane Padding')]);
    const jpeg = Buffer.concat([SOI, seg(0xe1, `Exif\0\0${body.toString('latin1')}`), DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]);
    const out = Buffer.from(stripJpeg(new Uint8Array(jpeg)));
    assert.deepEqual(out, Buffer.concat([SOI, seg(0xe1, `Exif\0\0${minimal.toString('latin1')}`), DQT, SOF0, DHT_DC, DHT_AC, SOS, SCAN, EOI]));
  });

  test('a turned PNG keeps an eXIf chunk with only its Orientation and a right CRC', () => {
    const png = Buffer.concat([PNG_SIG, IHDR, chunk('eXIf', tiff().toString('latin1')), IDAT, IEND]);
    const out = Buffer.from(stripPng(new Uint8Array(png)));
    assert.deepEqual(out, Buffer.concat([PNG_SIG, IHDR, chunk('eXIf', minimal.toString('latin1')), IDAT, IEND]));
    assert.deepEqual(pngMetadata(new Uint8Array(out)), []);
    assert.equal(stripPng(new Uint8Array(out)), null);
  });
});
