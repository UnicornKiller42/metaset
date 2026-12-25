// JPEG pictures stored inline in a page's content (BI ... ID data EI), as
// ReportLab's drawInlineImage writes a JPEG file: the whole file, EXIF and
// all, under /F [/A85 /DCT]. The EXIF, XMP and comments inside are reported
// and left out as in an image XObject; the picture stays inline, under the
// filters it had, and the rest of the content is unchanged.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFStream } from '../src/objects.js';
import { cleanInline } from '../src/pdf-warnings.js';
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
// The EXIF block holds a thumbnail's end marker (FF D9), as EXIF thumbnails do.
const leaky = Buffer.concat([SOI, JFIF,
  seg(0xe1, 'Exif\0\0MM\0*\0\0\0\x08\0\0\0\0\0\0Jane Exif Camera\xff\xd9 EI'),
  seg(0xe1, 'http://ns.adobe.com/xap/1.0/\0<x:xmpmeta><dc:creator>Jane Xmp</dc:creator></x:xmpmeta>'),
  seg(0xfe, 'Shot by Jane Comment'), BODY]);
const clean = Buffer.concat([SOI, JFIF, BODY]);

// ASCII85, in lines of 60 as ReportLab writes it, or on one line as the
// new copy has it.
function ascii85(b, lines = true) {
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
  return lines ? `${out}~>`.match(/.{1,60}/g).join('\n') : `${out}~>`;
}
const hex = (b) => `${b.toString('hex')}>`;

const INLINE = {
  'ASCII85 (ReportLab)': (jpeg, lines = true) => `BI /W 1 /H 1 /BPC 8 /CS /DeviceGray /F [/A85 /DCT] ID\n${ascii85(jpeg, lines)}\nEI`,
  ASCIIHex: (jpeg) => `BI /W 1 /H 1 /BPC 8 /CS /G /Filter [/ASCIIHexDecode /DCTDecode] ID ${hex(jpeg)} EI`,
  'the JPEG bytes as they are': (jpeg) => Buffer.concat([Buffer.from('BI /W 1 /H 1 /BPC 8 /CS /G /F /DCT ID ', 'latin1'), jpeg, Buffer.from('\nEI', 'latin1')]),
};

const asBuffer = (x) => (typeof x === 'string' ? Buffer.from(x, 'latin1') : x);
// Text that looks like an inline image comes first, in a string.
const content = (image) => Buffer.concat([
  Buffer.from('BT /F1 12 Tf 72 700 Td (not an image: BI /F /DCT ID \\) EI) Tj ET\nq 10 0 0 10 72 600 cm\n', 'latin1'),
  asBuffer(image), Buffer.from('\nQ\n', 'latin1'),
]);

function inlinePdf(image, { flate = true, form = false } = {}) {
  const ps = pages(['Photo page']).map(([n, b]) => {
    if (n === 3 && form) return [n, b.replace('/Resources <<', '/Resources << /XObject << /Fm1 50 0 R >>')];
    if (n === 4) return [n, form ? stream('', 'q /Fm1 Do Q') : stream('', content(image), { flate })];
    return [n, b];
  });
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      ...(form ? [[50, stream('/Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >>', content(image), { flate })]] : []),
    ],
    trailer: '/Root 1 0 R',
  }]);
}

// The decoded content streams of the file.
function contents(bytes) {
  const doc = new PDFDocument(bytes);
  const out = [];
  for (const n of doc.xref.keys()) {
    const o = doc.getObject(n, 0);
    if (o instanceof PDFStream && (o.dict.nameOf('Subtype') === 'Form' || !o.dict.has('Subtype'))) out.push(Buffer.from(doc.decodeStream(o)));
  }
  return out;
}

async function inlinePixel(bytes) {
  const doc = await openPdf(bytes);
  try {
    const page = await doc.getPage(1);
    const ops = await page.getOperatorList();
    const i = ops.fnArray.indexOf(pdfjs.OPS.paintInlineImageXObject);
    assert.ok(i >= 0, 'the page paints the inline image');
    const img = ops.argsArray[i][0];
    return { width: img.width, first: img.data?.[0] };
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

describe('JPEG pictures inline in the page content', () => {
  for (const [name, inline] of Object.entries(INLINE)) {
    test(`${name}: the camera data is reported`, () => {
      const w = readMetadata(inlinePdf(inline(leaky))).warnings.find((x) => x.type === 'image-camera-data');
      assert.ok(w, 'image-camera-data warning');
      assert.equal(w.count, 1);
      for (const k of ['EXIF', 'XMP', 'comment']) assert.match(w.message, new RegExp(k));
    });

    test(`${name}: a plain save and remove-all leave it out and keep the picture inline`, async () => {
      for (const changes of [{ info: { Author: 'Grace Newauthor' } }, { removeAll: true }]) {
        const out = writeMetadata(inlinePdf(inline(leaky)), changes);
        for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], `${v} gone`);
        const [c] = contents(out);
        assert.deepEqual(c, content(inline(clean, false)), 'the same content, with the JPEG without its metadata');
        assert.equal(readMetadata(out).warnings.some((x) => x.type === 'image-camera-data'), false);
        const px = await inlinePixel(out);
        assert.equal(px.width, 1);
        assert.ok(Math.abs(px.first - 128) <= 2, `grey, got ${px.first}`);
      }
    });
  }

  test('in a form XObject too', () => {
    const pdf = inlinePdf(INLINE['ASCII85 (ReportLab)'](leaky), { form: true });
    assert.equal(readMetadata(pdf).warnings.find((x) => x.type === 'image-camera-data')?.count, 1);
    const out = writeMetadata(pdf, { removeAll: true });
    for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], `${v} gone`);
    assert.ok(contents(out).some((c) => c.equals(content(INLINE['ASCII85 (ReportLab)'](clean, false)))));
  });

  test('a content stream without such a picture is copied as it is', () => {
    for (const image of [INLINE['ASCII85 (ReportLab)'](clean), 'BI /W 1 /H 1 /BPC 8 /CS /G ID \x80 EI']) {
      const data = deflateSync(content(image));
      const pdf = inlinePdf(image);
      assert.equal(readMetadata(pdf).warnings.some((x) => x.type === 'image-camera-data'), false);
      const out = writeMetadata(pdf, { removeAll: true });
      assert.ok(Buffer.from(out).includes(data), 'the compressed content is copied byte for byte');
    }
  });

  test('keepNestedXmp keeps the inline picture as it was', () => {
    const image = INLINE['ASCII85 (ReportLab)'](leaky);
    const out = writeMetadata(inlinePdf(image), { keepNestedXmp: true });
    assert.ok(Buffer.from(out).includes(deflateSync(content(image))));
  });
});

// ReportLab breaks the ASCII85 into lines of 60 after adding ~>, so when the
// encoded data is 59 characters past a multiple of 60 the file holds ~ and
// > on two lines. Readers allow white space between them.
describe('an ASCII85 end marker split over two lines', () => {
  // A comment of `pad` bytes changes the JPEG's size one byte at a time.
  const leakyPad = (pad) => Buffer.concat([SOI, JFIF, seg(0xfe, 'x'.repeat(pad)),
    seg(0xe1, 'Exif\0\0MM\0*\0\0\0\x08\0\0\0\0\0\0Jane Exif Camera'),
    seg(0xfe, 'Shot by Jane Comment'), BODY]);
  const encodedLength = (jpeg) => ascii85(jpeg, false).length - 2;
  const pads = [];
  for (let pad = 0; pad < 400; pad++) pads.push(pad);
  const split = pads.find((pad) => encodedLength(leakyPad(pad)) % 60 === 59);
  const image = (jpeg, gap = '\n') => `BI /W 1 /H 1 /BPC 8 /CS /DeviceGray /F [/A85 /DCT] ID\n${ascii85(jpeg).replace('~\n>', `~${gap}>`)}\nEI`;
  const DRAW = '\nQ\n0 0 1 rg 0 0 50 50 re f\n1 0 0 RG 5 w 10 10 m 100 100 l S\nq 10 0 0 10 72 400 cm\n';
  const twoImages = (first, second, gap) => Buffer.from(
    `q 10 0 0 10 72 600 cm\n${image(first, gap)}${DRAW}${image(second)}\nQ\nBT /F1 12 Tf 72 300 Td (after) Tj ET\n`, 'latin1');
  const pdfOf = (data) => makePdf([{
    objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['Photo page']).map(([n, b]) => (n === 4 ? [n, stream('', data, { flate: true })] : [n, b]))],
    trailer: '/Root 1 0 R',
  }]);

  // pdf.js's operators for page 1, with the inline images' data and the
  // document's font names left out.
  async function operators(bytes) {
    const doc = await openPdf(bytes);
    try {
      const ops = await (await doc.getPage(1)).getOperatorList();
      return ops.fnArray.map((fn, i) => (fn === pdfjs.OPS.paintInlineImageXObject
        ? ['inline image', ops.argsArray[i][0].width, ops.argsArray[i][0].height]
        : [fn, JSON.stringify(ops.argsArray[i]).replace(/g_d\d+_/g, 'g_d_')]));
    } finally {
      await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
    }
  }

  test('one of the sizes tried puts ~ and > on two lines', () => {
    assert.ok(split != null);
    assert.ok(ascii85(leakyPad(split)).includes('~\n>'));
  });

  for (const gap of ['\n', ' \r\n']) {
    test(`${JSON.stringify(`~${gap}>`)} before a second picture: both are cleaned and every operator stays`, async () => {
      const pdf = pdfOf(twoImages(leakyPad(split), leakyPad(0), gap));
      assert.equal(readMetadata(pdf).warnings.find((x) => x.type === 'image-camera-data')?.count, 2);
      const out = writeMetadata(pdf, { removeAll: true });
      for (const v of ['Jane Exif Camera', 'Jane Comment']) assert.deepEqual(findValue(out, v), [], `${v} gone`);
      const [c] = contents(out);
      const cleaned = () => clean;
      assert.deepEqual(c.toString('latin1'),
        `q 10 0 0 10 72 600 cm\nBI /W 1 /H 1 /BPC 8 /CS /DeviceGray /F [/A85 /DCT] ID\n${ascii85(cleaned(), false)}\nEI${DRAW}BI /W 1 /H 1 /BPC 8 /CS /DeviceGray /F [/A85 /DCT] ID\n${ascii85(cleaned(), false)}\nEI\nQ\nBT /F1 12 Tf 72 300 Td (after) Tj ET\n`);
      const before = await operators(pdf);
      assert.equal(before.filter((x) => x[0] === 'inline image').length, 2);
      assert.deepEqual(await operators(out), before);
    });
  }

  test('a single picture with the split marker is reported and cleaned', () => {
    const pdf = inlinePdf(image(leakyPad(split)));
    assert.equal(readMetadata(pdf).warnings.find((x) => x.type === 'image-camera-data')?.count, 1);
    const out = writeMetadata(pdf, { removeAll: true });
    for (const v of ['Jane Exif Camera', 'Jane Comment']) assert.deepEqual(findValue(out, v), [], `${v} gone`);
    assert.deepEqual(contents(out)[0], content(INLINE['ASCII85 (ReportLab)'](clean, false)));
  });

  test('sizes around the split, one picture and two', async () => {
    const near = pads.filter((pad) => [56, 57, 58, 59, 0, 1, 2].includes(encodedLength(leakyPad(pad)) % 60)).slice(0, 12);
    assert.ok(near.length >= 7);
    for (const pad of near) {
      const one = writeMetadata(inlinePdf(image(leakyPad(pad))), { removeAll: true });
      assert.deepEqual(findValue(one, 'Jane Exif Camera'), [], `pad ${pad}`);
      assert.deepEqual(contents(one)[0], content(INLINE['ASCII85 (ReportLab)'](clean, false)), `pad ${pad}`);
      const pdf = pdfOf(twoImages(leakyPad(pad), leakyPad(pad)));
      const two = writeMetadata(pdf, { removeAll: true });
      assert.deepEqual(findValue(two, 'Jane Exif Camera'), [], `pad ${pad}`);
      assert.deepEqual(await operators(two), await operators(pdf), `pad ${pad}`);
    }
  });

  test('a ~ without > after it stops the walk, and the content is copied as it is', () => {
    const data = Buffer.from(`q 10 0 0 10 72 600 cm\n${image(leakyPad(split), '\nx')}${DRAW}${image(leakyPad(0))}\nQ\n`, 'latin1');
    const pdf = pdfOf(data);
    assert.equal(readMetadata(pdf).warnings.some((x) => x.type === 'image-camera-data'), false);
    const out = writeMetadata(pdf, { removeAll: true });
    assert.ok(Buffer.from(out).includes(deflateSync(data)), 'the compressed content is copied byte for byte');
  });
});

// The JPEG bytes as they are after ID and a line end. One white-space
// character follows ID, so a reader takes the data from the byte after it;
// after \r\n that is the \n, and pdf.js's DCT decoder skips to the JPEG's
// start (FF D8). For /DCT data alone, \r\n before FF D8 counts as the
// separator.
describe('the JPEG bytes as they are after ID and a line end', () => {
  const dct = (sep, jpeg) => Buffer.concat([Buffer.from(`BI /W 1 /H 1 /BPC 8 /CS /G /F /DCT ID${sep}`, 'latin1'), jpeg, Buffer.from('\nEI', 'latin1')]);
  const a85 = (sep, jpeg) => `BI /W 1 /H 1 /BPC 8 /CS /G /F [/A85 /DCT] ID${sep}${ascii85(jpeg, false)}\nEI`;
  const DRAW = Buffer.from('\nQ\n0 0 1 rg 0 0 50 50 re f\nq 10 0 0 10 72 400 cm\n', 'latin1');
  // The picture, a square, then the same picture under /A85. ASCII85 data
  // may start with white space; the new copy writes it without, so after
  // ID\r\n only the \r is left there.
  const both = (sep, jpeg, sepA85 = sep) => Buffer.concat([dct(sep, jpeg), DRAW, Buffer.from(a85(sepA85, jpeg), 'latin1')]);

  async function operators(bytes) {
    const doc = await openPdf(bytes);
    try {
      const ops = await (await doc.getPage(1)).getOperatorList();
      return ops.fnArray.map((fn, i) => (fn === pdfjs.OPS.paintInlineImageXObject
        ? ['inline image', ops.argsArray[i][0].width, ops.argsArray[i][0].height]
        : [fn, JSON.stringify(ops.argsArray[i]).replace(/g_d\d+_/g, 'g_d_')]));
    } finally {
      await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
    }
  }

  for (const sep of ['\r\n', ' ', '\n', '\r']) {
    test(`ID${JSON.stringify(sep)}: both pictures are reported and cleaned, and every operator stays`, async () => {
      const pdf = inlinePdf(both(sep, leaky));
      assert.equal(readMetadata(pdf).warnings.find((x) => x.type === 'image-camera-data')?.count, 2);
      const out = writeMetadata(pdf, { removeAll: true });
      for (const v of LEAKS) assert.deepEqual(findValue(out, v), [], `${v} gone`);
      assert.deepEqual(contents(out)[0], content(both(sep, clean, sep[0])), 'the separator stays, the JPEG loses its metadata');
      const before = await operators(pdf);
      assert.equal(before.filter((x) => x[0] === 'inline image').length, 2);
      assert.deepEqual(await operators(out), before);
    });
  }

  test('a line end before something other than FF D8 stops the walk, and the content is copied as it is', () => {
    const image = Buffer.concat([dct('\r\n', Buffer.from('\n', 'latin1')), DRAW, Buffer.from(a85('\n', leaky), 'latin1')]);
    const pdf = inlinePdf(image);
    assert.equal(readMetadata(pdf).warnings.some((x) => x.type === 'image-camera-data'), false);
    const out = writeMetadata(pdf, { removeAll: true });
    assert.ok(Buffer.from(out).includes(deflateSync(content(image))), 'the compressed content is copied byte for byte');
  });

  test('cleanInline puts the cleaned JPEG after the \\r\\n', () => {
    const doc = new PDFDocument(inlinePdf(dct('\r\n', clean)));
    const r = cleanInline(doc, new Uint8Array(dct('\r\n', leaky)));
    assert.equal(r.found.length, 1);
    assert.deepEqual(Buffer.from(r.out), dct('\r\n', clean));
  });
});
