// Inline images before a JPEG one in the same content stream, as when
// pypdf's merge_page puts a ReportLab overlay (an inline JPEG, EXIF and
// all) after the small inline images Ghostscript writes. An unfiltered
// image has no end marker: its length is worked out from /W, /H, /BPC and
// the colour space, and the walk goes on when that length is followed by
// EI and nothing in the data could be taken for that EI. Where the walk
// still has to stop (/CCF, a named colour space, a length that doesn't
// fit), a note says that the inline images after it were not checked.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFStream } from '../src/objects.js';
import { hiddenNotes } from '../src/ui-formats.js';
import { makePdf, pages, stream, findValue, openPdf, pdfjs } from './helpers.js';

const seg = (marker, body) => {
  const b = Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};
const SOI = Buffer.from([0xff, 0xd8]);
const JFIF = seg(0xe0, 'JFIF\0\x01\x01\0\0\x01\0\x01\0\0');
const BODY = Buffer.concat([
  seg(0xdb, `\0${'\x01'.repeat(64)}`), seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0'),
  seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`), seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`),
  seg(0xda, '\x01\x01\x00\x00\x3f\x00'), Buffer.from([0x3f, 0xff, 0xd9]),
]);
const leaky = Buffer.concat([SOI, JFIF, seg(0xe1, 'Exif\0\0MM\0*\0\0\0\x08\0\0\0\0\0\0Jane Exif Camera\xff\xd9 EI'), BODY]);
const clean = Buffer.concat([SOI, JFIF, BODY]);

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

const T = (s) => Buffer.from(s, 'latin1');
const JPEG = (j, lines = true) => T(`BI /W 1 /H 1 /BPC 8 /CS /DeviceGray /F [/A85 /DCT] ID\n${ascii85(j, lines)}\nEI`);
const wrap = (b) => Buffer.concat([T('q 10 0 0 10 72 600 cm\n'), b, T('\nQ\n')]);
const content = (first, j = leaky, lines = true) => Buffer.concat([wrap(T(first)), T('0 0 1 rg 0 0 5 5 re f\n'), wrap(JPEG(j, lines))]);

function pdfOf(data) {
  const ps = pages(['P']).map(([n, b]) => (n === 4 ? [n, stream('', data, { flate: true })] : [n, b]));
  return makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...ps], trailer: '/Root 1 0 R' }]);
}

function contents(bytes) {
  const doc = new PDFDocument(bytes);
  const out = [];
  for (const n of doc.xref.keys()) {
    const o = doc.getObject(n, 0);
    if (o instanceof PDFStream && !o.dict.has('Subtype') && !o.dict.has('Type')) out.push(Buffer.from(doc.decodeStream(o)));
  }
  return out;
}

async function operators(bytes) {
  const doc = await openPdf(bytes);
  try {
    const ops = await (await doc.getPage(1)).getOperatorList();
    return ops.fnArray.map((fn, i) => (fn === pdfjs.OPS.paintInlineImageXObject || fn === pdfjs.OPS.paintImageMaskXObject
      ? ['image', fn]
      : [fn, JSON.stringify(ops.argsArray[i])]));
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

const NOTE = 'inline-images-unchecked';

describe('an inline JPEG after other inline images', () => {
  // Images whose length the walk can work out: ceil(W * BPC * colours / 8) * H.
  const MEASURED = {
    'an unfiltered /G image (Ghostscript)': 'BI /W 2 /H 1 /BPC 8 /CS /G ID \x41\x42 EI',
    'long keys and /DeviceRGB': 'BI /Width 2 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB ID \x10\x20\x30\x40\x50\x60\nEI',
    '/CMYK, two rows': 'BI /W 1 /H 2 /BPC 8 /CS /CMYK ID \x00\x00\x00\x01\x00\x00\x00\x02 EI',
    'indexed, 4 bits, rows padded to a byte': 'BI /W 3 /H 2 /BPC 4 /CS [/I /RGB 1 <000000ffffff>] ID \x01\x00\x10\x00 EI',
    'an image mask': 'BI /IM true /W 8 /H 1 /D [1 0] ID \x0f EI',
    'data with E and I in it': 'BI /W 4 /H 1 /BPC 8 /CS /G ID xEIx EI',
  };
  for (const [name, first] of Object.entries(MEASURED)) {
    test(`${name}: the JPEG after it is reported and cleaned`, async () => {
      const pdf = pdfOf(content(first));
      const { warnings } = readMetadata(pdf);
      assert.equal(warnings.find((x) => x.type === 'image-camera-data')?.count, 1);
      assert.equal(warnings.some((x) => x.type === NOTE), false);
      const out = writeMetadata(pdf, { removeAll: true });
      assert.deepEqual(findValue(out, 'Jane Exif Camera'), []);
      assert.deepEqual(contents(out), [content(first, clean, false)]);
      assert.equal(readMetadata(out).warnings.some((x) => x.type === 'image-camera-data' || x.type === NOTE), false);
      assert.deepEqual(await operators(out), await operators(pdf));
    });
  }

  // The walk stops at these, as before, and says so.
  const UNREAD = {
    '/CCF (Ghostscript)': 'BI /IM true /W 8 /H 1 /F /CCF /DP << /K -1 /Columns 8 >> ID \x00\x10\x01 EI',
    'a colour space named in the resources': 'BI /W 2 /H 1 /BPC 8 /CS /CS0 ID \x41\x42 EI',
    'a size that does not fit the data': 'BI /W 3 /H 1 /BPC 8 /CS /G ID \x41\x42 EI',
    'whitespace and EI inside the data': 'BI /W 4 /H 1 /BPC 8 /CS /G ID \nEI  EI',
    'EI and a space inside the data, as pdf.js looks for the end': 'BI /W 4 /H 1 /BPC 8 /CS /G ID xxEI EI',
    'no white space before EI': 'BI /W 2 /H 1 /BPC 8 /CS /G ID ABEI',
  };
  for (const [name, first] of Object.entries(UNREAD)) {
    test(`${name}: a note says the images after it were not checked, and the content is copied as it is`, () => {
      const data = content(first);
      const pdf = pdfOf(data);
      const { warnings } = readMetadata(pdf);
      assert.equal(warnings.some((x) => x.type === 'image-camera-data'), false);
      const note = warnings.find((x) => x.type === NOTE);
      assert.ok(note, 'note');
      assert.equal(note.count, 1);
      assert.match(note.message, /inline images after the first unreadable one were not checked/);
      assert.match(hiddenNotes(warnings, 'pdf').find((n) => n.type === NOTE).text, /were not checked/);
      const out = writeMetadata(pdf, { removeAll: true });
      assert.ok(Buffer.from(out).includes(deflateSync(data)), 'the compressed content is copied byte for byte');
    });
  }

  test('no note when nothing follows the image the walk stops at', () => {
    const pdf = pdfOf(wrap(T(UNREAD['/CCF (Ghostscript)'])));
    assert.equal(readMetadata(pdf).warnings.some((x) => x.type === NOTE), false);
  });

  test('a JPEG before the stop is still cleaned, and the note counts the stream', () => {
    const data = Buffer.concat([wrap(JPEG(leaky)), content(UNREAD['/CCF (Ghostscript)'])]);
    const pdf = pdfOf(data);
    const { warnings } = readMetadata(pdf);
    assert.equal(warnings.find((x) => x.type === 'image-camera-data')?.count, 1);
    assert.equal(warnings.find((x) => x.type === NOTE)?.count, 1);
    const out = writeMetadata(pdf, { removeAll: true });
    assert.deepEqual(contents(out), [Buffer.concat([wrap(JPEG(clean, false)), content(UNREAD['/CCF (Ghostscript)'])])]);
  });
});
