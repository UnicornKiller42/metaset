// src/verify.js: an old value left only in the page text, an embedded font
// or the colour profile's name is reported as such, not as left in the
// metadata; ui-formats.js turns that into the line the list shows. In an
// Office file the same goes for the document's body parts and font parts.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { checkGone } from '../src/verify.js';
import { writeMetadata } from '../src/pdf.js';
import { whereStill } from '../src/ui-formats.js';
import { makePdf, pages, stream } from './helpers.js';
import { writeZip, readZip, deflateRaw, crc32 } from '../src/zip.js';
import { writeOfficeMetadata } from '../src/office.js';

const NAME = 'Alice Oldauthor';

// A one-page PDF with an embedded TrueType font and an ICC output intent;
// the name goes where `put` says.
function pdfWith(put, { flate = true } = {}) {
  const [pagesObj, page, contents] = pages([put.text ? NAME : 'Hello'], { flate });
  const pageDict = page[1].replace(/\/Font << \/F1 \d+ 0 R >>/, '/Font << /F1 20 0 R >> /ColorSpace << /CS0 [/ICCBased 24 0 R] >> /XObject << /X0 25 0 R >>');
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /OutputIntents [<< /Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile 23 0 R >>] >>'],
      pagesObj, [page[0], pageDict], contents,
      [20, '<< /Type /Font /Subtype /TrueType /BaseFont /Demo /FontDescriptor 21 0 R >>'],
      [21, '<< /Type /FontDescriptor /FontName /Demo /Flags 32 /FontFile2 22 0 R >>'],
      [22, stream('/Length1 40', `\0\x01\0\0 name Copyright ${put.font ? NAME : 'Demo Foundry'} glyf`, { flate })],
      [23, stream('/N 3', `\0\0\x02\x0c desc sRGB ${put.icc ? NAME : 'IEC61966-2.1'}`, { flate })],
      [24, stream('/N 3', `\0\0\x02\x0c desc ${put.cs ? NAME : 'Display'}`, { flate })],
      [25, stream('/Type /XObject /Subtype /Form /BBox [0 0 10 10]', `% drawn by ${put.other ? NAME : 'nobody'}`, { flate })],
      [10, `<< /Author (${NAME}) /Title (${put.title ? NAME : 'Report'}) >>`],
    ],
    trailer: '/Root 1 0 R /Info 10 0 R',
  }]);
}

const saved = (put, opts) => writeMetadata(pdfWith(put, opts), { info: { Author: 'Someone Else' } });
const check = (bytes) => checkGone(bytes, [NAME])[0];

describe('where an old value is still found', () => {
  for (const flate of [true, false]) {
    test(`only in the page text (${flate ? 'compressed' : 'plain'} stream)`, () => {
      const r = check(saved({ text: true }, { flate }));
      assert.notDeepEqual(r.found, []);
      assert.deepEqual(r.where, ['page']);
      assert.equal(whereStill([r]), 'also printed in the page text');
    });

    test(`only in an embedded font (${flate ? 'compressed' : 'plain'} stream)`, () => {
      const r = check(saved({ font: true }, { flate }));
      assert.notDeepEqual(r.found, []);
      assert.deepEqual(r.where, ['font']);
      assert.equal(whereStill([r]), 'also in an embedded font');
    });
  }

  test('only in the colour profile, as an output intent or an ICCBased colour space', () => {
    for (const put of [{ icc: true }, { cs: true }]) {
      const r = check(saved(put));
      assert.deepEqual(r.where, ['icc']);
      assert.equal(whereStill([r]), 'also the name of the colour profile');
    }
  });

  test('page text and a font together', () => {
    const r = check(saved({ text: true, font: true }));
    assert.deepEqual(r.where, ['page', 'font']);
    assert.equal(whereStill([r]), 'also printed in the page text and in an embedded font');
  });

  test('page text and a kept dictionary: still in the file', () => {
    const r = check(saved({ text: true, title: true }));
    assert.notDeepEqual(r.found, []);
    assert.equal(r.where, undefined);
    assert.equal(whereStill([r]), 'still in the file');
  });

  test('another stream (here a form XObject) counts as anywhere else', () => {
    const r = check(saved({ font: true, other: true }));
    assert.equal(r.where, undefined);
    assert.equal(whereStill([r]), 'still in the file');
  });

  test('a value that is gone has no place', () => {
    assert.deepEqual(check(saved({})), { value: NAME, found: [] });
  });

  test('one term found elsewhere makes the whole item generic', () => {
    assert.equal(whereStill([{ found: ['x'], where: ['page'] }, { found: ['y'] }]), 'still in the file');
    assert.equal(whereStill([{ found: ['x'], where: ['icc'] }, { found: ['y'], where: ['page'] }]), 'also printed in the page text and the name of the colour profile');
  });

  test('the verify list uses whereStill for found values', () => {
    const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
    assert.match(app, /whereStill\(/);
    assert.doesNotMatch(app, /, still in the file`/);
  });
});

// An Office file (zip) with the given parts; docProps/core.xml names someone else.
const office = (parts, method = 8) => writeZip([
  ['[Content_Types].xml', '<Types/>'],
  ['docProps/core.xml', '<cp:coreProperties><dc:creator>Someone Else</dc:creator></cp:coreProperties>'],
  ...parts,
].map(([name, data]) => ({ name, data, method, time: 0x6000, date: 0x5a21 })));
const body = (tag) => `<${tag}>Written by ${NAME}</${tag}>`;

describe('where an old value is still found in an Office file', () => {
  for (const method of [8, 0]) {
    test(`a docx with the name only in word/document.xml (${method ? 'deflated' : 'stored'})`, () => {
      const r = check(office([['word/document.xml', body('w:t')], ['word/styles.xml', '<w:styles/>']], method));
      assert.notDeepEqual(r.found, []);
      assert.deepEqual(r.where, ['text']);
      assert.equal(whereStill([r]), 'also in the document text');
    });

    test(`a docx with the name in word/document.xml and word/comments.xml (${method ? 'deflated' : 'stored'})`, () => {
      const r = check(office([['word/document.xml', body('w:t')], ['word/comments.xml', `<w:comment w:author="${NAME}"/>`]], method));
      assert.notDeepEqual(r.found, []);
      assert.equal(r.where, undefined);
      assert.equal(whereStill([r]), 'still in the file');
    });
  }

  test('headers, footers, footnotes and endnotes count as document text', () => {
    for (const part of ['word/header1.xml', 'word/footer2.xml', 'word/footnotes.xml', 'word/endnotes.xml']) {
      assert.deepEqual(check(office([[part, body('w:t')]])).where, ['text'], part);
    }
  });

  test('an xlsx with the name only in a shared string and an inline string', () => {
    const r = check(office([['xl/sharedStrings.xml', `<sst><si>${body('t')}</si></sst>`], ['xl/worksheets/sheet1.xml', `<c t="inlineStr"><is>${body('t')}</is></c>`]]));
    assert.deepEqual(r.where, ['text']);
    assert.equal(whereStill([r]), 'also in the document text');
  });

  test('a pptx with the name only on a slide and in its notes', () => {
    const r = check(office([['ppt/slides/slide1.xml', body('a:t')], ['ppt/notesSlides/notesSlide1.xml', body('a:t')]]));
    assert.deepEqual(r.where, ['text']);
    assert.equal(whereStill([r]), 'also in the document text');
  });

  test('an embedded font part counts as a font', () => {
    const r = check(office([['word/document.xml', body('w:t')], ['word/fonts/font1.odttf', `\0\x01 name ${NAME}`]]));
    assert.deepEqual(r.where, ['text', 'font']);
    assert.equal(whereStill([r]), 'also in the document text and in an embedded font');
  });

  test('people, docProps and customXml are not document text', () => {
    for (const part of ['word/people.xml', 'docProps/app.xml', 'customXml/item1.xml', 'xl/comments1.xml', 'ppt/commentAuthors.xml']) {
      const r = check(office([['word/document.xml', body('w:t')], [part, body('x')]]));
      assert.equal(r.where, undefined, part);
      assert.equal(whereStill([r]), 'still in the file');
    }
  });
});

// A docx whose word/document.xml is kept as it is (only docProps/core.xml is
// rewritten) and holds `raw` as deflated data with the size and CRC of `doc`:
// the writer copies those bytes, so verify must still see what they hold.
function savedWithRawBody(raw, doc) {
  const CT = '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>';
  const RELS = '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>';
  const CORE = `<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${NAME}</dc:creator></cp:coreProperties>`;
  const z = writeZip([['[Content_Types].xml', CT], ['_rels/.rels', RELS], ['docProps/core.xml', CORE], ['word/document.xml', raw]].map(([name, data]) => ({ name, data, method: 0 })));
  const v = new DataView(z.buffer);
  const fix = (o, m, c, u) => { v.setUint16(o + m, 8, true); v.setUint32(o + c, crc32(doc), true); v.setUint32(o + u, doc.length, true); };
  fix(readZip(z).entries.find((x) => x.name === 'word/document.xml').localOffset, 8, 14, 22);
  for (let p = v.getUint32(z.length - 6, true); v.getUint32(p, true) === 0x02014b50;) {
    const nl = v.getUint16(p + 28, true);
    if (new TextDecoder().decode(z.subarray(p + 46, p + 46 + nl)) === 'word/document.xml') fix(p, 10, 16, 24);
    p += 46 + nl + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  const out = writeOfficeMetadata(z, { core: { creator: 'Someone Else' } });
  assert.ok(Buffer.from(out).includes(NAME));
  return out;
}

describe('raw bytes of a kept body part that its text does not hold', () => {
  test('bytes after the end of its deflate stream are still in the file', () => {
    const doc = new TextEncoder().encode('<w:document><w:t>Hello</w:t></w:document>');
    const r = check(savedWithRawBody(new Uint8Array([...deflateRaw(doc), ...new TextEncoder().encode(` ${NAME} `)]), doc));
    assert.notDeepEqual(r.found, []);
    assert.equal(r.where, undefined);
  });

  test('a body part that cannot be unpacked is still searched', () => {
    const raw = new TextEncoder().encode(`\x07damaged ${NAME}`); // a bad block type
    const r = check(savedWithRawBody(raw, raw));
    assert.notDeepEqual(r.found, []);
    assert.equal(r.where, undefined);
  });
});
