// Values read from a user's file (or typed in) are written back escaped: the
// copy opens again and every value reads back as it was. A bare carriage
// return is written as &#13; in XML, as an XML reader turns a literal one
// into a line feed (and the PDF's XMP would then disagree with its Info).

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata, packageTexts, parseXml } from '../src/office.js';
import { openPdf } from './helpers.js';

const HOSTILE = [
  '<img src=x onerror=alert(1)>', ']]>', '&amp;', 'a)b(c\\d\\', 'line\rfeed', 'p q',
  'Ünïcødé 名前 😀', 'Long ' + 'x'.repeat(5000),
];
const pdf = readFileSync(new URL('../examples/jane-doe-cv.pdf', import.meta.url));
const docx = readFileSync(new URL('../examples/jane-doe-cover-letter.docx', import.meta.url));

test('PDF: hostile values round-trip through Info and XMP, new and kept', async () => {
  for (const v of HOSTILE) {
    const out = writeMetadata(pdf, { info: { Title: v, Author: v, MadeUpProp: v } });
    const m = readMetadata(out);
    assert.equal(m.info.Title, v);
    assert.equal(m.info.MadeUpProp, v);
    assert.equal(m.xmpFields['dc:title'], v);
    assert.deepEqual(m.xmpFields['dc:creator'], [v]);
    assert.equal(m.xmpFields['pdfx:MadeUpProp'], v);
    const kept = readMetadata(writeMetadata(out, { info: { Subject: 'Made up' } }));
    assert.equal(kept.info.Title, v);
    assert.equal(kept.xmpFields['dc:title'], v);
    await openPdf(out);
  }
  const xmp = Buffer.from(writeMetadata(pdf, { info: { Title: 'line\rfeed' } })).toString('latin1');
  assert.match(xmp, /line&#13;feed/);
});

test('Office: hostile values round-trip through docProps, new and kept', () => {
  for (const v of HOSTILE) {
    const out = writeOfficeMetadata(docx, { core: { title: v, description: v }, app: { Company: v }, custom: { 'Made up': v } });
    const m = readOfficeMetadata(out);
    assert.equal(m.core.title, v);
    assert.equal(m.core.description, v);
    assert.equal(m.app.Company, v);
    assert.equal(m.custom['Made up'], v);
    const kept = readOfficeMetadata(writeOfficeMetadata(out, { core: { subject: 'Made up' } }));
    assert.equal(kept.core.title, v);
    assert.equal(kept.custom['Made up'], v);
  }
  const core = packageTexts(writeOfficeMetadata(docx, { core: { title: 'line\rfeed' } }))
    .find((p) => p.name === 'docProps/core.xml').text;
  assert.match(core, /line&#13;feed/);
});

test('Office: a literal CRLF or CR in XML text reads as a line feed, as Office reads it', () => {
  const doc = parseXml('<a>one\r\ntwo\rthree&#13;four</a>');
  assert.equal(doc.children[0], 'one\ntwo\nthree\rfour');
});
