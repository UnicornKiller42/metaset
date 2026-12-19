// Fixes from a second review of the older-values list (PDF) and of Word's
// copy of the title in app.xml (docx).

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { checkGone } from '../src/verify.js';
import { openFile } from '../src/ui-formats.js';
import * as m from '../src/ui-model.js';
import { makePdf, pages, stream } from './helpers.js';

const xmp = (body) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/">${body}</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;
const meta = (body) => stream('/Type /Metadata /Subtype /XML', xmp(body));
const CATALOG = [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'];
const older = (bytes) => readMetadata(bytes).older.map((o) => [o.key, o.raw, o.revision]);

describe('older PDF values, second review', () => {
  test('an older date in another time zone is listed even when it names the same moment', () => {
    // Written in Berlin (+01:00), saved again later in UTC: the zone says where
    // the author was, so the old one is not the same value.
    const bytes = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, "<< /CreationDate (D:20190102040405+01'00') >>"], [12, meta('<xmp:CreateDate>2019-01-02T04:04:05+01:00</xmp:CreateDate>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /CreationDate (D:20190102030405Z) >>'], [12, meta('<xmp:CreateDate>2019-01-02T03:04:05Z</xmp:CreateDate>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(older(bytes), [['CreationDate', "D:20190102040405+01'00'", 1]]);
  });

  test('guard: -00:00 is UTC too', () => {
    const bytes = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, "<< /CreationDate (D:20190102030405-00'00') >>"], [12, meta('')]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /CreationDate (D:20190102030405Z) /Title (New) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(older(bytes), []);
  });

  test('an older Info title is listed when the current XMP still holds it', () => {
    // Only Info changed; the XMP packet, still the first revision's, keeps the
    // old title. The old Info dictionary is an older value all the same.
    const bytes = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, '<< /Title (Secret Old) >>'], [12, meta('<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Secret Old</rdf:li></rdf:Alt></dc:title>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /Title (New) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(older(bytes), [['Title', 'Secret Old', 1]]);
  });
});

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

// pairs: [[name, count]] for HeadingPairs; parts: the TitlesOfParts entries.
const app = (pairs, parts) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + '<Application>Microsoft Office Word</Application>'
  + `<HeadingPairs><vt:vector size="${pairs.length * 2}" baseType="variant">${pairs.map(([name, n]) => `<vt:variant><vt:lpstr>${name}</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>`).join('')}</vt:vector></HeadingPairs>`
  + `<TitlesOfParts><vt:vector size="${parts.length}" baseType="lpstr">${parts.map((p) => `<vt:lpstr>${p}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts>`
  + '<AppVersion>16.0000</AppVersion></Properties>';
const core = (title) => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">`
  + `${title ? `<dc:title>${title}</dc:title>` : ''}<dc:creator>Erika Muster</dc:creator></cp:coreProperties>`;
const docx = (appXml, coreXml) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
    + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>`
    + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ['docProps/core.xml', coreXml],
  ['docProps/app.xml', appXml],
]);
const titles = (bytes) => text(bytes, 'docProps/app.xml').match(/<TitlesOfParts>(.*?)<\/TitlesOfParts>/)[1];
const vector = (...parts) => `<vt:vector size="${parts.length}" baseType="lpstr">${parts.map((p) => (p ? `<vt:lpstr>${p}</vt:lpstr>` : '<vt:lpstr/>')).join('')}</vt:vector>`;

describe("Word's Title pair is found by its name", () => {
  test('a Title pair after a pair of headings: its entry is the copy, the heading stays', () => {
    const bytes = docx(app([['Headings', 1], ['Title', 1]], ['Intro', 'Old Title']), core('Current'));
    assert.deepEqual(readOfficeMetadata(bytes).titleCopies, ['Old Title']);
    assert.equal(titles(writeOfficeMetadata(bytes, {}, { removeAll: true })), vector('Intro', ''));
  });

  test('a first pair of two headings and no Title pair: no copy, nothing emptied', () => {
    const bytes = docx(app([['Headings', 2]], ['Introduction', 'Methods']), core('Report'));
    assert.deepEqual(readOfficeMetadata(bytes).titleCopies, []);
    assert.equal(titles(writeOfficeMetadata(bytes, {}, { removeAll: true })), vector('Introduction', 'Methods'));
    assert.equal(titles(writeOfficeMetadata(bytes, { core: { creator: 'Jane Doe' } })), vector('Introduction', 'Methods'));
  });

  test('guard: a first pair with one entry and a name in no known language still counts', () => {
    const bytes = docx(app([['Rubrik', 1]], ['Old Title']), core('Current'));
    assert.deepEqual(readOfficeMetadata(bytes).titleCopies, ['Old Title']);
  });
});

describe("Every docx save sets Word's copy of the title, as Word does", () => {
  const STALE = 'Stale Old';

  test('an author-only change gives a stale copy the current title, and the read-back finds nothing left', async () => {
    const bytes = docx(app([['Title', 1]], [STALE]), core('Current'));
    const doc = await openFile('a.docx', bytes);
    const out = writeOfficeMetadata(bytes, { core: { creator: 'Jane Doe' } });
    assert.equal(titles(out), vector('Current'));
    const items = m.oldValuesToCheck(m.fieldList(doc.kind, doc.values), doc.raw, doc.reread(out).values, doc.extra, doc.older);
    assert.ok(items.some((i) => i.terms.includes(STALE)), 'the stale copy is looked for');
    const found = checkGone(out, [...new Set(items.flatMap((i) => i.terms))]).filter((g) => g.found.length).map((g) => g.value);
    assert.deepEqual(found, []);
  });

  test('without a title the copy is emptied', () => {
    const out = writeOfficeMetadata(docx(app([['Titel', 1]], [STALE]), core(null)), { core: { creator: 'Jane Doe' } });
    assert.equal(titles(out), vector(''));
    assert.deepEqual(checkGone(out, [STALE])[0].found, []);
  });

  test('guard: a copy that matches the title leaves app.xml byte for byte', () => {
    const appXml = app([['Title', 1]], ['Current']);
    const out = writeOfficeMetadata(docx(appXml, core('Current')), { core: { creator: 'Jane Doe' } });
    assert.equal(text(out, 'docProps/app.xml'), appXml);
  });
});
