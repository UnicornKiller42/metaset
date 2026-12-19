// Fixes from a review of the older-values list (PDF) and of Word's copy of
// the title in app.xml (docx).

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { checkGone } from '../src/verify.js';
import { openFile } from '../src/ui-formats.js';
import * as m from '../src/ui-model.js';
import { makePdf, pages, stream } from './helpers.js';

const xmp = (body, attrs = '') => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/" ${attrs}>${body}</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;
const creators = (...names) => `<dc:creator><rdf:Seq>${names.map((n) => `<rdf:li>${n}</rdf:li>`).join('')}</rdf:Seq></dc:creator>`;
const meta = (body, attrs) => stream('/Type /Metadata /Subtype /XML', xmp(body, attrs));
const CATALOG = [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'];

describe('older PDF values', () => {
  test('an XMP packet that no revision changed is not listed as old', () => {
    // pdfTeX writes "A, B" to Info and each name to XMP; the second revision
    // only adds an object, so the catalog of both points at the same packet.
    const X = meta(`${creators('Jane Doe', 'John Roe')}<xmp:CreateDate>2019-01-02T03:04:05.000+00:00</xmp:CreateDate>`, 'xmp:CreatorTool="LaTeX with hyperref"');
    const bytes = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, '<< /Author (Jane Doe, John Roe) /Creator (LaTeX) /CreationDate (D:20190102030405Z) >>'], [12, X]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[20, '<< /Foo 1 >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    const meta1 = readMetadata(bytes);
    assert.equal(meta1.revisions, 2);
    assert.deepEqual(meta1.older, []);
  });

  test('an older "A; B" author and the same names in older XMP are listed once', () => {
    const bytes = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, '<< /Author (Anna Alt; Bernd Alt) >>'], [12, meta(creators('Anna Alt', 'Bernd Alt'))]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /Author (Carla Neu) >>'], [12, meta(creators('Carla Neu'))]], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(readMetadata(bytes).older.map((o) => [o.key, o.raw, o.revision]), [['Author', 'Anna Alt; Bernd Alt', 1]]);
  });

  test('a date written with Z and one with +00:00 for the same moment are the same date', () => {
    // The current XMP has no date, so only Info's (with Z) is current.
    const bytes = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, '<< /CreationDate (D:20190102030405Z) >>'], [12, meta('<xmp:CreateDate>2019-01-02T03:04:05+00:00</xmp:CreateDate>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /CreationDate (D:20190102030405Z) /Title (New) >>'], [12, meta('<dc:title><rdf:Alt><rdf:li xml:lang="x-default">New</rdf:li></rdf:Alt></dc:title>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(readMetadata(bytes).older, []);
    // A different moment is still listed.
    const other = makePdf([
      { objects: [CATALOG, ...pages(['a']), [10, '<< /CreationDate (D:20190102030405Z) >>'], [12, meta('<xmp:CreateDate>2019-01-02T03:04:05+01:00</xmp:CreateDate>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /CreationDate (D:20190102030405Z) /Title (New) >>'], [12, meta('<dc:title><rdf:Alt><rdf:li xml:lang="x-default">New</rdf:li></rdf:Alt></dc:title>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(readMetadata(other).older.map((o) => o.raw), ['2019-01-02T03:04:05+01:00']);
  });
});

// A docx whose app.xml still has an older title under Word's Title heading
// pair (another app changed dc:title, or took it out, without updating it).
const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const STALE = 'Bewerbung Firma Alt';
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

// heading: Word names the pair in its own language; parts: the TitlesOfParts entries.
const app = (heading, pairs, parts) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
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

describe("Remove everything and a stale copy of the title in Word's app.xml", () => {
  test('the entries under the Title pair are emptied whatever they hold, in any language; the read-back looks for them', async () => {
    for (const [heading, title] of [['Title', null], ['Titel', 'Neuer Titel']]) {
      const bytes = docx(app(heading, [[heading, 1], ['Headings', 1]], [STALE, 'Einleitung']), core(title));
      const out = writeOfficeMetadata(bytes, {}, { removeAll: true });
      assert.equal(titles(out), '<vt:vector size="2" baseType="lpstr"><vt:lpstr/><vt:lpstr>Einleitung</vt:lpstr></vt:vector>', heading);
      assert.deepEqual(checkGone(out, [STALE])[0].found, [], heading);
    }
    // The read-back: the stale copy is one of the old values to look for.
    const doc = await openFile('a.docx', docx(app('Title', [['Title', 1]], [STALE]), core(null)));
    const fields = m.fieldList(doc.kind, doc.values);
    const kept = writeOfficeMetadata(docx(app('Title', [['Title', 1]], [STALE]), core(null)), { core: { creator: 'Jane Doe' } });
    const items = m.oldValuesToCheck(fields, doc.raw, doc.reread(kept).values, doc.extra, doc.older);
    const stale = items.find((i) => i.terms.includes(STALE));
    assert.ok(stale, 'the stale title is looked for');
    // Every save sets the copy to the current title (none here), as Word does.
    assert.ok(!checkGone(kept, stale.terms).some((g) => g.found.length), 'and gone after a save that kept the title');
  });
});
