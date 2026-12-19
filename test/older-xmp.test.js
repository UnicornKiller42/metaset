// An incremental update can replace the XMP packet as well as (or instead
// of) the Info dictionary. A PDF 2.0 file may have no Info at all, so a new
// title or author goes into a new XMP packet only, and the old packet stays
// in the file's earlier bytes. Its values are old values like an earlier
// Info's: the note at the top names them, and the read-back looks for them.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile } from '../src/ui-formats.js';
import { makePdf, pages, stream, findValue } from './helpers.js';

const xmp = ({ title, creators = [], tool, created }) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about=""
    xmlns:dc="http://purl.org/dc/elements/1.1/"
    xmlns:xmp="http://ns.adobe.com/xap/1.0/"${tool ? `\n    xmp:CreatorTool="${tool}"` : ''}>
   ${title ? `<dc:title><rdf:Alt><rdf:li xml:lang="x-default">${title}</rdf:li></rdf:Alt></dc:title>` : ''}
   ${creators.length ? `<dc:creator><rdf:Seq>${creators.map((c) => `<rdf:li>${c}</rdf:li>`).join('')}</rdf:Seq></dc:creator>` : ''}
   ${created ? `<xmp:CreateDate>${created}</xmp:CreateDate>` : ''}
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>`;

const OLD = { title: 'Entwurf Altxmp', creators: ['Petra Altxmp', 'Kept Coauthor'], tool: 'Oldxmp Writer 2', created: '2019-01-02T03:04:05+01:00' };
const NEW = { title: 'Final', creators: ['Kept Coauthor'], tool: 'Newxmp Writer 3', created: '2019-01-02T03:04:05+01:00' };

// Two revisions; the second replaces the XMP packet (object 12), and with
// info, the Info dictionary (object 10) too.
const pdf = ({ info = null, objStmCatalog = false } = {}) => makePdf([
  {
    objects: [
      ...(objStmCatalog ? [] : [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>']]),
      ...pages(['Zwei Fassungen']),
      ...(info ? [[10, info[0]]] : []),
      [12, stream('/Type /Metadata /Subtype /XML', xmp(OLD), { flate: true })],
    ],
    ...(objStmCatalog ? { objStm: { num: 20, objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>']] }, xrefStream: 21 } : {}),
    trailer: info ? '/Root 1 0 R /Info 10 0 R' : '/Root 1 0 R',
  },
  {
    objects: [
      ...(info ? [[10, info[1]]] : []),
      [12, stream('/Type /Metadata /Subtype /XML', xmp(NEW), { flate: true })],
    ],
    ...(objStmCatalog ? { xrefStream: 22 } : {}),
    trailer: info ? '/Root 1 0 R /Info 10 0 R' : '/Root 1 0 R',
  },
], { version: info ? '1.7' : '2.0' });

describe("an earlier revision's XMP packet", () => {
  test('without Info: the old title, author and app are older values', () => {
    const m = readMetadata(pdf());
    assert.equal(m.info.Title, 'Final');
    assert.deepEqual(m.older.map((o) => [o.key, o.raw, o.revision]), [
      ['Title', 'Entwurf Altxmp', 1],
      ['Author', 'Petra Altxmp', 1],
      ['Creator', 'Oldxmp Writer 2', 1],
    ]);
  });

  test('the note at the top names them', async () => {
    const doc = await openFile('x.pdf', pdf());
    assert.ok(doc.notes[0].includes('“Petra Altxmp”'), doc.notes[0]);
    assert.ok(doc.notes[0].includes('“Entwurf Altxmp”'), doc.notes[0]);
  });

  test('a save leaves them out, and nothing older is left', () => {
    const before = pdf();
    for (const v of ['Petra Altxmp', 'Entwurf Altxmp', 'Oldxmp Writer 2']) assert.ok(findValue(before, v).length, v);
    const out = writeMetadata(before, { info: {} });
    for (const v of ['Petra Altxmp', 'Entwurf Altxmp', 'Oldxmp Writer 2']) assert.deepEqual(findValue(out, v), [], v);
    assert.deepEqual(readMetadata(out).older, []);
    assert.equal(readMetadata(out).info.Author, 'Kept Coauthor');
  });

  test('with Info updated alongside: each old value is listed once, dates in either form', () => {
    const m = readMetadata(pdf({
      info: [
        "<< /Title (Entwurf Altxmp) /Author (Petra Altxmp) /Creator (Oldxmp Writer 2) /CreationDate (D:20190102030405+01'00') >>",
        "<< /Title (Final) /Author (Kept Coauthor) /Creator (Newxmp Writer 3) /CreationDate (D:20190102030405+01'00') >>",
      ],
    }));
    assert.deepEqual(m.older.map((o) => [o.key, o.raw]), [
      ['Title', 'Entwurf Altxmp'],
      ['Author', 'Petra Altxmp'],
      ['Creator', 'Oldxmp Writer 2'],
    ]);
  });

  test('an old XMP value that differs from the old Info is listed too', () => {
    const m = readMetadata(pdf({
      info: ['<< /Producer (Same Producer) >>', '<< /Producer (Same Producer) >>'],
    }));
    assert.deepEqual(m.older.map((o) => o.raw).sort(), ['Entwurf Altxmp', 'Oldxmp Writer 2', 'Petra Altxmp']);
  });

  test('a catalog in an object stream that no later revision replaced', () => {
    const m = readMetadata(pdf({ objStmCatalog: true }));
    assert.equal(m.info.Title, 'Final');
    assert.deepEqual(m.older.map((o) => o.raw), ['Entwurf Altxmp', 'Petra Altxmp', 'Oldxmp Writer 2']);
  });

  test('a file with one revision has no older values', () => {
    assert.deepEqual(readMetadata(writeMetadata(pdf(), { info: {} })).older, []);
  });
});
