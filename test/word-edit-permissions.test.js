// Restrict Editing > Exceptions in Word lets named people edit parts of a
// protected document: <w:permStart w:id="1" w:ed="CONTOSO\jdoe"/> ...
// <w:permEnd w:id="1"/> in word/document.xml (and in headers, footers and
// notes). w:ed holds a user's account or e-mail address; w:edGrp names a
// group ("everyone", "editors"), not a person. The note lists these people
// with the rest; "Remove everything" puts "Author" in their place in an
// embedded document, as with its personal views, and the ranges stay.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { hiddenNotes } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const types = (main) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/></Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const range = (id, attr, text) => `<w:permStart w:id="${id}" ${attr}/><w:r><w:t>${text}</w:t></w:r><w:permEnd w:id="${id}"/>`;
const docx = () => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p>`
    + range(1, 'w:ed="CONTOSO\\qmarlowe"', 'Fill in your name')
    + range(2, 'w:edGrp="everyone"', 'Anyone may change this')
    + range(3, "w:ed='rick.o&apos;shea@example.com' w:colFirst=\"0\" w:colLast=\"1\"", 'Prices')
    + '</w:p></w:body></w:document>'],
  ['word/settings.xml', `${XML}<w:settings ${W}><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>`],
  ['word/footer1.xml', `${XML}<w:ftr ${W}><w:p>${range(4, 'w:ed="CONTOSO\\qmarlowe"', 'Page')}</w:p></w:ftr>`],
]);

const INNER = 'word/embeddings/Microsoft_Word_Document.docx';
const outer = (inner) => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p/></w:body></w:document>`],
  [INNER, inner],
]);
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const starts = (t) => [...t.matchAll(/<w:permStart\b[^>]*>/g)].map((m) => m[0]);
const editPeople = (warnings) => warnings.find((x) => x.type === 'people' && x.parts.includes('word/document.xml'));

test('the people Word lets edit parts of a protected document are reported, groups are not', () => {
  const w = editPeople(readOfficeMetadata(docx()).warnings);
  assert.ok(w, 'a people note on the document');
  assert.deepEqual(w.names, ['CONTOSO\\qmarlowe', "rick.o'shea@example.com"]);
  assert.deepEqual(w.parts, ['word/document.xml', 'word/footer1.xml']);
});

test('the note says what the names are for and that the save keeps them', () => {
  const notes = hiddenNotes(readOfficeMetadata(docx()).warnings, 'docx');
  const note = notes.find((n) => n.type === 'people');
  assert.ok(note, 'a people note');
  assert.match(note.text, /^This document lets the people it names edit parts of it when editing is restricted: /);
  assert.match(note.text, /qmarlowe/);
  assert.match(note.text, /metaset doesn't change those/);
});

test('an embedded document with editing exceptions is listed as naming them', () => {
  const before = readOfficeMetadata(outer(docx())).warnings.find((x) => x.type === 'embedded-documents');
  assert.ok(before, 'an embedded-documents note');
  assert.deepEqual(before.keptNames, ['CONTOSO\\qmarlowe', "rick.o'shea@example.com"]);
});

test('Remove everything puts "Author" on the exceptions in an embedded document and keeps the ranges', () => {
  const out = writeOfficeMetadata(outer(docx()), {}, { removeAll: true });
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'embedded-documents'), undefined, 'nothing left to report');
  const inner = readZip(out).entries.find((e) => e.name === INNER).read();
  const doc = text(inner, 'word/document.xml');
  assert.deepEqual(starts(doc), [
    '<w:permStart w:id="1" w:ed="Author"/>',
    '<w:permStart w:id="2" w:edGrp="everyone"/>',
    '<w:permStart w:id="3" w:ed="Author" w:colFirst="0" w:colLast="1"/>',
  ]);
  assert.equal((doc.match(/<w:permEnd w:id="\d"\/>/g) ?? []).length, 3);
  assert.deepEqual(starts(text(inner, 'word/footer1.xml')), ['<w:permStart w:id="4" w:ed="Author"/>']);
  const all = new TextDecoder().decode(inner);
  assert.ok(!all.includes('qmarlowe') && !all.includes('shea'));
});

test('other saves keep the names', () => {
  const out = writeOfficeMetadata(outer(docx()), {}, {});
  const inner = readZip(out).entries.find((e) => e.name === INNER).read();
  assert.match(text(inner, 'word/document.xml'), /w:ed="CONTOSO\\qmarlowe"/);
  const top = writeOfficeMetadata(docx(), {}, { removeAll: true });
  assert.match(text(top, 'word/document.xml'), /w:ed="CONTOSO\\qmarlowe"/);
});
