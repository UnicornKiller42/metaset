// The fixed-word struct fields (stEvt:action, stEvt:changed, stRef:linkForm,
// stRef:renditionClass) are matched by namespace since patch 62. A packet
// that uses the usual prefix without declaring it anywhere gives no
// namespace to match, and the words came back into the report and the
// read-back check ("saved", "/"). As written they still count as the
// fixed-word fields, as before patch 62.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp } from '../src/xmp.js';
import { readMetadata } from '../src/pdf.js';
import { oldValuesToCheck, fieldList } from '../src/ui-model.js';
import { makePdf, pages, stream } from './helpers.js';

const RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const wrap = (body) => `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="${RDF}"><rdf:Description rdf:about="" xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/">${body}</rdf:Description></rdf:RDF></x:xmpmeta>`;

test('undeclared stEvt and stRef prefixes still leave the fixed words out', () => {
  const x = parseXmp(wrap(`<xmpMM:History><rdf:Seq><rdf:li stEvt:action="saved" stEvt:changed="/" stEvt:softwareAgent="Loose Tool"/><rdf:li rdf:parseType="Resource"><stEvt:action>converted</stEvt:action><stEvt:softwareAgent>Loose Tool 2</stEvt:softwareAgent></rdf:li></rdf:Seq></xmpMM:History>
    <xmpMM:Ingredients><rdf:Bag><rdf:li rdf:parseType="Resource"><stRef:linkForm>ReferenceStream</stRef:linkForm><stRef:filePath>/Users/qmarlowe/b.psd</stRef:filePath></rdf:li></rdf:Bag></xmpMM:Ingredients>`));
  assert.deepEqual(x['xmpMM:History'], ['Loose Tool', 'Loose Tool 2']);
  assert.deepEqual(x['xmpMM:Ingredients'], ['/Users/qmarlowe/b.psd']);
});

test('a PDF with an undeclared stEvt prefix: the check leaves out the fixed words', () => {
  const XMP = wrap(`<xmpMM:History><rdf:Seq><rdf:li stEvt:action="saved" stEvt:changed="/" stEvt:softwareAgent="Loose Tool 7"/></rdf:Seq></xmpMM:History>`);
  const pdf = makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'],
      ...pages(['Undeclared']),
      [12, stream('/Type /Metadata /Subtype /XML', XMP)],
    ],
    trailer: '/Root 1 0 R',
  }], { version: '2.0' });
  const meta = readMetadata(pdf);
  const shown = oldValuesToCheck(fieldList('pdf'), meta.raw, {}, Object.entries(meta.xmpFields), meta.older).map((i) => i.shown);
  assert.ok(shown.includes('Loose Tool 7'));
  assert.ok(!shown.includes('saved'));
});
