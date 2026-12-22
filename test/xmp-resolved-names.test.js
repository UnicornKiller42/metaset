// The names the XMP reader looks for inside a value (rdf:value,
// rdf:resource, rdf:parseType, xml:lang, and the fixed-word struct fields
// stEvt:action, stEvt:changed, stRef:linkForm, stRef:renditionClass) are
// matched by namespace URI and local name, as patch 61 resolves property
// names, so any prefix bound to the right URI, or a default namespace,
// reads the same as the usual prefix. They were matched as written, so a
// History event with its action in a default namespace added "saved" to the
// report, and r:value with r bound to RDF added the qualifiers as values.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp } from '../src/xmp.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { oldValuesToCheck, fieldList } from '../src/ui-model.js';
import { makePdf, pages, stream, assertAbsent } from './helpers.js';

const RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const DC = 'http://purl.org/dc/elements/1.1/';
const MM = 'http://ns.adobe.com/xap/1.0/mm/';
const EVT = 'http://ns.adobe.com/xap/1.0/sType/ResourceEvent#';
const REF = 'http://ns.adobe.com/xap/1.0/sType/ResourceRef#';
const wrap = (body) => `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="${RDF}"><rdf:Description rdf:about="" xmlns:dc="${DC}" xmlns:xmpMM="${MM}">${body}</rdf:Description></rdf:RDF></x:xmpmeta>`;

test('History fields in a default namespace leave the fixed words out', () => {
  const x = parseXmp(wrap(`<xmpMM:History><rdf:Seq><rdf:li rdf:parseType="Resource"><action xmlns="${EVT}">saved</action><changed xmlns="${EVT}">/</changed><softwareAgent xmlns="${EVT}">Tool One</softwareAgent></rdf:li></rdf:Seq></xmpMM:History>`));
  assert.deepEqual(x['xmpMM:History'], ['Tool One']);
});

test('History and Ingredients fields under another prefix leave the fixed words out', () => {
  const x = parseXmp(wrap(`<xmpMM:History><rdf:Seq><rdf:li xmlns:e="${EVT}" e:action="saved" e:changed="/" e:softwareAgent="Tool Two"/></rdf:Seq></xmpMM:History>
    <xmpMM:Ingredients><rdf:Bag><rdf:li rdf:parseType="Resource" xmlns:r2="${REF}"><r2:linkForm>ReferenceStream</r2:linkForm><r2:renditionClass>default</r2:renditionClass><r2:filePath>/Users/qmarlowe/photo.jpg</r2:filePath></rdf:li></rdf:Bag></xmpMM:Ingredients>`));
  assert.deepEqual(x['xmpMM:History'], ['Tool Two']);
  assert.deepEqual(x['xmpMM:Ingredients'], ['/Users/qmarlowe/photo.jpg']);
});

test('rdf:value under another prefix is the value, its qualifiers are not', () => {
  const asAttr = parseXmp(wrap(`<dc:creator><rdf:Seq><rdf:li xmlns:r="${RDF}" r:value="Ann Writer" xmlns:q="urn:q:" q:role="editor"/></rdf:Seq></dc:creator>`));
  assert.deepEqual(asAttr['dc:creator'], ['Ann Writer']);
  const asElement = parseXmp(wrap(`<dc:creator><rdf:Seq><rdf:li><r:value xmlns:r="${RDF}">Ann Writer</r:value><q:role xmlns:q="urn:q:">editor</q:role></rdf:li></rdf:Seq></dc:creator>`));
  assert.deepEqual(asElement['dc:creator'], ['Ann Writer']);
});

test('rdf:resource and rdf:parseType under another prefix read as the usual ones', () => {
  const usual = parseXmp(wrap(`<xmpMM:DerivedFrom rdf:resource="file:///Users/qmarlowe/x.ai"/>`));
  const other = parseXmp(wrap(`<xmpMM:DerivedFrom xmlns:r="${RDF}" r:resource="file:///Users/qmarlowe/x.ai"/>`));
  assert.deepEqual(other, usual);
  const parsed = parseXmp(wrap(`<xmpMM:DerivedFrom xmlns:r="${RDF}" r:parseType="Resource"><q:p xmlns:q="urn:q:">/p</q:p></xmpMM:DerivedFrom>`));
  assert.deepEqual(parsed['xmpMM:DerivedFrom'], ['/p']);
});

test('attributes of rdf:Description in the RDF namespace are not fields, whatever the prefix', () => {
  const x = parseXmp(`<x:xmpmeta xmlns:x="adobe:ns:meta/"><r:RDF xmlns:r="${RDF}"><r:Description r:about="uuid:1234" xmlns:dc="${DC}"><dc:format>application/pdf</dc:format></r:Description></r:RDF></x:xmpmeta>`);
  assert.deepEqual(x, { 'dc:format': 'application/pdf' });
});

test('xml:lang needs no declaration and still picks the x-default entry', () => {
  const x = parseXmp(wrap(`<dc:title><rdf:Alt><rdf:li xml:lang="de">Titel</rdf:li><rdf:li xml:lang="x-default">Title</rdf:li></rdf:Alt></dc:title>`));
  assert.equal(x['dc:title'], 'Title');
  // A title whose Alt uses another prefix for RDF still finds it.
  const y = parseXmp(wrap(`<dc:title><r:Alt xmlns:r="${RDF}"><r:li xml:lang="de">Titel</r:li><r:li xml:lang="x-default">Title</r:li></r:Alt></dc:title>`));
  assert.equal(y['dc:title'], 'Title');
});

test('a PDF whose History uses a default namespace: the check and Remove everything agree', () => {
  const XMP = wrap(`<dc:creator><rdf:Seq><rdf:li>Resolved Author</rdf:li></rdf:Seq></dc:creator><xmpMM:History><rdf:Seq><rdf:li rdf:parseType="Resource"><action xmlns="${EVT}">saved</action><softwareAgent xmlns="${EVT}">Resolved Tool 9</softwareAgent></rdf:li></rdf:Seq></xmpMM:History>`);
  const pdf = makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'],
      ...pages(['Resolved names']),
      [12, stream('/Type /Metadata /Subtype /XML', XMP)],
    ],
    trailer: '/Root 1 0 R',
  }], { version: '2.0' });
  const meta = readMetadata(pdf);
  assert.equal(meta.info.Author, 'Resolved Author');
  const shown = oldValuesToCheck(fieldList('pdf'), meta.raw, {}, Object.entries(meta.xmpFields), meta.older).map((i) => i.shown);
  assert.ok(shown.includes('Resolved Tool 9'));
  assert.ok(!shown.includes('saved'));
  const out = writeMetadata(pdf, { removeAll: true });
  assert.equal(readMetadata(out).info.Author, undefined);
  assertAbsent(out, ['Resolved Author', 'Resolved Tool 9']);
});
