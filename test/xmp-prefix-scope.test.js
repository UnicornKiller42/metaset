// A namespace prefix means the URI declared for it on the element or its
// nearest ancestor. The reader kept one prefix map for the whole packet,
// last declaration winning, so a packet that bound dc (or rdf) to another
// URI on a later element hid every earlier dc: (or every) value from the
// report. Prefixes now resolve through the declarations in scope, and a
// prefix used outside any declaration still falls back to the packet's.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp } from '../src/xmp.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages, stream, assertAbsent } from './helpers.js';

const RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const DC = 'http://purl.org/dc/elements/1.1/';
const wrap = (body) => `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="${RDF}">${body}</rdf:RDF></x:xmpmeta>`;

const XMP = wrap(`<rdf:Description rdf:about="" xmlns:dc="${DC}">
  <dc:creator><rdf:Seq><rdf:li>Rebound Author</rdf:li></rdf:Seq></dc:creator>
 </rdf:Description>
 <rdf:Description rdf:about="" xmlns:dc="urn:other:"><dc:note>elsewhere</dc:note></rdf:Description>`);

test('a prefix bound to another URI on a later element keeps its earlier meaning', () => {
  const x = parseXmp(XMP);
  assert.deepEqual(x['dc:creator'], ['Rebound Author']);
  assert.equal(x['urn:other:note'], 'elsewhere');
});

test('rdf bound to another URI on a trailing element hides nothing', () => {
  const x = parseXmp(wrap(`<rdf:Description xmlns:dc="${DC}"><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Kept</rdf:li></rdf:Alt></dc:title></rdf:Description><z xmlns:rdf="urn:other:"/>`));
  assert.equal(x['dc:title'], 'Kept');
});

test('a prefix used outside its declaration still resolves', () => {
  const x = parseXmp(wrap(`<rdf:Description xmlns:dc="${DC}"/><rdf:Description><dc:title>Loose</dc:title></rdf:Description>`));
  assert.equal(x['dc:title'], 'Loose');
});

test('a PDF whose XMP rebinds a prefix reports the author, and Remove everything clears it', () => {
  const pdf = makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'],
      ...pages(['Prefix scope']),
      [12, stream('/Type /Metadata /Subtype /XML', XMP)],
    ],
    trailer: '/Root 1 0 R',
  }], { version: '2.0' });
  assert.equal(readMetadata(pdf).info.Author, 'Rebound Author');
  const out = writeMetadata(pdf, { removeAll: true });
  assert.equal(readMetadata(out).info.Author, undefined);
  assertAbsent(out, ['Rebound Author', 'elsewhere']);
});
