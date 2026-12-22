// An XMP property can name its schema with a default namespace
// (<creator xmlns="http://purl.org/dc/elements/1.1/">) instead of a prefix
// (<dc:creator>). The reader resolved prefixes only, so such a value went
// unreported, and a PDF holding it in XMP alone showed no author. It now
// resolves to the same field name as the prefixed form, and a save that
// removes everything leaves none of it in the file.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp } from '../src/xmp.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages, stream, assertAbsent } from './helpers.js';

const XMP = `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about="">
   <creator xmlns="http://purl.org/dc/elements/1.1/"><rdf:Seq><rdf:li>Dana Defaultns</rdf:li></rdf:Seq></creator>
   <title xmlns="http://purl.org/dc/elements/1.1/"><rdf:Alt><rdf:li xml:lang="x-default">Defaultns Title</rdf:li></rdf:Alt></title>
   <CreatorTool xmlns="http://ns.adobe.com/xap/1.0/">Defaultns Writer 2</CreatorTool>
  </rdf:Description>
  <Description xmlns="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
   <Producer xmlns="http://ns.adobe.com/pdf/1.3/">Defaultns Producer</Producer>
  </Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>`;

const pdf = () => makePdf([{
  objects: [
    [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'],
    ...pages(['Default namespace']),
    [12, stream('/Type /Metadata /Subtype /XML', XMP)],
  ],
  trailer: '/Root 1 0 R',
}], { version: '2.0' });

test('default-namespace XMP elements resolve to the prefixed field names', () => {
  const x = parseXmp(XMP);
  assert.deepEqual(x['dc:creator'], ['Dana Defaultns']);
  assert.equal(x['dc:title'], 'Defaultns Title');
  assert.equal(x['xmp:CreatorTool'], 'Defaultns Writer 2');
  assert.equal(x['pdf:Producer'], 'Defaultns Producer');
});

test('a default namespace applies only inside the element that declares it', () => {
  const x = parseXmp(`<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description>
    <creator xmlns="http://purl.org/dc/elements/1.1/"><rdf:Seq><rdf:li>In scope</rdf:li></rdf:Seq></creator>
    <title><rdf:Alt><rdf:li>No namespace</rdf:li></rdf:Alt></title>
  </rdf:Description></rdf:RDF></x:xmpmeta>`);
  assert.deepEqual(x['dc:creator'], ['In scope']);
  assert.equal(x['dc:title'], undefined);
});

test('a PDF whose XMP uses default namespaces reports those values', () => {
  const m = readMetadata(pdf());
  assert.equal(m.info.Author, 'Dana Defaultns');
  assert.equal(m.info.Title, 'Defaultns Title');
  assert.equal(m.info.Creator, 'Defaultns Writer 2');
  assert.equal(m.info.Producer, 'Defaultns Producer');
});

test('Remove everything leaves none of the default-namespace values in the file', () => {
  const out = writeMetadata(pdf(), { removeAll: true });
  const m = readMetadata(out);
  for (const k of ['Author', 'Title', 'Creator', 'Producer']) assert.equal(m.info[k], undefined, k);
  assertAbsent(out, ['Dana Defaultns', 'Defaultns Title', 'Defaultns Writer 2', 'Defaultns Producer']);
});

test('a save that removes the author drops it from the XMP too', () => {
  const out = writeMetadata(pdf(), { info: { Author: null } });
  const m = readMetadata(out);
  assert.equal(m.info.Author, undefined);
  assert.equal(m.info.Title, 'Defaultns Title');
  assertAbsent(out, ['Dana Defaultns']);
});
