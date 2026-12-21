// A PDF/A or PDF/UA file says so in its XMP packet (pdfaid:part and
// conformance, rev for PDF/A-4, amd for an amendment, pdfuaid:part for
// PDF/UA). The new packet keeps that claim on every save, Remove everything
// included, since without it viewers and checkers no longer treat the copy
// as an archive or accessible file. PDF/UA needs a title in the XMP, so its
// claim goes when the copy has none.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages, stream } from './helpers.js';

const xmpWith = (attrs, ns) => `<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" ${ns} ${attrs}><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Report</rdf:li></rdf:Alt></dc:title><dc:creator><rdf:Seq><rdf:li>Jane Roe</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;
const PDFA = 'xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"';
const PDFUA = 'xmlns:pdfuaid="http://www.aiim.org/pdfua/ns/id/"';

const pdfWith = (xmp) => makePdf([{
  objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['hi']), [12, stream('/Type /Metadata /Subtype /XML', xmp)], [10, '<< /Title (Report) /Author (Jane Roe) >>']],
  trailer: '/Root 1 0 R /Info 10 0 R',
}]);

const fieldsOf = (bytes) => readMetadata(bytes).xmpFields;

test('a PDF/A file keeps its part and conformance after Remove everything', () => {
  const out = writeMetadata(pdfWith(xmpWith('pdfaid:part="2" pdfaid:conformance="B"', PDFA)), { removeAll: true });
  const f = fieldsOf(out);
  assert.equal(f['pdfaid:part'], '2');
  assert.equal(f['pdfaid:conformance'], 'B');
  assert.equal(f['dc:creator'], undefined);
  assert.equal(readMetadata(out).info.Author, undefined);
});

test('a PDF/A-4 file keeps pdfaid:rev, and an amendment keeps pdfaid:amd', () => {
  let f = fieldsOf(writeMetadata(pdfWith(xmpWith('pdfaid:part="4" pdfaid:rev="2020"', PDFA)), { info: { Author: 'Someone' } }));
  assert.equal(f['pdfaid:part'], '4');
  assert.equal(f['pdfaid:rev'], '2020');
  assert.equal(f['pdfaid:conformance'], undefined);
  f = fieldsOf(writeMetadata(pdfWith(xmpWith('pdfaid:part="1" pdfaid:conformance="A" pdfaid:amd="2005"', PDFA)), { removeAll: true }));
  assert.equal(f['pdfaid:amd'], '2005');
});

test('a PDF/UA file keeps pdfuaid:part while it has a title', () => {
  const pdf = pdfWith(xmpWith('pdfaid:part="2" pdfaid:conformance="A" pdfuaid:part="1"', `${PDFA} ${PDFUA}`));
  let f = fieldsOf(writeMetadata(pdf, { info: { Author: null } }));
  assert.equal(f['pdfuaid:part'], '1');
  assert.equal(f['pdfaid:part'], '2');
  f = fieldsOf(writeMetadata(pdfWith(xmpWith('pdfuaid:part="2" pdfuaid:rev="2024"', PDFUA)), { info: { Author: null } }));
  assert.equal(f['pdfuaid:part'], '2');
  assert.equal(f['pdfuaid:rev'], '2024');
  // No title, no claim: PDF/UA asks for dc:title.
  f = fieldsOf(writeMetadata(pdf, { removeAll: true }));
  assert.equal(f['pdfuaid:part'], undefined);
  assert.equal(f['pdfaid:part'], '2');
});
