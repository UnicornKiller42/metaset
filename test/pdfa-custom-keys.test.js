// PDF/A allows XMP properties only from the schemas it names, or from an
// extension schema the packet describes. Custom Info keys have no standard
// XMP property, so metaset writes them as pdfx: properties, which a PDF/A
// checker rejects without such a description. A copy that keeps the PDF/A
// claim keeps custom keys in Info only, where PDF/A asks for no XMP twin.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages, stream } from './helpers.js';

const xmp = (claim) => `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" ${claim}/></rdf:RDF></x:xmpmeta>`;

const pdfWith = (claim) => makePdf([{
  objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['hi']), [12, stream('/Type /Metadata /Subtype /XML', xmp(claim))], [10, '<< /Title (Report) /Department (Sales) >>']],
  trailer: '/Root 1 0 R /Info 10 0 R',
}]);

test('a PDF/A copy keeps custom keys in Info but not as pdfx: in XMP', () => {
  for (const changes of [{}, { info: { Project: 'Apollo' } }]) {
    const out = writeMetadata(pdfWith('pdfaid:part="2" pdfaid:conformance="B"'), changes);
    const m = readMetadata(out);
    assert.equal(m.xmpFields['pdfaid:part'], '2');
    assert.equal(m.raw.Department, 'Sales');
    assert.ok(!/pdfx/.test(m.xmp), 'no pdfx: property or namespace');
    if (changes.info) assert.equal(m.raw.Project, 'Apollo');
  }
});

test('a copy without a PDF/A claim still writes them as pdfx:', () => {
  const m = readMetadata(writeMetadata(pdfWith(''), {}));
  assert.equal(m.xmpFields['pdfx:Department'], 'Sales');
});
