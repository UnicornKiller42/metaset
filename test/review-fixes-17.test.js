// A linearized PDF has a %%EOF near its start, so one cut off soon after it
// still ends near a %%EOF: only one after the last object counts. A value
// with qualifiers is its rdf:value, not the value and its qualifiers joined.
// PDF/A extension schemas name namespaces and properties that the new XMP
// packet writes again, so they are not old values to look for.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp, readMetadata } from '../src/pdf.js';
import { openFile, CutOffError } from '../src/ui-formats.js';
import { oldValuesToCheck, fieldList } from '../src/ui-model.js';
import { checkGone } from '../src/verify.js';
import { makePdf, pages, stream } from './helpers.js';

test('a linearized PDF cut off soon after its first %%EOF is refused', async () => {
  const img = stream('/Type /XObject /Subtype /Image /Width 40 /Height 40 /ColorSpace /DeviceGray /BitsPerComponent 8', 'x'.repeat(1600));
  const pdf = makePdf([
    { objects: [[20, '<< /Linearized 1 /L 9999 /N 1 >>']], trailer: '/Root 1 0 R' },
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << /XObject << /Im1 4 0 R >> >> /Contents 5 0 R >>'],
        [5, stream('', 'q 40 0 0 40 0 0 cm /Im1 Do Q')],
        [4, img],
      ],
      trailer: '/Root 1 0 R',
    },
  ]);
  const s = Buffer.from(pdf).toString('latin1');
  const cut = pdf.subarray(0, s.indexOf('4 0 obj') + 300);
  assert.ok(cut.length - s.indexOf('%%EOF') < 1024);
  assert.equal(readMetadata(cut).cutOff, true);
  await assert.rejects(openFile('a.pdf', cut), CutOffError);
  assert.equal(readMetadata(pdf).cutOff, false);
});

const wrap = (body, ns = '') => `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:ex="http://example.com/ns/"${ns}>${body}</rdf:Description></rdf:RDF></x:xmpmeta>`;

test('a value with qualifiers is its rdf:value', () => {
  const f = parseXmp(wrap('<xmp:CreatorTool rdf:parseType="Resource"><rdf:value>Tool 1</rdf:value><ex:q>Qual</ex:q></xmp:CreatorTool>'
    + '<dc:creator><rdf:Seq><rdf:li rdf:parseType="Resource"><rdf:value>Jane Q</rdf:value><ex:role>editor</ex:role></rdf:li></rdf:Seq></dc:creator>'
    + '<ex:tool rdf:value="Tool 2" ex:q="Qual"/>'));
  assert.deepEqual(f['xmp:CreatorTool'], ['Tool 1']);
  assert.deepEqual(f['dc:creator'], ['Jane Q']);
  assert.deepEqual(f['http://example.com/ns/tool'], ['Tool 2']);
  const bytes = makePdf([{
    objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['hi']), [12, stream('/Type /Metadata /Subtype /XML', wrap('<dc:creator><rdf:Seq><rdf:li rdf:parseType="Resource"><rdf:value>Jane Q</rdf:value><ex:role>editor</ex:role></rdf:li></rdf:Seq></dc:creator>'))]],
    trailer: '/Root 1 0 R',
  }]);
  assert.equal(readMetadata(bytes).info.Author, 'Jane Q');
});

test('PDF/A extension schemas are not looked for in the new copy', async () => {
  const ext = ' xmlns:pdfaExtension="http://www.aiim.org/pdfa/ns/extension/" xmlns:pdfaSchema="http://www.aiim.org/pdfa/ns/schema#" xmlns:pdfaProperty="http://www.aiim.org/pdfa/ns/property#"';
  const xmp = wrap('<pdfaExtension:schemas><rdf:Bag><rdf:li rdf:parseType="Resource">'
    + '<pdfaSchema:namespaceURI>http://ns.adobe.com/xap/1.0/mm/</pdfaSchema:namespaceURI><pdfaSchema:prefix>xmpMM</pdfaSchema:prefix><pdfaSchema:schema>XMP Media Management Schema</pdfaSchema:schema>'
    + '<pdfaSchema:property><rdf:Seq><rdf:li rdf:parseType="Resource"><pdfaProperty:category>internal</pdfaProperty:category><pdfaProperty:name>InstanceID</pdfaProperty:name><pdfaProperty:valueType>Text</pdfaProperty:valueType></rdf:li></rdf:Seq></pdfaSchema:property>'
    + '</rdf:li></rdf:Bag></pdfaExtension:schemas>', ext);
  const bytes = makePdf([{
    objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['hi']), [12, stream('/Type /Metadata /Subtype /XML', xmp)], [10, '<< /Author (Jane Roe) >>']],
    trailer: '/Root 1 0 R /Info 10 0 R',
  }]);
  const doc = await openFile('a.pdf', bytes);
  const out = await doc.write({ info: { Author: 'Someone Else' } });
  const items = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older);
  assert.ok(items.some((i) => i.shown === 'Jane Roe'));
  assert.deepEqual(checkGone(out, items.flatMap((i) => i.terms)).filter((r) => r.found.length), []);
});
