// A PDF can hold a title, author or date in its XMP packet alone: PDF 2.0
// deprecates the Info dictionary, and some tools update only one of the two.
// Readers show those values, so metaset shows them as the file's values, and
// a save keeps them (in Info and XMP alike) unless they are changed, as it
// does with values Info holds.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile } from '../src/ui-formats.js';
import { makePdf, pages, stream, findValue, pdfjsRead } from './helpers.js';

const XMP = `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about=""
    xmlns:dc="http://purl.org/dc/elements/1.1/"
    xmlns:xmp="http://ns.adobe.com/xap/1.0/"
    xmlns:pdf="http://ns.adobe.com/pdf/1.3/"
    xmp:CreatorTool="Xmponly Writer 4"
    pdf:Producer="Xmp Producer Says Otherwise">
   <dc:title><rdf:Alt><rdf:li xml:lang="x-default">Xmponly Title</rdf:li></rdf:Alt></dc:title>
   <dc:creator><rdf:Seq><rdf:li>Yuki Xmponly</rdf:li><rdf:li>Second Xmponly</rdf:li></rdf:Seq></dc:creator>
   <xmp:CreateDate>2023-04-05T06:07:08.25+09:00</xmp:CreateDate>
   <xmp:ModifyDate>not a date</xmp:ModifyDate>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>`;

// info: the Info dictionary's body, or null for none at all.
const pdf = (info = '<< /Producer (Info Producer 1.0) >>') => makePdf([{
  objects: [
    [1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'],
    ...pages(['Xmp only']),
    ...(info ? [[10, info]] : []),
    [12, stream('/Type /Metadata /Subtype /XML', XMP, { flate: true })],
  ],
  trailer: info ? '/Root 1 0 R /Info 10 0 R' : '/Root 1 0 R',
}], { version: info ? '1.7' : '2.0' });

const xmpAgrees = (m) => {
  const x = m.xmpFields;
  assert.equal(x['dc:title'], m.info.Title);
  assert.equal(x['dc:creator']?.join('; '), m.info.Author);
  assert.equal(x['xmp:CreatorTool'], m.info.Creator);
  assert.equal(x['pdf:Producer'], m.info.Producer);
  assert.equal(x['xmp:CreateDate'], m.info.CreationDate);
};

describe('values only the XMP packet holds', () => {
  test('are read as the file\'s values; Info wins where it has one', () => {
    const m = readMetadata(pdf());
    assert.deepEqual(m.info, {
      Producer: 'Info Producer 1.0',
      Title: 'Xmponly Title',
      Author: 'Yuki Xmponly; Second Xmponly',
      Creator: 'Xmponly Writer 4',
      CreationDate: '2023-04-05T06:07:08+09:00',
    });
    assert.deepEqual(m.xmpOnly.sort(), ['Author', 'CreationDate', 'Creator', 'Title']);
    assert.equal(m.raw.CreationDate, '2023-04-05T06:07:08.25+09:00');
  });

  test('a save that changes something else keeps them, in Info and XMP, in their time zone', async () => {
    const out = writeMetadata(pdf(), { info: { Subject: 'New subject' } });
    const m = readMetadata(out);
    assert.deepEqual(m.xmpOnly, []);
    assert.equal(m.raw.CreationDate, "D:20230405060708+09'00'");
    assert.equal(m.info.Author, 'Yuki Xmponly; Second Xmponly');
    assert.equal(m.info.Producer, 'Info Producer 1.0');
    xmpAgrees(m);
    assert.deepEqual(findValue(out, 'Xmp Producer Says Otherwise'), [], 'the XMP producer Info overrode is gone');
    const seen = await pdfjsRead(out);
    assert.equal(seen.info.Title, 'Xmponly Title');
    assert.equal(seen.info.CreationDate, "D:20230405060708+09'00'");
  });

  test('a changed or removed value replaces them everywhere', () => {
    const out = writeMetadata(pdf(), { info: { Author: 'Jane Doe', Title: null, CreationDate: '2024-01-02T03:04:05Z' } });
    const m = readMetadata(out);
    assert.equal(m.info.Author, 'Jane Doe');
    assert.equal(m.info.Title, undefined);
    assert.equal(m.info.CreationDate, '2024-01-02T03:04:05Z');
    xmpAgrees(m);
    for (const old of ['Yuki Xmponly', 'Second Xmponly', 'Xmponly Title', '2023-04-05']) assert.deepEqual(findValue(out, old), [], old);
  });

  test('a PDF 2.0 file without an Info dictionary keeps them too', () => {
    const input = pdf(null);
    assert.equal(readMetadata(input).info.Author, 'Yuki Xmponly; Second Xmponly');
    const m = readMetadata(writeMetadata(input, { info: { Keywords: 'cv' } }));
    assert.equal(m.info.Producer, 'Xmp Producer Says Otherwise');
    assert.equal(m.info.Title, 'Xmponly Title');
    xmpAgrees(m);
  });

  test('"Remove everything" leaves none of them', () => {
    const out = writeMetadata(pdf(), { removeAll: true });
    assert.deepEqual(readMetadata(out).info, {});
    for (const old of ['Yuki Xmponly', 'Xmponly Title', 'Xmponly Writer 4']) assert.deepEqual(findValue(out, old), [], old);
  });

  test('the page shows them as the file\'s values', async () => {
    const doc = await openFile('cv.pdf', pdf());
    assert.equal(doc.values.Author, 'Yuki Xmponly; Second Xmponly');
    assert.equal(doc.values.Title, 'Xmponly Title');
    const after = doc.reread(doc.write({ info: {} }));
    assert.equal(after.values.Author, 'Yuki Xmponly; Second Xmponly');
  });
});
