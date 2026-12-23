// A JPEG 2000 picture with an XML box at its top level and another one
// inside a superbox loses the first and keeps the second. Patch 34 counted
// such a picture only in the note of data that stays, so the document no
// longer reported image-camera-data, and an Office document embedded in
// another one was then not rewritten at all: the top-level box stayed too.
// The picture is now in both notes.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readZip, writeZip } from '../src/zip.js';
import { makePdf, stream, findValue } from './helpers.js';

const box = (type, body) => {
  const b = Buffer.isBuffer(body) ? body : Buffer.from(body, 'latin1');
  const n = 8 + b.length;
  return Buffer.concat([Buffer.from([n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff]), Buffer.from(type, 'latin1'), b]);
};
const sig = box('jP  ', '\r\n\x87\n');
const ftyp = box('ftyp', 'jp2 \0\0\0\0jp2 ');
const jp2h = box('jp2h', 'ihdr-and-colr');
const code = Buffer.concat([Buffer.from([0, 0, 0, 0]), Buffer.from('jp2c\xff\x4f\xff\x51codestream', 'latin1')]);
const both = Buffer.concat([sig, ftyp, box('xml ', '<x>Jane Top</x>'), jp2h, box('jpch', Buffer.concat([box('jp2h', 'x'), box('xml ', '<x>Jane Deep</x>')])), code]);

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="jp2" ContentType="image/jp2"/><Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';
const docx = (media) => writeZip([
  { name: '[Content_Types].xml', data: CT },
  { name: '_rels/.rels', data: RELS },
  { name: 'word/document.xml', data: DOC },
  ...media.map(([name, data]) => ({ name, data: new Uint8Array(data), method: 8 })),
]);
const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((x) => x.name === name).read());

test('in an Office file, the picture is in both notes', () => {
  const { warnings } = readOfficeMetadata(docx([['word/media/image1.jp2', both]]));
  assert.deepEqual(warnings.find((w) => w.type === 'image-camera-data').parts, ['word/media/image1.jp2']);
  assert.deepEqual(warnings.find((w) => w.type === 'image-kept-data').parts, ['word/media/image1.jp2']);
});

test('an Office document embedded in another one loses the top-level box', () => {
  const outer = docx([['word/embeddings/inner.docx', docx([['word/media/image1.jp2', both]])]]);
  assert.deepEqual(readOfficeMetadata(outer).warnings.find((w) => w.type === 'embedded-documents').parts, ['word/embeddings/inner.docx']);
  for (const opts of [{}, { removeAll: true }]) {
    const img = part(part(writeOfficeMetadata(outer, {}, opts), 'word/embeddings/inner.docx'), 'word/media/image1.jp2');
    assert.ok(!img.includes('Jane Top'), JSON.stringify(opts));
    assert.ok(img.includes('Jane Deep'));
    assert.ok(img.subarray(-code.length).equals(code));
  }
});

test('in a PDF, the image is in both notes', () => {
  const f = new Uint8Array(makePdf([{
    objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
      [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Im0 50 0 R >> >> /Contents 4 0 R >>'],
      [4, stream('', 'q 100 0 0 100 72 600 cm /Im0 Do Q')],
      [50, stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /JPXDecode', both)]],
    trailer: '/Root 1 0 R',
  }]));
  const { warnings } = readMetadata(f);
  assert.equal(warnings.find((w) => w.type === 'image-camera-data').count, 1);
  assert.equal(warnings.find((w) => w.type === 'image-kept-data').count, 1);
  const out = writeMetadata(f, { removeAll: true });
  assert.deepEqual(findValue(out, 'Jane Top'), []);
  assert.ok(findValue(out, 'Jane Deep').length);
});
