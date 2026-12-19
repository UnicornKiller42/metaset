// Review fixes, round 10: an embedded Word document whose only title is
// Word's copy in app.xml, a folder entry for the embeddings, the read-back
// on ZIP64 archives, and a thumbnail inside the JFIF header of a JPEG.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { checkGone } from '../src/verify.js';
import { jpegMetadata, stripJpeg } from '../src/image-meta.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const wordApp = (title) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Title</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>'
  + `<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>${title}</vt:lpstr></vt:vector></TitlesOfParts></Properties>`;
const core = (inner) => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${inner}</cp:coreProperties>`;

function docx({ app, coreXml, extra = [] }) {
  return writeZip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
    ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
      + `${coreXml ? `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>` : ''}`
      + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
    ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`],
    ...(coreXml ? [['docProps/core.xml', coreXml]] : []),
    ['docProps/app.xml', app],
    ...extra,
  ].map(([name, data]) => ({ name, data, method: 8, ...T })));
}

const embedded = (out) => readZip(out).entries.find((e) => e.name.startsWith('word/embeddings/') && !e.name.endsWith('/')).read();

describe('an embedded Word document with a title only in app.xml', () => {
  for (const [label, coreXml] of [['an empty title in core.xml', core('<dc:title></dc:title>')], ['no core.xml', null]]) {
    test(`loses Word's copy of the title on "Remove everything" (${label})`, () => {
      const inner = docx({ app: wordApp('Kündigung Firma Alt'), coreXml });
      assert.deepEqual(readOfficeMetadata(inner).titleCopies, ['Kündigung Firma Alt']);
      const outer = docx({ app: wordApp('Outer'), coreXml: core('<dc:title>Outer</dc:title>'), extra: [['word/embeddings/Microsoft_Word_Document.docx', inner]] });
      const before = readOfficeMetadata(outer).warnings.find((w) => w.type === 'embedded-documents');
      assert.deepEqual(before?.parts, ['word/embeddings/Microsoft_Word_Document.docx'], 'it is listed among the embedded documents');
      const out = writeOfficeMetadata(outer, {}, { removeAll: true });
      const after = readOfficeMetadata(embedded(out));
      assert.deepEqual(after.titleCopies, []);
      assert.ok(!new TextDecoder().decode(readZip(embedded(out)).entries.find((e) => e.name === 'docProps/app.xml').read()).includes('Kündigung'));
    });
  }
});

test('a folder entry for the embeddings is not reported as an embedded file', () => {
  const d = docx({ app: wordApp('T'), coreXml: core('<dc:title>T</dc:title>'), extra: [['word/embeddings/', new Uint8Array(0)], ['docProps/', new Uint8Array(0)]] });
  const m = readOfficeMetadata(d);
  assert.deepEqual(m.warnings.filter((w) => w.type === 'embedded-files'), []);
  const out = writeOfficeMetadata(d, { core: { title: 'New' } });
  assert.deepEqual(readOfficeMetadata(out).titleCopies, ['New']);
});

describe('the read-back on a ZIP64 archive', () => {
  const SECRET = 'Jane Zipsixtyfour Doe';
  const part = { name: 'docProps/core.xml', data: new TextEncoder().encode(`<x>${`${SECRET} `.repeat(20)}</x>`), method: 8 };

  test('searches the entries of an archive with 65,535 entries or more', () => {
    const items = [part];
    for (let i = 0; i < 0xffff; i++) items.push({ name: `f/${i}`, data: new Uint8Array(0), method: 0 });
    const z = writeZip(items);
    assert.equal(readZip(z).entries.length, 0x10000);
    assert.ok(!new TextDecoder('latin1').decode(z).includes(SECRET), 'the value is only in deflated data');
    assert.deepEqual(checkGone(z, [SECRET])[0].found, [SECRET]);
  });

  test('searches entries whose sizes and offset are in a ZIP64 extra field', () => {
    const src = writeZip([{ name: 'a.txt', data: new Uint8Array(0), method: 0 }, part]);
    const entries = readZip(src).entries.map((e) => ({ ...e, zip64: { size: true, compressedSize: true, localOffset: true } }));
    const z = writeZip(entries.map((entry) => ({ entry })), src);
    assert.equal(new TextDecoder().decode(readZip(z).entries[1].read()).includes(SECRET), true);
    assert.deepEqual(checkGone(z, [SECRET])[0].found, [SECRET]);
  });
});

describe('a thumbnail inside the JFIF header', () => {
  const seg = (marker, body) => {
    const b = Buffer.from(body, 'latin1');
    return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
  };
  const JFIF = seg(0xe0, 'JFIF\0\x01\x02\x01\0\x48\0\x48\0\0');
  // 2x1 pixels, RGB: "Pre" "Crp"
  const JFIF_THUMB = seg(0xe0, 'JFIF\0\x01\x02\x01\0\x48\0\x48\x02\x01PreCrp');
  const body = [
    seg(0xdb, `\0${'\x01'.repeat(64)}`), seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0'),
    seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`), seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`),
    seg(0xda, '\x01\x01\x00\x00\x3f\x00'), Buffer.from([0x3f, 0xff, 0xd9]),
  ];
  const jpeg = (app0) => Buffer.concat([Buffer.from([0xff, 0xd8]), app0, ...body]);

  test('is reported and taken out; the JFIF header stays', () => {
    assert.deepEqual(jpegMetadata(jpeg(JFIF_THUMB)), ['thumbnail']);
    assert.deepEqual(Buffer.from(stripJpeg(jpeg(JFIF_THUMB))), jpeg(JFIF));
    assert.deepEqual(jpegMetadata(jpeg(JFIF)), []);
    assert.equal(stripJpeg(jpeg(JFIF)), null);
  });
});
