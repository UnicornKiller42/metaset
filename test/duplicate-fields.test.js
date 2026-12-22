// A PDF Info dictionary can hold a key twice and docProps/core.xml an
// element twice. metaset shows the last copy, so a copy that kept the other
// one would keep a value the user never saw. Every saved copy now holds only
// the value shown: the PDF writer always builds Info anew, and the Office
// writer rewrites a core.xml that holds a field twice even when nothing in
// it changed.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { makePdf } from './helpers.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const latin1 = (b) => Buffer.from(b).toString('latin1');

const BASE = [
  [1, '<< /Type /Catalog /Pages 2 0 R >>'],
  [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
  [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] >>'],
];
const pdf = makePdf([{ objects: [...BASE, [5, '<< /Author (Jane Doe) /Title (T) /Author (John Roe) >>']], trailer: '/Root 1 0 R /Info 5 0 R' }]);

for (const [what, info] of [['nothing', {}], ['another key', { Title: 'New' }]]) {
  test(`PDF: changing ${what} keeps only the Author shown`, () => {
    assert.equal(readMetadata(pdf).info.Author, 'John Roe');
    const out = writeMetadata(pdf, { info });
    assert.ok(!latin1(out).includes('Jane Doe'));
    assert.equal(readMetadata(out).info.Author, 'John Roe');
  });
}

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CORE = `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">`
  + '<dc:creator>Jane Doe</dc:creator><dc:title>T</dc:title><dc:creator>John Roe</dc:creator></cp:coreProperties>';
const APP = `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>Acme</Company></Properties>`;
const docx = writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
    + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>`
    + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ['docProps/core.xml', CORE],
  ['docProps/app.xml', APP],
].map(([name, data]) => ({ name, data, method: 8, ...T })));
const coreText = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'docProps/core.xml').read());

for (const [what, changes] of [['nothing', {}], ['only app.xml', { app: { Company: null } }]]) {
  test(`Office: changing ${what} keeps only the creator shown`, () => {
    assert.equal(readOfficeMetadata(docx).core.creator, 'John Roe');
    const out = writeOfficeMetadata(docx, changes);
    assert.ok(!coreText(out).includes('Jane Doe'));
    assert.equal(readOfficeMetadata(out).core.creator, 'John Roe');
    assert.equal(readOfficeMetadata(out).core.title, 'T');
  });
}

test('Office: a core.xml without a field twice is still copied as it is', () => {
  const once = CORE.replace('<dc:creator>Jane Doe</dc:creator>', '');
  const src = writeZip(readZip(docx).entries.map((e) => ({ name: e.name, data: e.name === 'docProps/core.xml' ? once : e.read(), method: 8, ...T })));
  assert.equal(coreText(writeOfficeMetadata(src, {})), once);
});

// Only the earlier copy goes: everything else in the part stays as it was,
// byte for byte, when nothing in core.xml was changed.
test('Office: dropping a field written twice keeps the rest of core.xml as it is', () => {
  const rich = `﻿${XML}<!-- kept --><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:d="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:x="urn:example:ext">\r\n`
    + '  <d:creator>Jane Doe</d:creator>\r\n  <d:title xml:lang="de-DE">Titel</d:title><cp:contentType>Contract</cp:contentType><x:project a=">">Apollo</x:project>'
    + '<dcterms:created xsi:type="dcterms:W3CDTF">2026-11-27T09:57:12.5+01:00</dcterms:created><d:language>de-DE</d:language><d:creator>John Roe</d:creator></cp:coreProperties>';
  const src = writeZip(readZip(docx).entries.map((e) => ({ name: e.name, data: e.name === 'docProps/core.xml' ? rich : e.read(), method: 8, ...T })));
  const bytes = (b) => readZip(b).entries.find((e) => e.name === 'docProps/core.xml').read();
  const out = writeOfficeMetadata(src, {});
  assert.equal(Buffer.from(bytes(out)).toString('utf8'), rich.replace('<d:creator>Jane Doe</d:creator>', ''));
  assert.equal(readOfficeMetadata(out).core.creator, 'John Roe');
});
