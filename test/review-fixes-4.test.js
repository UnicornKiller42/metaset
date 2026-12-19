// Fixes from a third review: Word's copy of the title in app.xml (docx) and
// the allowance for earlier revisions' XMP packets (PDF).

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { readMetadata } from '../src/pdf.js';
import { MAX_INFLATE } from '../src/inflate.js';
import { writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { makePdf, pages, stream } from './helpers.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

// pairs: [[name, count]] for HeadingPairs; parts: the TitlesOfParts entries.
const app = (pairs, parts) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + '<Application>Microsoft Office Word</Application>'
  + `<HeadingPairs><vt:vector size="${pairs.length * 2}" baseType="variant">${pairs.map(([name, n]) => `<vt:variant><vt:lpstr>${name}</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>`).join('')}</vt:vector></HeadingPairs>`
  + `<TitlesOfParts><vt:vector size="${parts.length}" baseType="lpstr">${parts.map((p) => `<vt:lpstr>${p}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts>`
  + '<AppVersion>16.0000</AppVersion></Properties>';
const core = (title) => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">`
  + `${title ? `<dc:title>${title}</dc:title>` : ''}<dc:creator>Erika Muster</dc:creator></cp:coreProperties>`;
const docx = (appXml, coreXml) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
    + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>`
    + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ['docProps/core.xml', coreXml],
  ['docProps/app.xml', appXml],
]);
const titles = (bytes) => text(bytes, 'docProps/app.xml').match(/<TitlesOfParts>(.*?)<\/TitlesOfParts>/)[1];
const vector = (...parts) => `<vt:vector size="${parts.length}" baseType="lpstr">${parts.map((p) => (p ? `<vt:lpstr>${p}</vt:lpstr>` : '<vt:lpstr/>')).join('')}</vt:vector>`;
const authorOnly = { core: { creator: 'Jane Doe' } };

describe("Word's copy of the title, third review", () => {
  test('a copy that differs from the title only by its spaces leaves app.xml byte for byte', () => {
    const appXml = app([['Title', 1]], [' Report ']);
    const out = writeOfficeMetadata(docx(appXml, core(' Report ')), authorOnly);
    assert.equal(text(out, 'docProps/app.xml'), appXml);
  });

  test('a pair named 标题 with three entries is headings: a normal save keeps them', () => {
    const bytes = docx(app([['标题', 3]], ['Einleitung', 'Methoden', 'Ergebnis']), core('Cur'));
    assert.equal(titles(writeOfficeMetadata(bytes, authorOnly)), vector('Einleitung', 'Methoden', 'Ergebnis'));
  });

  test('"заголовок" (heading) is not a name of the Title pair', () => {
    // A first pair of headings named заголовок, then the real Title pair.
    const bytes = docx(app([['Заголовок', 1], ['Название', 1]], ['Введение', 'Old']), core('Cur'));
    assert.equal(titles(writeOfficeMetadata(bytes, authorOnly)), vector('Введение', 'Cur'));
  });

  test('guard: a Title pair with one entry is still set on a normal save', () => {
    const bytes = docx(app([['标题', 1]], ['Stale']), core('Cur'));
    assert.equal(titles(writeOfficeMetadata(bytes, authorOnly)), vector('Cur'));
  });
});

// PDF: earlier revisions' XMP packets share one allowance for unpacking.
const xmp = (creator, pad = 0) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>${creator}</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta>${' '.repeat(pad)}<?xpacket end="w"?>`;
const meta = (creator, pad = 0) => stream('/Type /Metadata /Subtype /XML', xmp(creator, pad), { flate: pad > 0 });
// A packet that unpacks to more than the reader holds for any one stream.
const bomb = () => {
  const z = deflateSync(Buffer.alloc(MAX_INFLATE + 1024 * 1024), { level: 1 });
  return Buffer.concat([Buffer.from(`<< /Type /Metadata /Subtype /XML /Filter /FlateDecode /Length ${z.length} >>\nstream\n`, 'latin1'), z, Buffer.from('\nendstream', 'latin1')]);
};
const CAT = '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>';
const threeRevisions = (oldest, middle) => makePdf([
  { objects: [[1, CAT], ...pages(['a']), [12, oldest]], trailer: '/Root 1 0 R' },
  { objects: [[12, middle]], trailer: '/Root 1 0 R' },
  { objects: [[12, meta('New Name')]], trailer: '/Root 1 0 R' },
], { version: '2.0' });
const older = (m) => m.older.map((o) => [o.key, o.raw, o.revision]);

describe("earlier revisions' XMP packets, third review", () => {
  test('an earlier packet past the limit is skipped, with those before it, and the file still reads', () => {
    const m = readMetadata(threeRevisions(meta('Oldest Name'), bomb()));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), []);
  });

  test('earlier packets share one allowance: the second 20 MiB packet is not read', () => {
    const MiB = 1024 * 1024;
    const m = readMetadata(threeRevisions(meta('Oldest Name', 20 * MiB), meta('Middle Name', 20 * MiB)));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Middle Name', 1]]);
  });

  test('guard: small earlier packets are all read', () => {
    const m = readMetadata(threeRevisions(meta('Oldest Name'), meta('Middle Name')));
    assert.deepEqual(older(m), [['Author', 'Middle Name', 1], ['Author', 'Oldest Name', 2]]);
  });
});
