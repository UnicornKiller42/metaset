// Fixes from a fourth review: work and allowances when reading earlier PDF
// revisions, and Word's copy of the title in app.xml (docx).

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { readOfficeMetadata } from '../src/office.js';
import { writeZip } from '../src/zip.js';
import { makePdf, pages, stream } from './helpers.js';

const MiB = 1024 * 1024;
const older = (m) => m.older.map((o) => [o.key, o.raw, o.revision]);

describe('earlier PDF revisions, fourth review', () => {
  test('an Info dictionary that many revisions share is read once, and the file opens', () => {
    // A 1 MB Info dictionary that 40 later updates leave alone: reading it
    // again for each revision took more work than the file's size allows.
    const big = 'x'.repeat(MiB);
    const revs = [
      { objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['a']), [10, '<< /Author (Old Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, `<< /Author (New Name) /Keywords (${big}) >>`]], trailer: '/Root 1 0 R /Info 10 0 R' },
    ];
    for (let k = 0; k < 40; k++) revs.push({ objects: [[50 + k, '<< >>']], trailer: '/Root 1 0 R /Info 10 0 R' });
    const m = readMetadata(makePdf(revs));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Old Name', 41]]);
  });

  const xmp = (creator, pad = 0) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>${creator}</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta>${' '.repeat(pad)}<?xpacket end="w"?>`;
  const meta = (creator, pad = 0) => stream('/Type /Metadata /Subtype /XML', xmp(creator, pad), { flate: pad > 0 });
  const CAT = '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>';

  test('an earlier packet that several revisions share counts against the allowance once', () => {
    // 20 MiB packet "Middle Name", then two updates that leave it alone: it
    // was read, and counted, for each, so the oldest packet was skipped.
    const m = readMetadata(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [12, meta('Oldest Name')]], trailer: '/Root 1 0 R' },
      { objects: [[12, meta('Middle Name', 20 * MiB)]], trailer: '/Root 1 0 R' },
      { objects: [[40, '<< >>']], trailer: '/Root 1 0 R' },
      { objects: [[41, '<< >>']], trailer: '/Root 1 0 R' },
      { objects: [[12, meta('New Name')]], trailer: '/Root 1 0 R' },
    ], { version: '2.0' }));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Middle Name', 1], ['Author', 'Oldest Name', 4]]);
  });

  test('the current packet, listed again at the same offset by an earlier update, is not read as an older one', () => {
    // Some writers list every object again in each update. The newest one
    // lists packet 12 where the update before it wrote it: the same packet.
    const bytes = makePdf([
      { objects: [[1, CAT], ...pages(['a']), [12, meta('Oldest Name', 20 * MiB)]], trailer: '/Root 1 0 R' },
      { objects: [[12, meta('New Name', 20 * MiB)]], trailer: '/Root 1 0 R' },
      { objects: [[41, '<< >>']], trailer: '/Root 1 0 R' },
    ], { version: '2.0' });
    const s = Buffer.from(bytes).toString('latin1');
    const packet = s.lastIndexOf('\n12 0 obj') + 1;
    const row = s.lastIndexOf('41 1\n');
    const relisted = `${s.slice(0, row)}12 1\n${String(packet).padStart(10, '0')}${s.slice(row + 15)}`;
    const m = readMetadata(new Uint8Array(Buffer.from(relisted, 'latin1')));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Oldest Name', 2]]);
  });

  // Swaps "/Filter /FlateDecode" in the nth (from 1) object headed `header`
  // for a filter list whose second filter metaset does not read, keeping
  // every offset.
  const breakFilter = (bytes, header, nth) => {
    const s = Buffer.from(bytes).toString('latin1');
    let obj = -1;
    for (let k = 0; k < nth; k++) obj = s.indexOf(header, obj + 1);
    const at = s.indexOf('/Filter /FlateDecode', obj);
    return new Uint8Array(Buffer.from(`${s.slice(0, at)}/Filter [/Fl /Bogus]${s.slice(at + 20)}`, 'latin1'));
  };

  test('an earlier packet whose second filter fails still counts what it unpacked', () => {
    // The middle packet unpacks to 20 MiB and then fails: that work counts,
    // so the oldest 20 MiB packet is past the allowance.
    const bytes = makePdf([
      { objects: [[1, CAT], ...pages(['a']), [12, meta('Oldest Name', 20 * MiB)]], trailer: '/Root 1 0 R' },
      { objects: [[12, meta('Middle Name', 20 * MiB)]], trailer: '/Root 1 0 R' },
      { objects: [[12, meta('New Name')]], trailer: '/Root 1 0 R' },
    ], { version: '2.0' });
    const m = readMetadata(breakFilter(bytes, '\n12 0 obj', 2));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), []);
  });

  test('an earlier object stream whose second filter fails still counts what it unpacked', () => {
    const pad = (num) => [num, `(${' '.repeat(20 * MiB)})`];
    const bytes = makePdf([
      { objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['a'])], objStm: { num: 20, objects: [[10, '<< /Author (Oldest Name) >>'], pad(98)] }, xrefStream: 30, trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [], objStm: { num: 21, objects: [[10, '<< /Author (Middle Name) >>'], pad(97)] }, xrefStream: 31, trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [], objStm: { num: 22, objects: [[10, '<< /Author (New Name) >>']] }, xrefStream: 32, trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    const m = readMetadata(breakFilter(bytes, '\n21 0 obj', 1));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), []);
  });
});

// docx: Word's copy of the title in app.xml.
const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const app = (pairs, parts) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + `<HeadingPairs><vt:vector size="${pairs.length * 2}" baseType="variant">${pairs.map(([name, n]) => `<vt:variant><vt:lpstr>${name}</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>`).join('')}</vt:vector></HeadingPairs>`
  + `<TitlesOfParts><vt:vector size="${parts.length}" baseType="lpstr">${parts.map((p) => `<vt:lpstr>${p}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts></Properties>`;
const docx = (appXml) => writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
    + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>`
    + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Cur</dc:title></cp:coreProperties>`],
  ['docProps/app.xml', appXml],
].map(([name, data]) => ({ name, data, method: 8, ...T })));

describe("Word's copy of the title, fourth review", () => {
  test('headings under a pair named 标题 that counts three are not listed as copies of the title', () => {
    // A normal save keeps them, so the read-back must not look for them.
    const bytes = docx(app([['标题', 3]], ['Einleitung', 'Methoden', 'Ergebnis']));
    assert.deepEqual(readOfficeMetadata(bytes).titleCopies, []);
  });

  test('guard: a pair named 标题 that counts one is the copy of the title', () => {
    assert.deepEqual(readOfficeMetadata(docx(app([['标题', 1]], ['Stale']))).titleCopies, ['Stale']);
  });
});
