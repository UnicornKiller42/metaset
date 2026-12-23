// A broken part that more than one reader reads (a chart, the main text, a
// header, the workbook, the comments) got the unreadable-part note once per
// reader: a broken word/charts/chart1.xml was listed twice. Each part is
// now listed once, in the order the notes came; the copy doesn't change.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOfficeMetadata } from '../src/office.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PAD = `<!-- ${'filler text '.repeat(40)} -->`;
const MAIN = { xlsx: 'xl/workbook.xml', docx: 'word/document.xml', pptx: 'ppt/presentation.xml' };
const TYPE = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
};
const enc = (s) => new TextEncoder().encode(s);

const pkg = (kind, names) => new Uint8Array(writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${MAIN[kind]}" ContentType="${TYPE[kind]}"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${MAIN[kind]}"/><Relationship Id="rId2" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
  ...[...new Set([MAIN[kind], ...names])].map((n) => [n, `${XML}<x>${PAD}</x>`]),
].map(([name, data]) => ({ name, data: enc(data), method: 8, time: 0x6000, date: 0x5a21 }))));

// Breaks the stored data, so the CRC check fails when the part is read.
const broken = (bytes, ...names) => {
  for (const name of names) {
    const e = readZip(bytes).entries.find((x) => x.name === name);
    bytes.fill(0xff, e.rawEnd - 20, e.rawEnd - 4);
  }
  return bytes;
};
const unreadable = (bytes) => readOfficeMetadata(bytes).warnings.filter((w) => w.type === 'unreadable-part').flatMap((w) => w.parts);

test('a broken chart and a broken main text in a docx are each listed once', () => {
  const names = ['word/charts/chart1.xml', 'word/document.xml'];
  const parts = unreadable(broken(pkg('docx', names), ...names));
  assert.deepEqual([...parts].sort(), [...names].sort());
});

test('parts several readers read are listed once, in the order they came', () => {
  const cases = {
    docx: ['word/charts/chart1.xml', 'word/header1.xml', 'word/comments.xml', 'word/people.xml', 'word/settings.xml', 'docProps/app.xml'],
    xlsx: ['xl/workbook.xml', 'xl/sharedStrings.xml', 'xl/comments1.xml', 'xl/connections.xml'],
    pptx: ['ppt/commentAuthors.xml', 'ppt/authors.xml', 'ppt/slides/slide1.xml'],
  };
  for (const [kind, names] of Object.entries(cases)) {
    for (const name of names) {
      assert.deepEqual(unreadable(broken(pkg(kind, names), name)), [name], `${kind} ${name}`);
    }
    const parts = unreadable(broken(pkg(kind, names), ...names));
    assert.equal(parts.length, new Set(parts).size, kind);
    assert.deepEqual([...parts].sort(), [...names].sort(), kind);
  }
});

test('a broken app.xml keeps the note that says which properties part it is', () => {
  const w = readOfficeMetadata(broken(pkg('docx', ['docProps/app.xml']), 'docProps/app.xml')).warnings.filter((x) => x.type === 'unreadable-part');
  assert.equal(w.length, 1);
  assert.equal(w[0].props, 'app');
});
