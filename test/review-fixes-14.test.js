// The notes on dates and parts metaset can't read can go away on a save
// (the date is changed, or a broken properties part is written anew); the
// list of what the saved copy no longer has then names them in words, not
// by their internal kind.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const PAD = `<!-- ${'filler text '.repeat(40)} -->`;

const docx = (coreExtra) => writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
    + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p/></w:body></w:document>`],
  ['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/">`
    + `<dc:creator>Orla Testwright</dc:creator>${coreExtra}${PAD}</cp:coreProperties>`],
].map(([name, data]) => ({ name, data, method: 8, ...T })));

const goneAfter = async (bytes, changes) => {
  const doc = await openFile('report.docx', bytes);
  const after = doc.reread(doc.write({ info: {}, ...changes }));
  return { doc, gone: hiddenGone(doc.hidden, after.hidden) };
};

test('a date metaset could not read, removed on save: named in words', async () => {
  const { doc, gone } = await goneAfter(docx('<dcterms:created>sometime in spring</dcterms:created>'), { removeAll: true });
  assert.ok(doc.hidden.some((n) => n.type === 'bad-date'));
  assert.deepEqual(gone, ['unreadable dates']);
});

test('a broken core.xml written anew: named in words', async () => {
  const bytes = docx('');
  const e = readZip(bytes).entries.find((x) => x.name === 'docProps/core.xml');
  bytes.fill(0xff, e.rawEnd - 20, e.rawEnd - 4);
  const { doc, gone } = await goneAfter(bytes, { removeAll: true });
  assert.ok(doc.hidden.some((n) => n.type === 'unreadable-part'));
  assert.deepEqual(gone, ['unreadable parts']);
});
