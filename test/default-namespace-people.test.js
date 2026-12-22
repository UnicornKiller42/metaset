// The notes on comment authors, tracked changes and lists of people looked
// for prefixed tags with double-quoted attributes only (<w:comment
// w:author="...">). A part written with the main namespace as the default
// (<comment w:author="...">), or with single quotes, got no note, so the
// names went unreported, though the name fixes rename them all. The same
// held for Excel's xl/persons and PowerPoint's change history.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PNS = 'http://schemas.openxmlformats.org/presentationml/2006/main';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<document xmlns="${WNS}" xmlns:w="${WNS}"><body><p><ins w:id="1" w:author="Tracy Tracker" w:date="2021-01-01T00:00:00Z"><r><t>new</t></r></ins><del w:id='2' w:author='Dora Deleter'><r><delText>old</delText></r></del></p></body></document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/></Relationships>`],
  ['word/comments.xml', `${XML}<comments xmlns="${WNS}" xmlns:w="${WNS}"><comment w:id="0" w:author="Cora Commenter" w:initials="CC"><p><r><t>Hm</t></r></p></comment><w:comment w:id='1' w:author='Quinn Quote'/></comments>`],
  ['word/people.xml', `${XML}<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author='Pia Person'/></w15:people>`],
]);
const pptx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
  ['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="${PNS}"/>`],
  ['ppt/commentAuthors.xml', `${XML}<cmAuthorLst xmlns="${PNS}"><cmAuthor id="0" name="Sam Slides" initials="SS" lastIdx="1" clrIdx="0"/></cmAuthorLst>`],
]);
const xlsx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`],
  ['xl/persons/person.xml', `${XML}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName='Tess Thread' id='{1}' userId='tess@example.com' providerId='AD'/></personList>`],
]);
const names = (bytes, type) => readOfficeMetadata(bytes).warnings.filter((w) => w.type === type).flatMap((w) => w.names);

test('Word comment authors in a default-namespace or single-quoted part are reported', () => {
  assert.deepEqual(names(docx(), 'comment-authors'), ['Cora Commenter', 'Quinn Quote']);
});

test('Word tracked-change authors in a default-namespace part are reported', () => {
  assert.deepEqual(names(docx(), 'tracked-change-authors'), ['Tracy Tracker', 'Dora Deleter']);
});

test('people.xml with single-quoted names is reported with the names', () => {
  assert.deepEqual(names(docx(), 'people'), ['Pia Person']);
});

test('PowerPoint comment authors in a default-namespace part are reported', () => {
  assert.deepEqual(names(pptx(), 'comment-authors'), ['Sam Slides']);
});

test('Excel people with single-quoted names are reported with the names', () => {
  assert.deepEqual(names(xlsx(), 'people'), ['Tess Thread']);
});

test('the name fixes reach every name the notes now report', () => {
  const out = writeOfficeMetadata(docx(), {}, { commentAuthors: 'Pat New', trackedChangeAuthors: 'Pat New' });
  const all = readZip(out).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
  for (const old of ['Cora Commenter', 'Quinn Quote', 'Tracy Tracker', 'Dora Deleter']) assert.ok(!all.includes(old), `${old} gone`);
  const slides = writeOfficeMetadata(pptx(), {}, { commentAuthors: 'Pat New' });
  assert.ok(!readZip(slides).entries.some((e) => new TextDecoder().decode(e.read()).includes('Sam Slides')));
});
