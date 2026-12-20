// Word files saved through the macOS text system (TextEdit, textutil and
// other Mac apps) carry docProps/meta.xml, outside the content types, with
// <generator>CocoaOOXMLWriter/2685.7</generator>. The notes name it, and
// "Remove everything" or a new "Made with" leaves it out; other saves keep
// it. Laid out as textutil -convert docx writes it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const GEN = 'CocoaOOXMLWriter/2685.7';
const META = `${XML}<meta xmlns="http://schemas.apple.com/cocoa/2006/metadata"><generator>${GEN}</generator></meta>`;

const docx = () => writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`],
  ['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Quincy Vantablack</dc:creator></cp:coreProperties>`],
  ['docProps/app.xml', `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>Glorbcorp Ltd</Company></Properties>`],
  ['docProps/meta.xml', META],
].map(([name, data]) => ({ name, data, method: 8, ...T })));

const metaOf = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'docProps/meta.xml').read());

test('the notes name the macOS text system that wrote the file', async () => {
  const w = readOfficeMetadata(docx()).warnings.find((x) => x.type === 'app-generator');
  assert.deepEqual(w?.generators, [GEN]);
  const doc = await openFile('letter.docx', docx());
  const note = doc.hidden.find((n) => n.type === 'app-generator');
  assert.match(note.text, /macOS text system that wrote it, CocoaOOXMLWriter\/2685\.7,/);
});

test('"Remove everything" leaves the generator out and the file still opens', async () => {
  const doc = await openFile('letter.docx', docx());
  const out = await doc.write({ removeAll: true, info: {} });
  assert.ok(!metaOf(out).includes(GEN));
  assert.ok(!metaOf(out).includes('generator'));
  const after = doc.reread(out);
  assert.equal(after.hidden.some((n) => n.type === 'app-generator'), false);
  assert.ok(hiddenGone(doc.hidden, after.hidden).includes('name of the macOS text system'));
});

test('a new "Made with" leaves it out; other changes keep it', () => {
  const made = writeOfficeMetadata(docx(), { app: { Application: 'Microsoft Office Word' } });
  assert.ok(!metaOf(made).includes(GEN));
  const titled = writeOfficeMetadata(docx(), { core: { title: 'Plan' } });
  assert.equal(metaOf(titled), META);
});
