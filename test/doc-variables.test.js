// Word document variables (w:docVars in word/settings.xml) are hidden: no
// dialog shows them, only macros and DOCVARIABLE fields read them. Templates
// and document management systems keep paths there, such as the folder a
// document was filed in or the template it came from. A path in a variable
// is reported with the other local links, and "remove everything" shortens
// it to the file name; other variables stay as they are.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const FILED = 'C:\\Users\\vera.varley\\Documents\\Clients\\Hollins\\Engagement letter.docx';
const TEMPLATE = '\\\\fs01\\templates$\\vera.varley\\Letter.dotm';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8 })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');

const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Dear client</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`],
  ['word/settings.xml', `${XML}<w:settings ${W}><w:zoom w:percent="100"/><w:docVars>`
    + `<w:docVar w:name="FiledAs" w:val="${FILED}"/><w:docVar w:name="TemplatePath" w:val="${TEMPLATE}"/><w:docVar w:name="Office" w:val="Berlin"/>`
    + '</w:docVars><w:defaultTabStop w:val="708"/></w:settings>'],
]);

test('paths in document variables are reported as local links', () => {
  const w = readOfficeMetadata(docx()).warnings.find((x) => x.type === 'local-file-links');
  assert.ok(w, 'a local-file-links note');
  assert.equal(w.count, 2);
  assert.deepEqual(w.parts, ['word/settings.xml']);
  assert.ok(w.targets.includes(FILED));
});

test('remove everything shortens the paths in document variables and keeps the rest', () => {
  const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
  const s = text(out, 'word/settings.xml');
  assert.match(s, /<w:docVar w:name="FiledAs" w:val="Engagement letter.docx"\/>/);
  assert.match(s, /<w:docVar w:name="TemplatePath" w:val="Letter.dotm"\/>/);
  assert.match(s, /<w:docVar w:name="Office" w:val="Berlin"\/>/);
  assert.ok(!allText(out).includes('vera.varley'));
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'local-file-links'), undefined);
});

test('other saves keep document variables as they are', () => {
  const out = writeOfficeMetadata(docx(), { title: 'Letter' });
  assert.ok(text(out, 'word/settings.xml').includes(FILED));
});
