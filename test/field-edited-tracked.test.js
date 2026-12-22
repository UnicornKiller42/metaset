// A field whose code was edited while tracking changes keeps the old part in
// w:delInstrText and the new part in w:instrText, side by side in one field.
// The field's code is the w:instrText alone; the deleted part is what it was.
// Mixing the two made a path out of both ("old.docxnew.docx") and wrote it
// into the field's live code.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

const run = (inner) => `<w:r>${inner}</w:r>`;
const fld = (type) => run(`<w:fldChar w:fldCharType="${type}"/>`);
// HYPERLINK "C:\Users\jane.doe\Docs\old.docx", edited to ...\new.docx.
const EDITED = `${fld('begin')}${run('<w:instrText xml:space="preserve"> HYPERLINK "C:\\\\Users\\\\jane.doe\\\\Docs\\\\</w:instrText>')}`
  + `<w:del w:id="1" w:author="Dana" w:date="2026-01-02T03:04:00Z">${run('<w:delInstrText>old</w:delInstrText>')}</w:del>`
  + `<w:ins w:id="2" w:author="Dana" w:date="2026-01-02T03:04:00Z">${run('<w:instrText>new</w:instrText>')}</w:ins>`
  + `${run('<w:instrText xml:space="preserve">.docx" </w:instrText>')}${fld('separate')}${run('<w:t>report</w:t>')}${fld('end')}`;

const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p>${EDITED}</w:p></w:body></w:document>`],
]);

const liveCode = (doc) => [...doc.matchAll(/<w:instrText[^>]*>([^<]*)<\/w:instrText>/g)].map((m) => m[1]).join('');
const deletedCode = (doc) => [...doc.matchAll(/<w:delInstrText[^>]*>([^<]*)<\/w:delInstrText>/g)].map((m) => m[1]).join('');

test('the edited field reports its own path, not one made of both versions', () => {
  const w = readOfficeMetadata(docx()).warnings.find((x) => x.type === 'local-file-links');
  assert.ok(w, 'a local-file-links note');
  assert.deepEqual(w.targets, ['C:\\Users\\jane.doe\\Docs\\new.docx']);
});

test('Remove everything shortens the live code and leaves the deleted part as it was', () => {
  const doc = text(writeOfficeMetadata(docx(), {}, { removeAll: true }), 'word/document.xml');
  assert.equal(liveCode(doc), ' HYPERLINK "new.docx" ');
  assert.equal(deletedCode(doc), 'old');
  assert.ok(!doc.includes('jane.doe'), 'the folder path is gone');
});
