// A field deleted while tracking changes keeps its code in w:delInstrText
// instead of w:instrText, inside the w:del, until someone accepts the
// deletion. An INCLUDEPICTURE or HYPERLINK there still names the file on the
// author's computer. Its path is reported with the other local links, and
// "Remove everything" shortens it to the file name; the deletion stays tracked.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const PIC = 'C:\\Users\\jane.doe\\Pictures\\Logos\\logo.png';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
// A path as Word writes it in a field code: every backslash doubled.
const code = (p) => p.replace(/\\/g, '\\\\');

const run = (inner) => `<w:r>${inner}</w:r>`;
const fld = (type) => run(`<w:fldChar w:fldCharType="${type}"/>`);
// Word splits the code over two runs here, as it often does.
const DELETED = '<w:del w:id="3" w:author="Dana Deleter" w:date="2026-01-02T03:04:00Z">'
  + `${fld('begin')}${run(`<w:delInstrText xml:space="preserve"> INCLUDEPICTURE "${code(PIC.slice(0, 20))}</w:delInstrText>`)}`
  + `${run(`<w:delInstrText xml:space="preserve">${code(PIC.slice(20))}" \\* MERGEFORMATINET </w:delInstrText>`)}`
  + `${fld('separate')}${run('<w:delText>logo</w:delText>')}${fld('end')}</w:del>`;

const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p>${DELETED}</w:p></w:body></w:document>`],
]);

test('the path in a deleted field is reported', () => {
  const w = readOfficeMetadata(docx()).warnings.find((x) => x.type === 'local-file-links');
  assert.ok(w, 'a local-file-links note');
  assert.deepEqual(w.targets, [PIC]);
  assert.deepEqual(w.parts, ['word/document.xml']);
});

test('Remove everything shortens it and keeps the deletion tracked', () => {
  const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
  const doc = text(out, 'word/document.xml');
  assert.ok(!doc.includes('jane.doe'), 'the folder path is gone');
  assert.ok(doc.includes('<w:delInstrText xml:space="preserve"> INCLUDEPICTURE "logo.png" \\* MERGEFORMATINET </w:delInstrText>'), doc);
  assert.match(doc, /<w:del w:id="3" w:author="Dana Deleter"[^>]*>.*<w:delText>logo<\/w:delText>.*<\/w:del>/);
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'local-file-links'), undefined);
});
