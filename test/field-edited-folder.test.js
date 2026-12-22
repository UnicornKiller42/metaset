// A field edited while tracking changes keeps what was taken out of its code
// in w:delInstrText. When that is part of a folder (the user's name in
// C:\Users\jane.doe\...), the deleted part names it though the field's code
// (w:instrText) does not: the path the field had before the edit is
// reported, and Remove everything takes the folder out of the deleted part
// too. A deleted part of the file name stays, as file names do.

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
const instr = (s) => run(`<w:instrText xml:space="preserve">${s}</w:instrText>`);
const del = (id, s) => `<w:del w:id="${id}" w:author="Dana" w:date="2026-01-02T03:04:00Z">${run(`<w:delInstrText xml:space="preserve">${s}</w:delInstrText>`)}</w:del>`;
const ins = (id, s) => `<w:ins w:id="${id}" w:author="Dana" w:date="2026-01-02T03:04:00Z">${instr(s)}</w:ins>`;
const field = (...code) => `${fld('begin')}${code.join('')}${fld('separate')}${run('<w:t>report</w:t>')}${fld('end')}`;

const docx = (body) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p>${body}</w:p></w:body></w:document>`],
]);
const targets = (bytes) => readOfficeMetadata(bytes).warnings.find((x) => x.type === 'local-file-links')?.targets ?? [];
const codes = (doc, tag) => [...doc.matchAll(new RegExp(`<w:${tag}[^>]*>([^<]*)</w:${tag}>`, 'g'))].map((m) => m[1]).join('|');
const removeAll = (bytes) => text(writeOfficeMetadata(bytes, {}, { removeAll: true }), 'word/document.xml');

// HYPERLINK "C:\Users\jane.doe\Docs\a.docx", the user's folder edited to jdoe.
const USER = field(instr(' HYPERLINK "C:\\\\Users\\\\'), del(1, 'jane.doe'), ins(2, 'jdoe'), instr('\\\\Docs\\\\a.docx" '));
// Two edits: Users\jane.doe\Old Docs\v1.docx to Users\jdoe\Docs\v2.docx.
const TWICE = field(instr(' HYPERLINK "C:\\\\Users\\\\'), del(1, 'jane.doe\\\\Old '), ins(2, 'jdoe\\\\'), instr('Docs\\\\v'),
  del(3, '1'), ins(4, '2'), instr('.docx" '));

test('the path the field had before the edit is reported when its folder differs', () => {
  assert.deepEqual([...targets(docx(USER))].sort(), ['C:\\Users\\jane.doe\\Docs\\a.docx', 'C:\\Users\\jdoe\\Docs\\a.docx']);
  assert.deepEqual([...targets(docx(TWICE))].sort(), ['C:\\Users\\jane.doe\\Old Docs\\v1.docx', 'C:\\Users\\jdoe\\Docs\\v2.docx']);
});

test('Remove everything takes the folder out of the deleted parts too', () => {
  const doc = removeAll(docx(USER));
  assert.ok(!doc.includes('jane.doe'), doc);
  assert.equal(codes(doc, 'instrText'), ' HYPERLINK "a.docx" ||');
  assert.equal(codes(doc, 'delInstrText'), '');
  const two = removeAll(docx(TWICE));
  assert.ok(!two.includes('jane.doe') && !two.includes('Old'), two);
  assert.equal(codes(two, 'delInstrText'), '|1', 'the deleted part of the file name stays');
  assert.deepEqual(targets(writeOfficeMetadata(docx(TWICE), {}, { removeAll: true })), []);
});

test('a field whose whole code was replaced loses both folders', () => {
  const doc = removeAll(docx(field(del(1, ' INCLUDEPICTURE "C:\\\\Users\\\\jane.doe\\\\a.png" '), ins(2, ' HYPERLINK "D:\\\\Work\\\\b.docx" '))));
  assert.ok(!doc.includes('jane.doe') && !doc.includes('Work'), doc);
  assert.equal(codes(doc, 'delInstrText'), ' INCLUDEPICTURE "a.png" ');
  assert.equal(codes(doc, 'instrText'), ' HYPERLINK "b.docx" ');
});
