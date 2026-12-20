// In a workbook with threaded comments, xl/comments*.xml lists each linked
// note's author as "tc={GUID}": a placeholder that ties the note to its
// threaded comment (the real author is in xl/persons). It is not a name, so
// the notes don't list it, here or for a workbook embedded in a document;
// the "Change the name" fix renames the real names and leaves it alone.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TC = 'tc={6A2B0000-0001-0000-0000-000000000000}';
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const types = (main, extra = '') => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/>${extra}</Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const xlsx = () => zip([
  ['[Content_Types].xml', types('xl/workbook.xml')],
  ['_rels/.rels', rels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Sheet1" sheetId="1"/></sheets></workbook>`],
  ['xl/worksheets/sheet1.xml', `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`],
  ['xl/comments1.xml', `${XML}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Nora Notewright</author><author>${TC}</author></authors><commentList>`
    + '<comment ref="A1" authorId="0"><text><r><rPr><b/></rPr><t>Nora Notewright:</t></r><r><t xml:space="preserve">\nold note</t></r></text></comment>'
    + `<comment ref="B2" authorId="1"><text><t>[Threaded comment] Your version of Excel allows you to read this threaded comment.</t></text></comment></commentList></comments>`],
  ['xl/threadedComments/threadedComment1.xml', `${XML}<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B2" dT="2024-01-01T00:00:00.00" personId="{22222222-2222-2222-2222-222222222222}" id="{6A2B0000-0001-0000-0000-000000000000}"><text>new style</text></threadedComment></ThreadedComments>`],
  ['xl/persons/person.xml', `${XML}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Theo Threadman" id="{22222222-2222-2222-2222-222222222222}" userId="theo@example.com" providerId="AD"/></personList>`],
]);

const docxWith = (inner) => zip([
  ['[Content_Types].xml', types('word/document.xml', '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>')],
  ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', inner],
]);
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

test('the notes list the comment author by name, not the tc= placeholder', () => {
  const m = readOfficeMetadata(xlsx());
  const authors = m.warnings.find((w) => w.type === 'comment-authors');
  assert.deepEqual(authors.names, ['Nora Notewright']);
  assert.ok(authors.parts.includes('xl/comments1.xml'));
  assert.deepEqual(m.warnings.find((w) => w.type === 'people').names, ['Theo Threadman']);
  assert.ok(!JSON.stringify(m.warnings).includes('tc='));
});

test('a workbook embedded in a document: the kept names leave out the placeholder', () => {
  const m = readOfficeMetadata(docxWith(xlsx()));
  const w = m.warnings.find((x) => x.type === 'embedded-documents');
  assert.deepEqual(w.keptNames.sort(), ['Nora Notewright', 'Theo Threadman']);
  assert.ok(!w.message.includes('tc='), w.message);
});

test('Change the name: the real name is replaced, the tc= link to the threaded comment is kept', () => {
  const out = writeOfficeMetadata(xlsx(), {}, { commentAuthors: 'Ann Other' });
  const c = part(out, 'xl/comments1.xml');
  assert.match(c, new RegExp(`<authors><author>Ann Other</author><author>${TC.replace(/[{}]/g, '\\$&')}</author></authors>`));
  assert.match(c, /<t>Ann Other:<\/t>/);
  assert.match(c, /authorId="1"><text><t>\[Threaded comment\]/);
  assert.match(part(out, 'xl/persons/person.xml'), /displayName="Ann Other" id="\{22222222-2222-2222-2222-222222222222\}"/);
  assert.match(part(out, 'xl/threadedComments/threadedComment1.xml'), /personId="\{22222222-2222-2222-2222-222222222222\}" id="\{6A2B0000-0001-0000-0000-000000000000\}"/);
  const after = readOfficeMetadata(out);
  assert.deepEqual(after.warnings.find((w) => w.type === 'comment-authors').names, ['Ann Other']);
});
