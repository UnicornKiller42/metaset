// "Remove everything" also reaches the names in an embedded document's
// comments, tracked changes and list of people (the workbook behind a
// chart, a deck pasted into a report), two levels deep: they become
// "Author", as Word writes when it removes personal information. What the
// comments say and the changes themselves stay. Other saves keep the names,
// and the note says which save does what.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const TC = 'tc={6A2B0000-0001-0000-0000-000000000000}';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const types = (main) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
  + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
  + '<Default Extension="pptx" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/></Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const INS = '<w:ins w:id="7" w:author="Tamsin Vole" w:date="2021-01-01T00:00:00Z"><w:r><w:t>Hello</w:t></w:r></w:ins>';
const docx = (extra = [], creator = '', body = INS) => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p>${body}</w:p></w:body></w:document>`],
  ...(creator ? [['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${creator}</dc:creator></cp:coreProperties>`]] : []),
  ...extra,
]);
// A Word document with a comment, a tracked change and people.xml with an account.
const chatty = (creator = '') => docx([
  ['word/comments.xml', `${XML}<w:comments ${W}><w:comment w:id="0" w:author="Pell Quarrington" w:initials="PQ"><w:p><w:r><w:t>Check the totals</w:t></w:r></w:p></w:comment></w:comments>`],
  ['word/people.xml', `${XML}<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Pell Quarrington"><w15:presenceInfo w15:providerId="AD" w15:userId="S::pell@quarry.example::1234"/></w15:person><w15:person w15:author="Ivo Brackenbury"><w15:presenceInfo w15:providerId="AD" w15:userId="S::ivo@quarry.example::5678"/></w15:person></w15:people>`],
], creator);

const xlsx = () => zip([
  ['[Content_Types].xml', types('xl/workbook.xml')], ['_rels/.rels', rels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Sheet1" sheetId="1"/></sheets></workbook>`],
  ['xl/worksheets/sheet1.xml', `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`],
  ['xl/comments1.xml', `${XML}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Nora Notewright</author><author>${TC}</author></authors><commentList>`
    + '<comment ref="A1" authorId="0"><text><r><rPr><b/></rPr><t>Nora Notewright:</t></r><r><t xml:space="preserve">\nold note</t></r></text></comment></commentList></comments>'],
  ['xl/persons/person.xml', `${XML}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Theo Threadman" id="{22222222-2222-2222-2222-222222222222}" userId="theo@threads.example" providerId="AD"/></personList>`],
  ['xl/revisions/revisionHeaders.xml', `${XML}<headers xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}" guid="{AAAAAAAA-0000-0000-0000-000000000001}"><header guid="{AAAAAAAA-0000-0000-0000-000000000001}" dateTime="2021-02-03T04:05:06" maxSheetId="2" userName="Rhea Revisor" r:id="rId1"><sheetIdMap count="1"><sheetId val="1"/></sheetIdMap></header></headers>`],
  ['xl/revisions/userNames.xml', `${XML}<users xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1"><userInfo guid="{BBBBBBBB-0000-0000-0000-000000000001}" name="Rhea Revisor" id="123" dateTime="2021-02-03T04:05:06"/></users>`],
  ['xl/revisions/revisionLog1.xml', `${XML}<revisions xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><rcmt sheetId="1" cell="A1" guid="{CCCCCCCC-0000-0000-0000-000000000001}" action="add" author="Rhea Revisor"/><rdn rId="2" localSheetId="1" customView="1" name="Print_Area" oldFunction="1"/></revisions>`],
]);

const pptx = () => zip([
  ['[Content_Types].xml', types('ppt/presentation.xml')], ['_rels/.rels', rels('ppt/presentation.xml')],
  ['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`],
  ['ppt/commentAuthors.xml', `${XML}<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="1" name="Saul Slidewell" initials="SS" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`],
  ['ppt/authors.xml', `${XML}<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:author id="{11111111-1111-1111-1111-111111111111}" name="Saul Slidewell" initials="SS" userId="saul@slides.example" providerId="AD"/></p188:authorLst>`],
]);

// The outer document has no tracked changes of its own.
const outer = (inner, name = 'word/embeddings/Inner.docx') => docx([[name, inner]], 'Orla Testwright', '<w:r><w:t>Hello</w:t></w:r>');
const entries = (bytes) => readZip(bytes).entries;
const inner = (bytes, name) => entries(bytes).find((e) => e.name === name).read();
const allText = (bytes) => entries(bytes).map((e) => {
  const d = e.read();
  return d[0] === 0x50 && d[1] === 0x4b ? allText(d) : `${e.name}\n${new TextDecoder().decode(d)}`;
}).join('\n');
const embeddedNote = (ws) => ws.find((w) => w.type === 'embedded-documents');

describe('Remove everything', () => {
  test('an embedded Word document: comments, tracked changes and people.xml say "Author"', () => {
    const out = writeOfficeMetadata(outer(chatty('Gus Inkerman')), {}, { removeAll: true });
    const text = allText(out);
    for (const name of ['Pell Quarrington', 'Tamsin Vole', 'Ivo Brackenbury', 'pell@quarry.example', 'ivo@quarry.example', 'Gus Inkerman']) assert.ok(!text.includes(name), name);
    const d = inner(out, 'word/embeddings/Inner.docx');
    const part = (n) => new TextDecoder().decode(inner(d, n));
    assert.match(part('word/comments.xml'), /<w:comment w:id="0" w:author="Author" w:initials="A"><w:p><w:r><w:t>Check the totals<\/w:t>/);
    assert.match(part('word/document.xml'), /<w:ins w:id="7" w:author="Author" w:date="2021-01-01T00:00:00Z"><w:r><w:t>Hello/, 'the change stays tracked');
    assert.equal(part('word/people.xml'), `${XML}<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Author"/></w15:people>`);
    assert.equal(embeddedNote(readOfficeMetadata(out).warnings), undefined, 'nothing left to report');
  });

  test('an embedded workbook: notes, people and the revision history say "Author"', () => {
    const out = writeOfficeMetadata(outer(xlsx(), 'word/embeddings/Microsoft_Excel_Worksheet.xlsx'), {}, { removeAll: true });
    const text = allText(out);
    for (const name of ['Nora Notewright', 'Theo Threadman', 'theo@threads.example', 'Rhea Revisor']) assert.ok(!text.includes(name), name);
    const d = inner(out, 'word/embeddings/Microsoft_Excel_Worksheet.xlsx');
    const part = (n) => new TextDecoder().decode(inner(d, n));
    assert.ok(part('xl/comments1.xml').includes(`<author>Author</author><author>${TC}</author>`), 'the tc= link stays');
    assert.match(part('xl/comments1.xml'), /<t>Author:<\/t>/);
    assert.match(part('xl/revisions/revisionHeaders.xml'), /maxSheetId="2" userName="Author" r:id="rId1"/);
    assert.match(part('xl/revisions/userNames.xml'), /name="Author" id="123"/);
    assert.match(part('xl/revisions/revisionLog1.xml'), /author="Author"\/><rdn rId="2" localSheetId="1" customView="1" name="Print_Area"/, 'a defined name keeps its name');
  });

  test('an embedded deck: comment authors say "Author"', () => {
    const out = writeOfficeMetadata(outer(pptx(), 'word/embeddings/Deck.pptx'), {}, { removeAll: true });
    const text = allText(out);
    assert.ok(!text.includes('Saul Slidewell') && !text.includes('saul@slides.example'));
  });

  test('two levels down too', () => {
    const mid = docx([['word/embeddings/Deeper.docx', chatty()]]);
    const out = writeOfficeMetadata(outer(mid, 'word/embeddings/Mid.docx'), {}, { removeAll: true });
    assert.ok(!allText(out).includes('Pell Quarrington'));
  });

  test('the notes before and after', async () => {
    const bytes = outer(chatty('Gus Inkerman'));
    const doc = await openFile('outer.docx', bytes);
    const note = doc.hidden.find((n) => n.type === 'embedded-documents');
    assert.match(note.text, /name Pell Quarrington, Tamsin Vole, Ivo Brackenbury; “Remove everything” puts “Author” in their place, and other saves keep them\./);
    assert.ok(!/\bsafe/i.test(note.text));
    assert.ok(!/stay in the embedded/.test(note.text));
    const after = doc.reread(await doc.write({ removeAll: true, info: {} }));
    assert.equal(after.hidden.some((n) => n.type === 'embedded-documents'), false);
    assert.ok(hiddenGone(doc.hidden, after.hidden).includes('metadata of embedded documents'));
  });
});

describe('other saves', () => {
  test('keep the names, and the note still lists them', async () => {
    const bytes = outer(chatty(''));
    const out = writeOfficeMetadata(bytes, { core: { title: 'Plan' } });
    assert.deepEqual(entries(out).find((e) => e.name === 'word/embeddings/Inner.docx').read(), inner(bytes, 'word/embeddings/Inner.docx'), 'copied as it is');
    const w = embeddedNote(readOfficeMetadata(out).warnings);
    assert.deepEqual(w.keptNames, ['Pell Quarrington', 'Tamsin Vole', 'Ivo Brackenbury']);
    const doc = await openFile('outer.docx', bytes);
    const after = doc.reread(await doc.write({ info: { title: 'Plan' } }));
    assert.ok(after.hidden.find((n) => n.type === 'embedded-documents').keptOnly);
  });

  test('an embedded document with metadata loses it but keeps its comment names', () => {
    const out = writeOfficeMetadata(outer(chatty('Gus Inkerman')), { core: { title: 'Plan' } });
    const text = allText(out);
    assert.ok(!text.includes('Gus Inkerman'));
    assert.ok(text.includes('Pell Quarrington') && text.includes('pell@quarry.example'));
  });
});
