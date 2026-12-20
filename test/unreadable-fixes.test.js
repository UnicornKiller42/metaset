// A part metaset can't read is copied as it is, also when a ticked name
// fix or a default cleanup would edit it: the save goes through, the
// readable parts get the new name, and the unreadable-part note says the
// name fixes can't reach that part.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata } from '../src/office.js';
import { writeZip, readZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const FILL = `<w:p><w:r><w:t>${'filler text '.repeat(40)}</w:t></w:r></w:p>`;

const ct = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>';
const rels = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
  + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;
const core = `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">`
  + '<dc:creator>Orla Testwright</dc:creator><cp:lastModifiedBy>Orla Testwright</cp:lastModifiedBy></cp:coreProperties>';
const ins = (id, who) => `<w:p><w:ins w:id="${id}" w:author="${who}"><w:r><w:t>x</w:t></w:r></w:ins></w:p>`;
const comments = (who, fill = FILL) => `${XML}<w:comments ${W}><w:comment w:id="0" w:author="${who}" w:initials="PQ"><w:p/></w:comment>${fill}</w:comments>`;
const people = (who) => `${XML}<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="${who}"/>${'<!-- x -->'.repeat(50)}</w15:people>`;

const docx = (extra, body = ins(1, 'Tamsin Vole')) => writeZip([
  ['[Content_Types].xml', ct], ['_rels/.rels', rels],
  ['word/document.xml', `${XML}<w:document ${W}><w:body>${body}${FILL}</w:body></w:document>`],
  ['docProps/core.xml', core],
  ...extra,
].map(([name, data]) => ({ name, data, method: 8, ...T })));

// All three property parts, each padded so it can be broken.
const PAD = `<!-- ${"filler text ".repeat(40)} -->`;
const propsDocx = () => {
  const types = ct.replace('</Types>', '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/><Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>');
  const pkg = rels.replace('</Relationships>', `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId4" Type="${R}/custom-properties" Target="docProps/custom.xml"/></Relationships>`);
  return writeZip([
    ['[Content_Types].xml', types], ['_rels/.rels', pkg],
    ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p/></w:body></w:document>`],
    ['docProps/core.xml', core.replace('</cp:coreProperties>', `<dc:title>Old Title</dc:title>${PAD}</cp:coreProperties>`)],
    ['docProps/app.xml', `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>Quillfeather Ltd</Company><Manager>Bram Ostley</Manager>${PAD}</Properties>`],
    ['docProps/custom.xml', `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Owner"><vt:lpwstr>Fenna Holloway</vt:lpwstr></property>${PAD}</Properties>`],
  ].map(([name, data]) => ({ name, data, method: 8, ...T })));
};

// Breaks a part's compressed data, as in a damaged download.
const broken = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  bytes.fill(0xff, e.rawEnd - 20, e.rawEnd - 4);
  return bytes;
};
const raw = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.rawEnd - 64, e.rawEnd));
};
const text = (bytes, name) => Buffer.from(readZip(bytes).entries.find((x) => x.name === name).read()).toString();
const save = async (bytes, changes) => {
  const doc = await openFile('report.docx', bytes);
  return { doc, out: doc.write({ core: {}, app: {}, custom: {}, ...changes }) };
};
const unreadableNote = (doc) => doc.hidden.find((n) => n.type === 'unreadable-part')?.text;

describe('a broken part that a ticked name fix would edit', () => {
  test('comments: the readable comments get the name, the broken part is copied', async () => {
    const bytes = broken(docx([['word/comments.xml', comments('Pell Quarrington')], ['word/commentsExtra.xml', comments('Pell Quarrington', '')]]), 'word/comments.xml');
    const { doc, out } = await save(bytes, { fixes: { 'comment-authors': { on: true, name: 'Zed Example' } } });
    assert.ok(doc.hidden.some((n) => n.fix?.id === 'comment-authors'), 'the fix is offered');
    assert.match(unreadableNote(doc), /^metaset couldn't read the comments,.* If you change the names on the comments or tracked changes, metaset can't change them in that part, so any name in it stays\.$/);
    assert.ok(raw(bytes, 'word/comments.xml').equals(raw(out, 'word/comments.xml')), 'copied byte for byte');
    assert.match(text(out, 'word/commentsExtra.xml'), /w:author="Zed Example"/);
    assert.doesNotMatch(text(out, 'word/commentsExtra.xml'), /Pell Quarrington/);
  });

  test('a list of people: the comments are renamed, the list is copied', async () => {
    const bytes = broken(docx([['word/comments.xml', comments('Pell Quarrington', '')], ['word/people.xml', people('Pell Quarrington')]]), 'word/people.xml');
    const { doc, out } = await save(bytes, { fixes: { 'comment-authors': { on: true, name: 'Zed Example' } } });
    assert.match(unreadableNote(doc), /^metaset couldn't read the list of people,.*so any name in it stays\.$/);
    assert.match(text(out, 'word/comments.xml'), /w:author="Zed Example"/);
    assert.ok(raw(bytes, 'word/people.xml').equals(raw(out, 'word/people.xml')));
  });

  test('a header with tracked changes: the main text is renamed, the header is copied', async () => {
    const hdr = `${XML}<w:hdr ${W}>${ins(2, 'Tamsin Vole')}${FILL}</w:hdr>`;
    const bytes = broken(docx([['word/header1.xml', hdr]]), 'word/header1.xml');
    const { doc, out } = await save(bytes, { fixes: { 'tracked-change-authors': { on: true, name: 'Zed Example' } } });
    assert.match(unreadableNote(doc), /^metaset couldn't read a header or footer,.*so any name in it stays\.$/);
    assert.match(text(out, 'word/document.xml'), /w:author="Zed Example"/);
    assert.doesNotMatch(text(out, 'word/document.xml'), /Tamsin Vole/);
    assert.ok(raw(bytes, 'word/header1.xml').equals(raw(out, 'word/header1.xml')));
  });

  test('a broken main text no longer stops "Remove everything"', async () => {
    const bytes = broken(docx([]), 'word/document.xml');
    const { out } = await save(bytes, { removeAll: true });
    assert.ok(raw(bytes, 'word/document.xml').equals(raw(out, 'word/document.xml')));
    assert.ok(!readOfficeMetadata(out).core.creator);
  });

  test('a broken core.xml with "Remove everything" is written anew, without the old names', async () => {
    const bytes = broken(docx([]), 'docProps/core.xml');
    const { doc, out } = await save(bytes, { removeAll: true });
    assert.doesNotMatch(unreadableNote(doc), /change the names/, 'no name-fix sentence for the properties');
    assert.doesNotMatch(text(out, 'docProps/core.xml'), /Orla Testwright/);
  });
});

describe('a broken properties part', () => {
  const has = (bytes, name) => readZip(bytes).entries.some((x) => x.name === name);
  const KEEP = /so none of the old values carry over; otherwise it keeps them unchanged\.$/;

  test('core.xml: kept until a core property changes, then written anew', async () => {
    const bytes = broken(propsDocx(), 'docProps/core.xml');
    const doc = await openFile('report.docx', bytes);
    const note = unreadableNote(doc);
    assert.match(note, /^metaset couldn't read the main document properties, such as the title and author, so it can't show them\. If you change one of them or remove everything, metaset writes them anew from what you set/);
    assert.match(note, KEEP);
    assert.doesNotMatch(note, /keeps it unchanged in the new copy/);
    assert.ok(raw(bytes, 'docProps/core.xml').equals(raw(doc.write({}), 'docProps/core.xml')), 'no change: copied');
    const out = doc.write({ info: { title: 'New Title' } });
    assert.match(text(out, 'docProps/core.xml'), /<dc:title>New Title<\/dc:title>/);
    assert.doesNotMatch(text(out, 'docProps/core.xml'), /Orla Testwright|Old Title/);
  });

  test('app.xml: kept until an application property changes, then written anew', async () => {
    const bytes = broken(propsDocx(), 'docProps/app.xml');
    const doc = await openFile('report.docx', bytes);
    assert.match(unreadableNote(doc), /^metaset couldn't read the application properties, such as the company and manager,.*If you change one of them or remove everything, metaset writes them anew/);
    assert.ok(raw(bytes, 'docProps/app.xml').equals(raw(doc.write({ info: { title: 'New Title' } }), 'docProps/app.xml')), 'a core change: copied');
    const out = doc.write({ info: { Company: 'Inkwell Co' } });
    assert.match(text(out, 'docProps/app.xml'), /<Company>Inkwell Co<\/Company>/);
    assert.doesNotMatch(text(out, 'docProps/app.xml'), /Bram Ostley|Quillfeather/);
    assert.doesNotMatch(text(doc.write({ removeAll: true }), 'docProps/app.xml'), /Bram Ostley|Quillfeather/);
  });

  test('custom.xml: left out with "Remove everything", written anew when one is added', async () => {
    const bytes = broken(propsDocx(), 'docProps/custom.xml');
    const doc = await openFile('report.docx', bytes);
    const note = unreadableNote(doc);
    assert.match(note, /^metaset couldn't read the custom properties, so it can't show them\. If you remove everything, metaset leaves them out; if you change or add one, it writes them anew from what you set/);
    assert.match(note, KEEP);
    assert.ok(!has(doc.write({ removeAll: true }), 'docProps/custom.xml'));
    const out = doc.write({ info: { 'custom: Project': 'Larch' } });
    assert.match(text(out, 'docProps/custom.xml'), /Larch/);
    assert.doesNotMatch(text(out, 'docProps/custom.xml'), /Fenna Holloway/);
  });

  test('a broken properties part next to a broken comments part gets both sentences', async () => {
    const bytes = broken(broken(docx([['word/comments.xml', comments('Pell Quarrington')]]), 'word/comments.xml'), 'docProps/core.xml');
    const note = unreadableNote(await openFile('report.docx', bytes));
    assert.match(note, /^metaset couldn't read the comments, so it can't tell whether that part names anyone\. metaset keeps it unchanged in the new copy\. If you change the names.*so any name in it stays\. metaset couldn't read the main document properties/);
  });
});
