// Opt-in fixes for the names hidden elsewhere: comment authors, attached
// files and scripts in PDFs; comment authors, tracked-change authors and the
// thumbnail in Office files. Each is off unless asked for. The checks: the
// old names are in no byte of the output (inflated streams and zip entries
// included), the file still opens (pdf.js with the same pages; unzip -t and
// textutil for Office), and Office parts the fix does not touch are copied
// byte for byte.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, rmSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata, packageTexts, OfficeError } from '../src/office.js';
import { readZip } from '../src/zip.js';
import { openFile, fixOptions, fixHint, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages, stream, findValue, assertAbsent, openPdf } from './helpers.js';

const byType = (warnings) => Object.fromEntries(warnings.map((w) => [w.type, w]));
const latin1 = (b) => Buffer.from(b).toString('latin1');

// ---------------------------------------------------------------- PDF fixture

// One page with: a highlight by Annika Annotator with its popup (which has
// a /T too), a reply by Rolf Replier, a file attachment annotation with its
// popup, and a link that runs a script. The catalog has an embedded file, a
// document script, a script as OpenAction and one in /AA.
function namesPdf() {
  const ps = pages(['Fix names'], { flate: true }).map(([n, b]) => (n === 3
    ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R 11 0 R 12 0 R 14 0 R 15 0 R 16 0 R]')]
    : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles 20 0 R /JavaScript 30 0 R >> /OpenAction 32 0 R /AA << /WC 33 0 R >> >>'],
      ...ps,
      [10, '<< /Type /Annot /Subtype /Highlight /Rect [72 690 300 720] /QuadPoints [72 720 300 720 72 690 300 690] /T (Annika Annotator) /M (D:20210304050607Z) /Contents (Check this wording) /Popup 12 0 R >>'],
      [11, '<< /Type /Annot /Subtype /Text /Rect [300 700 320 720] /T (Rolf Replier) /M (D:20210305060708Z) /CreationDate (D:20210305060000Z) /Contents (Done and dusted) /IRT 10 0 R /RT /R >>'],
      [12, '<< /Type /Annot /Subtype /Popup /Parent 10 0 R /Rect [320 600 500 700] /T (Annika Annotator) >>'],
      [14, '<< /Type /Annot /Subtype /FileAttachment /Rect [500 700 520 720] /T (Annika Annotator) /M (D:20210306070809Z) /FS 23 0 R /Popup 15 0 R /Contents (attached-notes.txt) >>'],
      [15, '<< /Type /Annot /Subtype /Popup /Parent 14 0 R /Rect [520 600 600 700] >>'],
      [16, '<< /Type /Annot /Subtype /Link /Rect [72 600 200 620] /Border [0 0 0] /A 34 0 R >>'],
      [20, '<< /Names [(secret-budget.xlsx) 21 0 R] >>'],
      [21, '<< /Type /Filespec /F (secret-budget.xlsx) /UF (secret-budget.xlsx) /EF << /F 22 0 R >> >>'],
      [22, stream('/Type /EmbeddedFile /Params << /CreationDate (D:20190102030405Z) /Size 20 >>', 'embedded-secret-data', { flate: true })],
      [23, '<< /Type /Filespec /F (attached-notes.txt) /EF << /F 24 0 R >> >>'],
      [24, stream('/Type /EmbeddedFile', 'attached-note-data', { flate: true })],
      [30, '<< /Names [(init) 31 0 R] >>'],
      [31, "<< /S /JavaScript /JS (app.alert\\('scripty-one'\\)) >>"],
      [32, "<< /S /JavaScript /JS (app.alert\\('scripty-two'\\)) >>"],
      [33, "<< /S /JavaScript /JS (app.alert\\('scripty-three'\\)) >>"],
      [34, "<< /S /JavaScript /JS (app.alert\\('scripty-four'\\)) >>"],
      [70, "<< /Author (Old Author) /ModDate (D:20210307080910Z) >>"],
    ],
    trailer: '/Root 1 0 R /Info 70 0 R',
  }]);
}

// Page count and the annotations pdf.js sees: [{ subtype, title, contents }].
async function pdfjsAnnots(bytes) {
  const doc = await openPdf(bytes);
  try {
    const page = await doc.getPage(1);
    const annots = await page.getAnnotations();
    const attachments = await doc.getAttachments();
    return {
      pages: doc.numPages,
      annots: annots.map((a) => ({ subtype: a.subtype, title: a.titleObj?.str ?? '', contents: a.contentsObj?.str ?? '' })),
      attachments: attachments ? Object.keys(attachments) : [],
    };
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

const OLD_ANNOT_NAMES = ['Annika Annotator', 'Rolf Replier'];
const OLD_ANNOT_DATES = ['20210304050607', '20210305060708', '20210305060000', '20210306070809'];

describe('PDF fixes', () => {
  test('without options nothing changes: comments, attachments and scripts stay', () => {
    const out = writeMetadata(namesPdf(), { info: { Author: 'Grace Newauthor' } });
    const w = byType(readMetadata(out).warnings);
    assert.deepEqual(w['annotation-authors'].names, OLD_ANNOT_NAMES);
    assert.equal(w['embedded-files'].count, 2);
    assert.equal(w.javascript.count, 4, 'three in the catalog, one on the link');
  });

  test("annotationAuthors 'replace': the new Author and ModDate on every comment and popup, content kept", async () => {
    const before = namesPdf();
    const out = writeMetadata(before, { info: { Author: 'Grace Newauthor', ModDate: '2025-01-02T03:04:05Z' }, annotationAuthors: 'replace' });
    const w = byType(readMetadata(out).warnings);
    assert.deepEqual(w['annotation-authors'].names, ['Grace Newauthor']);
    assert.equal(w['annotation-authors'].count, 3);
    assert.deepEqual(w['annotation-authors'].dates, ['2025-01-02T03:04:05Z']);
    assertAbsent(out, [...OLD_ANNOT_NAMES, ...OLD_ANNOT_DATES]);
    assert.ok(findValue(out, 'Check this wording').length, 'what the comment says is kept');
    assert.ok(findValue(out, 'embedded-secret-data').length, 'attachments are not touched by this option');
    const r = await pdfjsAnnots(out);
    assert.equal(r.pages, 1);
    const hl = r.annots.find((a) => a.subtype === 'Highlight');
    assert.deepEqual(hl, { subtype: 'Highlight', title: 'Grace Newauthor', contents: 'Check this wording' });
    assert.equal(r.annots.find((a) => a.subtype === 'Text').contents, 'Done and dusted');
    const popup = latin1(out).match(/\/Subtype\s*\/Popup[^>]*/g);
    assert.equal(popup.length, 2);
    assert.match(popup.find((p) => /\/T/.test(p)), /\/T \(Grace Newauthor\)/, 'a popup with a name gets the new one');
    assert.ok(popup.some((p) => !/\/T/.test(p)), 'a popup without a name gets none');
  });

  test("'replace' with a name of its own, and with no ModDate the dates go", () => {
    const out = writeMetadata(namesPdf(), { info: { ModDate: null }, annotationAuthors: 'replace', annotationAuthorName: 'Reviewer Zwei' });
    const w = byType(readMetadata(out).warnings);
    assert.deepEqual(w['annotation-authors'].names, ['Reviewer Zwei']);
    assert.deepEqual(w['annotation-authors'].dates, []);
    assert.equal(readMetadata(out).info.Author, 'Old Author', 'the Info Author is not changed by this option');
    assertAbsent(out, [...OLD_ANNOT_NAMES, ...OLD_ANNOT_DATES]);
  });

  test("'remove' (and 'replace' with no author at all) takes the names off", async () => {
    for (const opts of [{ annotationAuthors: 'remove' }, { annotationAuthors: 'replace', info: { Author: null } }]) {
      const out = writeMetadata(namesPdf(), opts);
      const w = byType(readMetadata(out).warnings);
      assert.deepEqual(w['annotation-authors'].names, [], JSON.stringify(opts));
      assert.equal(w['annotation-authors'].count, 3, 'the comments themselves stay');
      assertAbsent(out, OLD_ANNOT_NAMES);
      const r = await pdfjsAnnots(out);
      assert.equal(r.pages, 1);
      assert.ok(r.annots.every((a) => a.title === ''));
      assert.equal(r.annots.find((a) => a.subtype === 'Highlight').contents, 'Check this wording');
    }
  });

  test('removeEmbeddedFiles: the name tree, the attachment annotation, its popup and the file data go', async () => {
    const out = writeMetadata(namesPdf(), { removeEmbeddedFiles: true });
    const w = byType(readMetadata(out).warnings);
    assert.equal(w['embedded-files'], undefined);
    assert.equal(w['annotation-authors'].count, 2, 'highlight and reply stay');
    assertAbsent(out, ['secret-budget.xlsx', 'embedded-secret-data', 'attached-notes.txt', 'attached-note-data', 'EmbeddedFile', 'Filespec', 'FileAttachment']);
    assert.ok(w.javascript, 'scripts are not touched by this option');
    const r = await pdfjsAnnots(out);
    assert.equal(r.pages, 1);
    assert.deepEqual(r.attachments, []);
    assert.deepEqual(r.annots.map((a) => a.subtype).sort(), ['Highlight', 'Link', 'Popup', 'Text']);
    assert.doesNotMatch(latin1(out), /\bnull\b/, 'no dangling references');
  });

  test('removeJavaScript: Names/JavaScript, the OpenAction, catalog /AA and the link action go; the link stays', async () => {
    const out = writeMetadata(namesPdf(), { removeJavaScript: true });
    const w = byType(readMetadata(out).warnings);
    assert.equal(w.javascript, undefined);
    assertAbsent(out, ['scripty-one', 'scripty-two', 'scripty-three', 'scripty-four', 'JavaScript', 'app.alert']);
    assert.equal(w['embedded-files'].count, 2, 'attachments are not touched by this option');
    const r = await pdfjsAnnots(out);
    assert.equal(r.pages, 1);
    assert.ok(r.annots.some((a) => a.subtype === 'Link'));
  });

  test('all three together, and with remove-all', async () => {
    for (const extra of [{}, { removeAll: true }]) {
      const out = writeMetadata(namesPdf(), { ...extra, annotationAuthors: 'remove', removeEmbeddedFiles: true, removeJavaScript: true });
      assert.deepEqual(readMetadata(out).warnings.map((x) => x.type), ['annotation-authors']);
      assertAbsent(out, [...OLD_ANNOT_NAMES, 'secret-budget.xlsx', 'embedded-secret-data', 'scripty-one']);
      assert.equal((await pdfjsAnnots(out)).pages, 1);
    }
  });

  test('bad values are refused', () => {
    assert.throws(() => writeMetadata(namesPdf(), { annotationAuthors: 'rename' }), /annotationAuthors/);
    assert.throws(() => writeMetadata(namesPdf(), { annotationAuthors: 'replace', annotationAuthorName: 7 }), /annotationAuthorName/);
  });
});

// ---------------------------------------------------------------- Office fixture (independent of src/zip.js)

function crc32(buf) {
  let c = ~0;
  for (const b of buf) {
    c ^= b;
    for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
  }
  return ~c >>> 0;
}

// parts: [[name, text or Buffer]]
function zip(parts) {
  const chunks = [];
  const central = [];
  let offset = 0;
  for (const [n, content] of parts) {
    const data = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const name = Buffer.from(n, 'utf8');
    const body = deflateRawSync(data);
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x800, 6);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(0x21, 12);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(body.length, 18);
    lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(name.length, 26);
    const r = Buffer.concat([lh, name, body]);
    chunks.push(r);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x800, 8);
    cd.writeUInt16LE(8, 10);
    cd.writeUInt16LE(0x21, 14);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(body.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(name.length, 28);
    cd.writeUInt32LE(offset, 42);
    central.push(Buffer.concat([cd, name]));
    offset += r.length;
  }
  const cdBuf = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(parts.length, 8);
  eocd.writeUInt16LE(parts.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...chunks, cdBuf, eocd]));
}

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const JPEG = Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 0x54, 0x48, 0x55, 0x4d, 0x42, 0xff, 0xd9]);

const types = (overrides, defaults = '') =>
  `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${defaults}${
    overrides.map(([p, t]) => `<Override PartName="${p}" ContentType="${t}"/>`).join('')}</Types>`;
const rels = (list) =>
  `${DECL}<Relationships xmlns="${PKG_REL}">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;
const core = (creator) =>
  `${DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${creator}</dc:creator></cp:coreProperties>`;

// A Word document with a comment, tracked changes in the body and in a
// footnote, people.xml with account details, a picture and a thumbnail.
function docx({ thumbnail = true, otherJpeg = false, commenter = 'Cora Commenter', glossary = false } = {}) {
  const overrides = [
    ['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
    ['/word/comments.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'],
    ['/word/commentsExtended.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml'],
    ['/word/footnotes.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'],
    ['/word/people.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml'],
    ['/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'],
  ];
  const parts = [
    ['[Content_Types].xml', types(overrides, '<Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png" ContentType="image/png"/>')],
    ['_rels/.rels', rels([
      ['rId1', `${REL}/officeDocument`, 'word/document.xml'],
      ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'],
      ...(thumbnail ? [['rId3', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail', 'docProps/thumbnail.jpeg']] : []),
    ])],
    ['word/document.xml', `${DECL}<w:document ${W}><w:body>`
      + '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Hello fix body text</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
      + '<w:p><w:ins w:id="1" w:author="Tracy Tracker" w:date="2020-01-01T00:00:00Z"><w:r><w:t>inserted words</w:t></w:r></w:ins>'
      + "<w:del w:id='2' w:author='Tracy Tracker' w:date='2020-01-01T00:00:00Z'><w:r><w:delText>deleted words</w:delText></w:r></w:del>"
      + '<w:r><w:rPr><w:rPrChange w:id="3" w:author="Rita &amp; Reformatter" w:date="2020-01-02T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>restyled</w:t></w:r></w:p>'
      + '<w:sectPr/></w:body></w:document>'],
    ['word/_rels/document.xml.rels', rels([
      ['rId1', `${REL}/comments`, 'comments.xml'],
      ['rId2', `${REL}/footnotes`, 'footnotes.xml'],
      ['rId3', 'http://schemas.microsoft.com/office/2011/relationships/people', 'people.xml'],
      ['rId4', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml'],
      ['rId5', `${REL}/image`, 'media/image1.png'],
    ])],
    ['word/comments.xml', `${DECL}<w:comments ${W}><w:comment w:id="0" w:author="${commenter}" w:date="2020-01-01T00:00:00Z" w:initials="CoCo"><w:p><w:r><w:t>Please fix this &gt; now</w:t></w:r></w:p></w:comment></w:comments>`],
    ['word/commentsExtended.xml', `${DECL}<w15:commentsEx ${W15}><w15:commentEx w15:paraId="1A2B3C4D" w15:done="0"/></w15:commentsEx>`],
    ['word/footnotes.xml', `${DECL}<w:footnotes ${W}><w:footnote w:id="1"><w:p><w:del w:id="9" w:author="Felix Footnoter" w:date="2020-01-01T00:00:00Z"><w:r><w:delText>x</w:delText></w:r></w:del></w:p></w:footnote></w:footnotes>`],
    ['word/people.xml', `${DECL}<w15:people ${W15}>`
      + '<w15:person w15:author="Cora Commenter"><w15:presenceInfo w15:providerId="AD" w15:userId="S::cora.commenter@example.com::1234"/></w15:person>'
      + '<w15:person w15:author="Tracy Tracker"><w15:presenceInfo w15:providerId="AD" w15:userId="S::tracy.tracker@example.com::5678"/></w15:person>'
      + '<w15:person w15:author="Nora Nobody"><w15:presenceInfo w15:providerId="None" w15:userId="Nora Nobody"/></w15:person>'
      + '</w15:people>'],
    ['word/media/image1.png', Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3])],
    ['docProps/core.xml', core('Olga Oldauthor')],
  ];
  if (thumbnail) parts.push(['docProps/thumbnail.jpeg', JPEG]);
  if (otherJpeg) parts.push(['word/media/image2.jpeg', JPEG]);
  // A building block (glossary) with a tracked change of its own.
  if (glossary) {
    parts.push(['word/glossary/document.xml', `${DECL}<w:glossaryDocument ${W}><w:docParts><w:docPart><w:docPartBody><w:p>`
      + '<w:ins w:id="20" w:author="Gloria Glossary" w:date="2020-01-03T00:00:00Z"><w:r><w:t>block text</w:t></w:r></w:ins>'
      + '</w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>']);
  }
  return zip(parts);
}

function xlsx() {
  return zip([
    ['[Content_Types].xml', types([['/xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml']])],
    ['_rels/.rels', rels([['rId1', `${REL}/officeDocument`, 'xl/workbook.xml']])],
    ['xl/workbook.xml', `${DECL}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Sheet1" sheetId="1"/></sheets></workbook>`],
    ['xl/comments1.xml', `${DECL}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Xavier Excel</author><author>tc={00000000-0001-0000-0000-000000000000}</author></authors>`
      + '<commentList><comment ref="A1" authorId="0"><text><r><rPr><b/></rPr><t>Xavier Excel:</t></r><r><t xml:space="preserve">\ncheck the sum</t></r></text></comment></commentList></comments>'],
    ['xl/persons/person.xml', `${DECL}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Petra Person" id="{11111111-1111-1111-1111-111111111111}" userId="petra.person@example.com" providerId="AD"/></personList>`],
    ['xl/worksheets/sheet1.xml', `${DECL}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`],
  ]);
}

function pptx() {
  return zip([
    ['[Content_Types].xml', types([['/ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml']])],
    ['_rels/.rels', rels([['rId1', `${REL}/officeDocument`, 'ppt/presentation.xml']])],
    ['ppt/presentation.xml', `${DECL}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`],
    ['ppt/commentAuthors.xml', `${DECL}<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="1" name="Paula Pointer" initials="PP" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`],
    ['ppt/authors.xml', `${DECL}<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:author id="{2}" name="Paula Pointer" initials="PP" userId="paula.pointer@example.com" providerId="AD"/></p188:authorLst>`],
    ['ppt/comments/modernComment_100_1.xml', `${DECL}<p188:cmLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:cm id="{3}" authorId="{2}" created="2020-01-01T00:00:00Z"><p188:txBody/></p188:cm></p188:cmLst>`],
  ]);
}

// ---------------------------------------------------------------- Office checks

const have = (cmd) => {
  try {
    execFileSync('/bin/sh', ['-c', `command -v ${cmd}`], { stdio: 'pipe' });
    return true;
  } catch {
    return false;
  }
};
const HAVE_UNZIP = have('unzip');
const HAVE_TEXTUTIL = existsSync('/usr/bin/textutil');

function withTemp(bytes, ext, fn) {
  const dir = mkdtempSync(join(tmpdir(), 'metaset-fixes-'));
  const file = join(dir, `out.${ext}`);
  try {
    writeFileSync(file, bytes);
    return fn(file);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

function assertValid(bytes, ext) {
  withTemp(bytes, ext, (file) => {
    if (HAVE_UNZIP) assert.match(execFileSync('unzip', ['-t', file], { encoding: 'utf8' }), /No errors detected/);
    if (ext === 'docx' && HAVE_TEXTUTIL) {
      const text = execFileSync('/usr/bin/textutil', ['-convert', 'txt', '-stdout', file], { encoding: 'utf8' });
      assert.match(text, /Hello fix body text/);
    }
  });
}

// Nowhere in the raw bytes nor in any inflated entry, plain or escaped.
function assertGone(bytes, values) {
  const texts = packageTexts(bytes);
  const raw = Buffer.from(bytes);
  for (const v of values) {
    for (const f of [v, v.replace(/&/g, '&amp;')]) {
      assert.ok(!raw.includes(Buffer.from(f, 'utf8')), `"${v}" survives in the raw bytes`);
      for (const { name, text } of texts) assert.ok(!text.includes(f), `"${v}" survives in ${name}`);
    }
  }
}

const records = (bytes) => {
  const map = new Map();
  for (const e of readZip(bytes).entries) map.set(e.name, Buffer.from(bytes.subarray(e.localOffset, e.rawEnd)));
  return map;
};

// Exactly the parts in `changed` differ (or are gone if in `gone`); the rest are byte-identical.
function assertOnlyChanged(before, after, changed, gone = []) {
  const a = records(before);
  const b = records(after);
  for (const [name, rec] of a) {
    if (gone.includes(name)) {
      assert.ok(!b.has(name), `${name} should be gone`);
      continue;
    }
    assert.ok(b.has(name), `${name} is missing`);
    if (changed.includes(name)) assert.ok(!rec.equals(b.get(name)), `${name} should have changed`);
    else assert.ok(rec.equals(b.get(name)), `${name} is not byte-identical`);
  }
}

const part = (bytes, name) => packageTexts(bytes).find((p) => p.name === name)?.text;
const warn = (bytes, type) => readOfficeMetadata(bytes).warnings.find((w) => w.type === type);

describe('Office fixes', () => {
  test('without options the comment, tracked-change and thumbnail parts are copied as they are', () => {
    const before = docx();
    const out = writeOfficeMetadata(before, { core: { creator: 'Grace Newauthor' } });
    assertOnlyChanged(before, out, ['docProps/core.xml']);
  });

  test('commentAuthors: Word comments and people.xml get the new name; tracked changes keep theirs', () => {
    const before = docx();
    const out = writeOfficeMetadata(before, {}, { commentAuthors: 'Grace Newauthor' });
    assertOnlyChanged(before, out, ['word/comments.xml', 'word/people.xml']);
    assertGone(out, ['Cora Commenter', 'cora.commenter@example.com', 'CoCo']);
    const comments = part(out, 'word/comments.xml');
    assert.match(comments, /<w:comment w:id="0" w:author="Grace Newauthor" w:date="2020-01-01T00:00:00Z" w:initials="GN">/);
    assert.match(comments, /Please fix this &gt; now/, 'what the comment says is kept');
    assert.deepEqual(warn(out, 'comment-authors').names, ['Grace Newauthor']);
    assert.deepEqual(warn(out, 'tracked-change-authors').names.sort(), ['Felix Footnoter', 'Rita & Reformatter', 'Tracy Tracker']);
    assert.deepEqual(warn(out, 'people').names, ['Grace Newauthor', 'Tracy Tracker', 'Nora Nobody']);
    assert.match(part(out, 'word/people.xml'), /tracy\.tracker@example\.com/, 'people not renamed keep their entry');
    assertValid(out, 'docx');
  });

  test('trackedChangeAuthors: the names change, the changes stay tracked (nothing accepted or rejected)', () => {
    const before = docx();
    const out = writeOfficeMetadata(before, {}, { trackedChangeAuthors: 'Grace Newauthor' });
    assertOnlyChanged(before, out, ['word/document.xml', 'word/footnotes.xml', 'word/people.xml']);
    assertGone(out, ['Tracy Tracker', 'Felix Footnoter', 'Rita & Reformatter', 'tracy.tracker@example.com']);
    const doc = part(out, 'word/document.xml');
    const old = part(before, 'word/document.xml');
    assert.equal(doc.match(/<w:(ins|del|rPrChange)\b/g).length, 3);
    assert.match(doc, /<w:ins w:id="1" w:author="Grace Newauthor" w:date="2020-01-01T00:00:00Z">/);
    assert.match(doc, /<w:delText>deleted words<\/w:delText>/);
    assert.equal(doc.replace(/w:author=("[^"]*"|'[^']*')/g, ''), old.replace(/w:author=("[^"]*"|'[^']*')/g, ''), 'only the author attributes differ');
    assert.deepEqual(warn(out, 'tracked-change-authors').names, ['Grace Newauthor']);
    assert.deepEqual(warn(out, 'comment-authors').names, ['Cora Commenter']);
    assertValid(out, 'docx');
  });

  test('both with the same name: people.xml keeps one entry for it', () => {
    const out = writeOfficeMetadata(docx(), {}, { commentAuthors: 'Grace Newauthor', trackedChangeAuthors: 'Grace Newauthor' });
    const people = part(out, 'word/people.xml');
    assert.equal(people.match(/<w15:person\b/g).length, 2);
    assert.match(people, /<w15:person w15:author="Grace Newauthor"\/>/);
    assert.match(people, /Nora Nobody/);
    assertGone(out, ['Cora Commenter', 'Tracy Tracker', 'Felix Footnoter', 'example.com']);
    assertValid(out, 'docx');
  });

  test('one person who commented and tracked changes, two new names: people.xml lists both', () => {
    const out = writeOfficeMetadata(docx({ commenter: 'Tracy Tracker' }), {}, { commentAuthors: 'Grace Newauthor', trackedChangeAuthors: 'Hugo Newname' });
    const people = part(out, 'word/people.xml');
    assert.match(people, /<w15:person w15:author="Grace Newauthor"\/>/);
    assert.match(people, /<w15:person w15:author="Hugo Newname"\/>/);
    assert.deepEqual(warn(out, 'people').names.sort(), ['Cora Commenter', 'Grace Newauthor', 'Hugo Newname', 'Nora Nobody'], 'Cora wrote nothing in this file, so her entry is left');
    assertGone(out, ['Tracy Tracker', 'tracy.tracker@example.com']);
    assertValid(out, 'docx');
  });

  test('trackedChangeAuthors reaches nested Word parts such as the glossary', () => {
    const before = docx({ glossary: true });
    assert.ok(warn(before, 'tracked-change-authors').names.includes('Gloria Glossary'), 'reported');
    assert.ok(warn(before, 'tracked-change-authors').parts.includes('word/glossary/document.xml'));
    const out = writeOfficeMetadata(before, {}, { trackedChangeAuthors: 'Grace Newauthor' });
    assertGone(out, ['Gloria Glossary']);
    assert.match(part(out, 'word/glossary/document.xml'), /<w:ins w:id="20" w:author="Grace Newauthor"/);
    assertOnlyChanged(before, out, ['word/document.xml', 'word/footnotes.xml', 'word/people.xml', 'word/glossary/document.xml']);
  });

  test('removeThumbnail: the part, its relationship and the jpeg content type only it used', () => {
    const before = docx();
    const out = writeOfficeMetadata(before, {}, { removeThumbnail: true });
    assertOnlyChanged(before, out, ['[Content_Types].xml', '_rels/.rels'], ['docProps/thumbnail.jpeg']);
    assert.ok(!readZip(out).entries.some((e) => /thumbnail/i.test(e.name)));
    assert.doesNotMatch(part(out, '_rels/.rels'), /thumbnail/);
    assert.match(part(out, '_rels/.rels'), /officeDocument/);
    assert.doesNotMatch(part(out, '[Content_Types].xml'), /jpeg/);
    assert.match(part(out, '[Content_Types].xml'), /Extension="png"/);
    assert.equal(warn(out, 'thumbnail'), undefined);
    assertValid(out, 'docx');
  });

  test('removeThumbnail keeps a jpeg content type another part uses', () => {
    const out = writeOfficeMetadata(docx({ otherJpeg: true }), {}, { removeThumbnail: true });
    assert.match(part(out, '[Content_Types].xml'), /Extension="jpeg"/);
    assert.ok(readZip(out).entries.some((e) => e.name === 'word/media/image2.jpeg'));
    assertValid(out, 'docx');
  });

  test('everything at once, with remove-all', () => {
    const before = docx();
    const out = writeOfficeMetadata(before, {}, { removeAll: true, commentAuthors: 'A. N. Other', trackedChangeAuthors: 'A. N. Other', removeThumbnail: true });
    assertGone(out, ['Olga Oldauthor', 'Cora Commenter', 'Tracy Tracker', 'Felix Footnoter', 'Rita & Reformatter', 'example.com']);
    assert.match(part(out, 'word/comments.xml'), /w:initials="ANO"/);
    assertOnlyChanged(before, out, ['[Content_Types].xml', '_rels/.rels', 'docProps/core.xml', 'word/comments.xml', 'word/document.xml', 'word/footnotes.xml', 'word/people.xml'], ['docProps/thumbnail.jpeg']);
    assertValid(out, 'docx');
  });

  test('Excel: comment authors, the "Name:" a note starts with, and the threaded-comment people', () => {
    const before = xlsx();
    const out = writeOfficeMetadata(before, {}, { commentAuthors: 'Grace Newauthor' });
    assertOnlyChanged(before, out, ['xl/comments1.xml', 'xl/persons/person.xml']);
    assertGone(out, ['Xavier Excel', 'Petra Person', 'petra.person@example.com']);
    const c = part(out, 'xl/comments1.xml');
    assert.match(c, /<author>Grace Newauthor<\/author><author>tc=\{00000000-0001-0000-0000-000000000000\}<\/author>/, 'the threaded-comment link is kept');
    assert.match(c, /<t>Grace Newauthor:<\/t>/);
    assert.match(c, /check the sum/);
    assert.match(part(out, 'xl/persons/person.xml'), /displayName="Grace Newauthor" id="\{11111111-1111-1111-1111-111111111111\}" userId="Grace Newauthor" providerId="None"/);
    assertValid(out, 'xlsx');
  });

  test('PowerPoint: legacy and modern comment authors', () => {
    const before = pptx();
    const out = writeOfficeMetadata(before, {}, { commentAuthors: 'Grace Newauthor' });
    assertOnlyChanged(before, out, ['ppt/commentAuthors.xml', 'ppt/authors.xml']);
    assertGone(out, ['Paula Pointer', 'paula.pointer@example.com', '"PP"']);
    assert.match(part(out, 'ppt/commentAuthors.xml'), /name="Grace Newauthor" initials="GN"/);
    assert.match(part(out, 'ppt/authors.xml'), /name="Grace Newauthor" initials="GN" userId="Grace Newauthor" providerId="None"/);
    assert.deepEqual(warn(out, 'comment-authors').names, ['Grace Newauthor']);
    assertValid(out, 'pptx');
  });

  test('an empty name is refused', () => {
    assert.throws(() => writeOfficeMetadata(docx(), {}, { commentAuthors: '  ' }), OfficeError);
    assert.throws(() => writeOfficeMetadata(docx(), {}, { trackedChangeAuthors: 42 }), OfficeError);
  });
});

// ---------------------------------------------------------------- UI

describe('fixes in the UI', () => {
  test('fixOptions: nothing unless ticked; Office falls back to the author, then "Author"', () => {
    assert.deepEqual(fixOptions('pdf', {}), {});
    assert.deepEqual(fixOptions('docx', { 'comment-authors': { on: false, name: 'x' } }, 'A'), {});
    assert.deepEqual(fixOptions('pdf', { 'annotation-authors': { on: true, name: ' ' }, 'embedded-files': { on: true }, javascript: { on: true } }),
      { annotationAuthors: 'replace', removeEmbeddedFiles: true, removeJavaScript: true });
    assert.deepEqual(fixOptions('pdf', { 'annotation-authors': { on: true, name: 'Zed' } }), { annotationAuthors: 'replace', annotationAuthorName: 'Zed' });
    assert.deepEqual(fixOptions('docx', { 'comment-authors': { on: true, name: '' }, 'tracked-change-authors': { on: true, name: 'T' }, thumbnail: { on: true } }, 'Grace'),
      { commentAuthors: 'Grace', trackedChangeAuthors: 'T', removeThumbnail: true });
    assert.deepEqual(fixOptions('xlsx', { 'comment-authors': { on: true } }, ''), { commentAuthors: 'Author' });
  });

  test('the name hint says which name an empty box gives', async () => {
    const doc = await openFile('letter.docx', docx());
    const fix = doc.hidden.find((n) => n.fix?.id === 'comment-authors').fix;
    assert.match(fixHint(fix, 'docx', ''), /“Author”/);
    assert.doesNotMatch(fixHint(fix, 'docx', ''), /above/);
    assert.match(fixHint(fix, 'docx', ' Grace Newauthor '), /“Grace Newauthor”/);
    const track = doc.hidden.find((n) => n.fix?.id === 'tracked-change-authors').fix;
    assert.match(fixHint(track, 'docx', ''), /“Author”.*doesn't accept or reject them/);
    const pdf = await openFile('cv.pdf', namesPdf());
    const annot = pdf.hidden.find((n) => n.fix?.id === 'annotation-authors').fix;
    assert.match(fixHint(annot, 'pdf', ''), /keep no name/);
    assert.match(fixHint(annot, 'pdf', 'Zed'), /“Zed”/);
    for (const f of [fix, track, annot]) assert.doesNotMatch(`${f.hint} ${fixHint(f, 'docx', '')}`, /safe|above/i);
    const thumb = doc.hidden.find((n) => n.fix?.id === 'thumbnail').fix;
    assert.equal(fixHint(thumb, 'docx', ''), undefined, 'no name, no hint');
  });

  test('a Word file: a checkbox per fix; after saving the notes show the new name and the picture is gone', async () => {
    const doc = await openFile('letter.docx', docx());
    const fixes = Object.fromEntries(doc.hidden.filter((n) => n.fix).map((n) => [n.type, n.fix]));
    assert.deepEqual(Object.keys(fixes).sort(), ['comment-authors', 'thumbnail', 'tracked-change-authors']);
    assert.match(fixes['tracked-change-authors'].hint, /doesn't accept or reject them/);
    const all = doc.hidden.map((n) => `${n.text} ${n.fix?.label ?? ''} ${n.fix?.hint ?? ''}`).join(' ');
    assert.doesNotMatch(all, /safe/i);
    const out = doc.write({
      info: { creator: 'Grace Newauthor' },
      fixes: { 'comment-authors': { on: true, name: '' }, 'tracked-change-authors': { on: true, name: '' }, thumbnail: { on: true } },
    });
    const after = doc.reread(out);
    const text = after.hidden.map((n) => n.text).join('\n');
    assert.match(text, /Comments in this file name the people who wrote them: Grace Newauthor\./);
    assert.match(text, /Tracked changes in this file name the people who made them: Grace Newauthor\./);
    assert.doesNotMatch(text, /Cora|Tracy|Felix|Rita/);
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['picture of the first page']);
  });

  test('a PDF: attachments and scripts gone after saving, the comments name the new author', async () => {
    const doc = await openFile('cv.pdf', namesPdf());
    assert.deepEqual(doc.hidden.filter((n) => n.fix).map((n) => n.fix.id), ['annotation-authors', 'embedded-files', 'javascript']);
    const out = doc.write({
      info: { Author: 'Grace Newauthor' },
      fixes: { 'annotation-authors': { on: true, name: '' }, 'embedded-files': { on: true }, javascript: { on: true } },
    });
    const after = doc.reread(out);
    assert.deepEqual(after.hidden.map((n) => n.type), ['annotation-authors']);
    assert.match(after.hidden[0].text, /2 comments or markups .*: Grace Newauthor\./);
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['attached files', 'scripts']);
    assert.equal((await pdfjsAnnots(out)).pages, 1);
  });

  test('a PDF with remove-all and the comment fix: the comments keep no name', async () => {
    const doc = await openFile('cv.pdf', namesPdf());
    const out = doc.write({ removeAll: true, info: {}, fixes: { 'annotation-authors': { on: true, name: '' } } });
    assert.deepEqual(byType(readMetadata(out).warnings)['annotation-authors'].names, []);
    assertAbsent(out, OLD_ANNOT_NAMES);
  });
});
