// What else in a PDF can name people: comment authors, attachments, filled
// form fields, document JavaScript, app private data on pages and XMP on
// images. readMetadata reports them; after writeMetadata the comments,
// attachments, fields and scripts are still there, the page app data and
// the image XMP are not.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenNotes, hiddenGone } from '../src/ui-formats.js';
import { FIXTURES } from './fixtures.js';
import { makePdf, pages, stream } from './helpers.js';

const IMG_XMP = `<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>Photo Person</rdf:li></rdf:Seq></dc:creator></rdf:Description>
</rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

// One page with: a highlight by Jane Doe, a reply to it by "J. Doe (draft)",
// the highlight's popup, a file attachment annotation, an image with its own
// XMP, /PieceInfo and /LastModified; and in the catalog an embedded file, a
// filled text field and a document-level script.
function hiddenPdf() {
  const ps = pages(['Hidden names']).map(([n, b]) => (n === 3
    ? [n, b
      .replace('/Type /Page', "/Type /Page /Annots [10 0 R 11 0 R 13 0 R 14 0 R] /LastModified (D:20140505060708+02'00') /PieceInfo << /Illustrator << /Private 60 0 R >> >>")
      .replace('/Resources <<', '/Resources << /XObject << /Im1 50 0 R >>')]
    : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles 20 0 R /JavaScript 30 0 R >> /AcroForm << /Fields [40 0 R] >> >>'],
      ...ps,
      [10, "<< /Type /Annot /Subtype /Highlight /Rect [72 690 300 720] /QuadPoints [72 720 300 720 72 690 300 690] /T (Jane Doe) /M (D:20240503101112+02'00') /Contents (Check this) /Popup 13 0 R >>"],
      [11, "<< /Type /Annot /Subtype /Text /Rect [300 700 320 720] /T (J. Doe \\(draft\\)) /M (D:20240504091011+02'00') /Contents (Done) /IRT 10 0 R /RT /R >>"],
      [13, '<< /Type /Annot /Subtype /Popup /Parent 10 0 R /Rect [320 600 500 700] >>'],
      [14, "<< /Type /Annot /Subtype /FileAttachment /Rect [500 700 520 720] /T (Jane Doe) /M (D:20240505120000Z) /FS 23 0 R >>"],
      [20, '<< /Names [(budget.xlsx) 21 0 R] >>'],
      [21, '<< /Type /Filespec /F (budget.xlsx) /UF (budget.xlsx) /EF << /F 22 0 R >> >>'],
      [22, stream("/Type /EmbeddedFile /Params << /CreationDate (D:20230102030405Z) /ModDate (D:20230203040506Z) /Size 5 >>", 'hello')],
      [23, '<< /Type /Filespec /F (notes.txt) /EF << /F 24 0 R >> >>'],
      [24, stream('/Type /EmbeddedFile', 'notes')],
      [30, '<< /Names [(init) 31 0 R] >>'],
      [31, "<< /S /JavaScript /JS (app.alert\\('hi'\\)) >>"],
      [40, '<< /FT /Tx /T (name) /V (Jane Doe) >>'],
      [50, stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Metadata 51 0 R', '\x80')],
      [51, stream('/Type /Metadata /Subtype /XML', IMG_XMP)],
      [60, stream('', '%%Creator: Illustrator\n%%For: Jane Doe')],
      [70, "<< /Author (Jane Doe) >>"],
    ],
    trailer: '/Root 1 0 R /Info 70 0 R',
  }]);
}

const byType = (warnings) => Object.fromEntries(warnings.map((w) => [w.type, w]));
const ALL = ['annotation-authors', 'embedded-files', 'form-fields', 'javascript', 'page-app-data', 'image-xmp'];
const REMAIN = ['annotation-authors', 'embedded-files', 'form-fields', 'javascript'];

describe('PDF warnings: names hidden elsewhere', () => {
  test('readMetadata reports each of them, in the Office shape', () => {
    const { warnings } = readMetadata(hiddenPdf());
    assert.deepEqual(warnings.map((w) => w.type), ALL);
    for (const w of warnings) {
      assert.equal(typeof w.message, 'string');
      assert.ok(Array.isArray(w.names));
      assert.equal(typeof w.count, 'number');
      assert.doesNotMatch(w.message, /safe/i);
    }
    const w = byType(warnings);
    assert.deepEqual(w['annotation-authors'].names, ['Jane Doe', 'J. Doe (draft)']);
    assert.equal(w['annotation-authors'].count, 3, 'highlight, reply and file attachment; the popup is not counted');
    assert.deepEqual(w['annotation-authors'].dates, ['2024-05-03T10:11:12+02:00', '2024-05-04T09:10:11+02:00', '2024-05-05T12:00:00Z']);
    assert.deepEqual(w['embedded-files'].names, ['budget.xlsx', 'notes.txt']);
    assert.equal(w['embedded-files'].count, 2);
    assert.deepEqual(w['embedded-files'].files[0], { name: 'budget.xlsx', created: '2023-01-02T03:04:05Z', modified: '2023-02-03T04:05:06Z' });
    assert.deepEqual(w['embedded-files'].files[1], { name: 'notes.txt', created: null, modified: null });
    assert.equal(w['form-fields'].count, 1);
    assert.deepEqual(w['form-fields'].names, [], 'field values are not reported as names');
    assert.equal(w.javascript.count, 1);
    assert.equal(w['page-app-data'].count, 1);
    assert.equal(w['page-app-data'].dropped, true);
    assert.equal(w['image-xmp'].count, 1);
    assert.equal(w['image-xmp'].dropped, true);
  });

  test('the message on attached files agrees with its count', () => {
    const two = byType(readMetadata(hiddenPdf()).warnings)['embedded-files'];
    assert.equal(two.message, '2 attached files carry their own names, dates and metadata (dated 2023-01-02T03:04:05Z to 2023-02-03T04:05:06Z); metaset keeps them unless asked to remove them.');
    const pdf = makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles 20 0 R >> >>'],
        ...pages(['One attachment']),
        [20, '<< /Names [(plan.txt) 21 0 R] >>'],
        [21, '<< /Type /Filespec /F (plan.txt) /EF << /F 22 0 R >> >>'],
        [22, stream('/Type /EmbeddedFile', 'plan')],
      ],
      trailer: '/Root 1 0 R',
    }]);
    const one = byType(readMetadata(pdf).warnings)['embedded-files'];
    assert.equal(one.count, 1);
    assert.equal(one.message, '1 attached file carries its own name, dates and metadata; metaset keeps it unless asked to remove it.');
  });

  test('after writeMetadata: comments, attachments, fields and scripts remain; page app data and image XMP are gone', () => {
    const out = writeMetadata(hiddenPdf(), { info: { Author: 'Grace Newauthor' } });
    const { warnings } = readMetadata(out);
    assert.deepEqual(warnings.map((w) => w.type), REMAIN);
    const w = byType(warnings);
    assert.deepEqual(w['annotation-authors'].names, ['Jane Doe', 'J. Doe (draft)']);
    assert.deepEqual(w['embedded-files'].names, ['budget.xlsx', 'notes.txt']);
    assert.equal(w['embedded-files'].files[0].modified, '2023-02-03T04:05:06Z');
    assert.equal(w['form-fields'].count, 1);
    assert.equal(w.javascript.count, 1);
  });

  test('remove all metadata leaves the same four', () => {
    const out = writeMetadata(hiddenPdf(), { removeAll: true });
    assert.deepEqual(readMetadata(out).warnings.map((w) => w.type), REMAIN);
  });

  test('a plain file has none; the appdata fixture only has page app data', () => {
    assert.deepEqual(readMetadata(FIXTURES.basic.pdf()).warnings, []);
    assert.deepEqual(readMetadata(FIXTURES.appdata.pdf()).warnings.map((w) => w.type), ['page-app-data']);
    const kept = writeMetadata(FIXTURES.appdata.pdf(), { keepPieceInfo: true });
    assert.deepEqual(readMetadata(kept).warnings.map((w) => w.type), ['page-app-data'], 'kept when asked to keep it');
  });

  test('a page tree that loops and a broken annotation do not stop the read', () => {
    const pdf = makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [2 0 R 3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] /Annots [4 0 R 9 0 R] >>'],
        [4, '<< /Type /Annot /Subtype /Text /Rect [0 0 1 1] /T (Loop Person) /IRT 4 0 R /Popup 4 0 R >>'],
      ],
      trailer: '/Root 1 0 R',
    }]);
    const w = byType(readMetadata(pdf).warnings);
    assert.deepEqual(w['annotation-authors'].names, ['Loop Person']);
    assert.equal(w['annotation-authors'].count, 1);
  });

  test('the comments message agrees with its count, with and without names', () => {
    const commentPdf = (annots) => makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] /Annots [${annots.map((_, i) => `${4 + i} 0 R`).join(' ')}] >>`],
        ...annots.map((a, i) => [4 + i, `<< /Type /Annot /Subtype /Text /Rect [0 0 1 1] ${a} >>`]),
      ],
      trailer: '/Root 1 0 R',
    }]);
    const message = (annots) => byType(readMetadata(commentPdf(annots)).warnings)['annotation-authors'].message;
    assert.equal(message(['/T (Jane Doe)']), '1 comment or markup in this PDF names its author; metaset changes it only when asked to.');
    assert.equal(message(['/T (Jane Doe)', '/T (Rex)']), '2 comments or markups in this PDF name their authors; metaset changes them only when asked to.');
    assert.equal(message(["/M (D:20240503101112+02'00')"]), 'This PDF has 1 comment or markup (dated 2024-05-03T10:11:12+02:00); metaset changes it only when asked to.');
    assert.equal(message(['/Contents (a)', '/Contents (b)']), 'This PDF has 2 comments or markups; metaset changes them only when asked to.');
  });
});

describe('PDF warnings in the UI', () => {
  test('notes name the authors and attachments, next to the older-version note', async () => {
    const doc = await openFile('cv.pdf', hiddenPdf());
    assert.deepEqual(doc.hidden.map((n) => n.type), ALL);
    assert.equal(doc.notes.length, ALL.length);
    const text = doc.notes.join('\n');
    assert.match(text, /3 comments or markups dated between 2024-05-03 and 2024-05-05, and they name who wrote them: Jane Doe, J\. Doe \(draft\)\./);
    assert.match(text, /2 attached files: budget\.xlsx, notes\.txt\./);
    assert.match(text, /A form field in this PDF is filled in\. metaset doesn't change what is typed into it, so check the value before you send the file\./);
    assert.match(text, /a script \(JavaScript\)/);
    assert.match(text, /A page in this PDF keeps private data .* metaset leaves this out of the new copy\./);
    assert.match(text, /An image in this PDF carries its own XMP metadata/);
    assert.doesNotMatch(text, /Grace|safe/i);
    const fixes = doc.hidden.filter((n) => n.fix).map((n) => n.fix.id);
    assert.deepEqual(fixes, ['annotation-authors', 'embedded-files', 'javascript'], 'a checkbox next to each of these, none for fields');
  });

  test('the note on filled-in form fields says it for one field and them for more', () => {
    const [one] = hiddenNotes([{ type: 'form-fields', count: 1, names: [] }], 'pdf');
    assert.equal(one.text, "A form field in this PDF is filled in. metaset doesn't change what is typed into it, so check the value before you send the file.");
    const [three] = hiddenNotes([{ type: 'form-fields', count: 3, names: [] }], 'pdf');
    assert.equal(three.text, "3 form fields in this PDF are filled in. metaset doesn't change what is typed into them, so check the values before you send the file.");
  });

  test('the note on attached files says its own metadata for one file and for more', () => {
    const [one] = hiddenNotes([{ type: 'embedded-files', count: 1, names: ['budget.xlsx'], files: [{ name: 'budget.xlsx', created: null, modified: null }] }], 'pdf');
    assert.equal(one.text, 'This PDF has an attached file: budget.xlsx. It keeps its own name and can carry its own metadata.');
    const [two] = hiddenNotes([{ type: 'embedded-files', count: 2, names: ['budget.xlsx', 'notes.txt'], files: [{ name: 'budget.xlsx', created: null, modified: null }, { name: 'notes.txt', created: null, modified: null }] }], 'pdf');
    assert.equal(two.text, 'This PDF has 2 attached files: budget.xlsx, notes.txt. Each keeps its own name and can carry its own metadata.');
    assert.doesNotMatch(two.text, /their/);
  });

  test('read back after saving: which remain, and which the copy left out', async () => {
    const doc = await openFile('cv.pdf', hiddenPdf());
    const out = doc.write({ info: { Author: 'Grace Newauthor' } });
    const after = doc.reread(out);
    assert.deepEqual(after.hidden.map((n) => n.type), REMAIN);
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['app private data on pages', 'XMP metadata on images']);
  });

  test('a named popup with no comment of its own: no "0 comments"', async () => {
    const pdf = makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] /Annots [4 0 R] >>'],
        [4, '<< /Type /Annot /Subtype /Popup /Rect [0 0 1 1] /T (Pop Person) >>'],
      ],
      trailer: '/Root 1 0 R',
    }]);
    const w = byType(readMetadata(pdf).warnings)['annotation-authors'];
    assert.deepEqual(w.names, ['Pop Person']);
    assert.doesNotMatch(w.message, /\b0 /);
    const doc = await openFile('cv.pdf', pdf);
    const note = doc.hidden.find((n) => n.type === 'annotation-authors');
    assert.doesNotMatch(`${note.text} ${note.fix.label}`, /\b0 /);
    assert.match(note.text, /Pop Person/);
  });

  test('Office warnings render through the same function, each fix offered once', () => {
    const notes = hiddenNotes([
      { type: 'comment-authors', message: 'x', parts: ['word/comments.xml'], names: ['Cora Commenter'] },
      { type: 'tracked-change-authors', message: 'x', parts: ['xl/revisions/revisionLog1.xml'], names: ['Rex'] },
      { type: 'thumbnail', message: 'y', parts: ['docProps/thumbnail.jpeg'], names: [] },
      { type: 'embedded-files', message: 'z', parts: ['word/embeddings/a.xlsx'], names: [] },
    ], 'docx');
    assert.deepEqual(notes.map((n) => n.type), ['comment-authors', 'tracked-change-authors', 'thumbnail', 'embedded-files']);
    assert.equal(notes[0].text, 'Comments in this file name the people who wrote them: Cora Commenter.');
    assert.equal(notes[0].fix.id, 'comment-authors');
    assert.equal(notes[0].fix.name, true);
    assert.equal(notes[1].fix, undefined, 'an Excel revision history has no fix');
    assert.match(notes[1].text, /metaset doesn't change those/);
    assert.equal(notes[2].fix.label, 'Remove the picture');
    assert.equal(notes[3].fix, undefined);
    assert.match(notes[3].text, /^A file is embedded in this document\./);
    assert.doesNotMatch(notes.map((n) => `${n.text} ${n.fix?.label ?? ''} ${n.fix?.hint ?? ''}`).join(' '), /safe|PDF/i);
  });
});
