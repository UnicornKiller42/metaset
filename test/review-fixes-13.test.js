// Things that stay in the saved file are now said out loud: customXml
// parts get a note (and any warning kind without wording of its own shows
// its message), names in an embedded document's comments, tracked changes
// and list of people join the embedded document's note (Remove everything
// puts "Author" in their place since patch 30), and PDF scripts in
// links, form fields and page actions count as scripts too.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { writeZip, readZip } from '../src/zip.js';
import { openFile, hiddenNotes, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages } from './helpers.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const ct = () => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>';
const pkgRels = () => `${XML}<Relationships xmlns="${PR}">`
  + `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
  + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;
const core = (creator, extra = '') => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/">`
  + `${creator ? `<dc:creator>${creator}</dc:creator>` : ''}${extra}</cp:coreProperties>`;
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const docx = (extra = [], creator = 'Orla Testwright', coreExtra = '') => zip([
  ['[Content_Types].xml', ct()], ['_rels/.rels', pkgRels()],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`],
  ['docProps/core.xml', core(creator, coreExtra)],
  ...extra,
]);
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));

// An embedded Word document with a comment, a tracked change and people.xml.
const chatty = (creator) => docx([
  ['word/comments.xml', `${XML}<w:comments ${W}><w:comment w:id="0" w:author="Pell Quarrington" w:initials="PQ"><w:p/></w:comment></w:comments>`],
  ['word/footnotes.xml', `${XML}<w:footnotes ${W}><w:footnote><w:p><w:ins w:id="1" w:author="Tamsin Vole" w:date="2021-01-01T00:00:00Z"><w:r><w:t>x</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>`],
  ['word/people.xml', `${XML}<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Ivo Brackenbury"/></w15:people>`],
], creator);

describe('customXml parts', () => {
  const file = () => docx([['customXml/item1.xml', `${XML}<root><owner>Fenna Holloway</owner></root>`]]);

  test('the note says they are there and which save keeps them', async () => {
    const doc = await openFile('report.docx', file());
    const note = doc.hidden.find((n) => n.type === 'custom-xml');
    assert.ok(note, 'custom-xml has a note');
    assert.match(note.text, /a custom XML part/);
    assert.match(note.text, /names or other details/);
    assert.match(note.text, /“Remove everything” leaves it out; other saves keep it as it is\./);
    const kept = writeOfficeMetadata(file(), { core: { title: 'Plan' } });
    assert.ok(byType(readOfficeMetadata(kept).warnings)['custom-xml'], 'another save keeps the part');
    // Since patch 31 "Remove everything" leaves it out (custom-xml-remove.test.js).
    const out = writeOfficeMetadata(file(), {}, { removeAll: true });
    assert.equal(byType(readOfficeMetadata(out).warnings)['custom-xml'], undefined, 'Remove everything leaves the part out');
  });

  test('a warning kind with no wording of its own still shows, once, from its message', () => {
    const notes = hiddenNotes([
      { type: 'made-up-kind', message: 'something odd in part one', names: [] },
      { type: 'made-up-kind', message: 'something odd in part two', names: [] },
    ]);
    assert.deepEqual(notes, [{ type: 'made-up-kind', text: 'Something odd in part one (and 1 more like this).' }]);
  });
});

describe('dates and parts metaset cannot read', () => {
  test('a date that is not a date: a plain note, kept as written', async () => {
    const bytes = docx([], 'Orla Testwright', '<dcterms:created>sometime in spring</dcterms:created><dcterms:modified>later on</dcterms:modified>');
    const doc = await openFile('dates.docx', bytes);
    const notes = doc.hidden.filter((n) => n.type === 'bad-date');
    assert.equal(notes.length, 1, 'one note for both dates');
    assert.equal(notes[0].text, "2 dates in this file aren't written as a date metaset can read: the date it was created (“sometime in spring”) and the date it was last changed (“later on”). metaset shows them as written and keeps them that way unless you change or remove them.");
    assert.doesNotMatch(notes[0].text, /core\.xml|valid/);
    assert.equal(readOfficeMetadata(writeOfficeMetadata(bytes, { title: 'New' }, {})).core.created, 'sometime in spring');
  });

  test('a part that will not read: named in plain words, kept unchanged', async () => {
    const bytes = new Uint8Array(docx([['word/comments.xml', `${XML}<w:comments ${W}>${'x'.repeat(2000)}</w:comments>`]]));
    const e = readZip(bytes).entries.find((x) => x.name === 'word/comments.xml');
    bytes.fill(0xff, e.rawEnd - 20, e.rawEnd - 4); // break the compressed data
    const doc = await openFile('broken.docx', bytes);
    const notes = doc.hidden.filter((n) => n.type === 'unreadable-part');
    assert.equal(notes.length, 1);
    assert.equal(notes[0].text, "metaset couldn't read the comments, so it can't tell whether that part names anyone. metaset keeps it unchanged in the new copy. If you change the names on the comments or tracked changes, metaset can't change them in that part, so any name in it stays.");
    const out = writeOfficeMetadata(bytes, { title: 'New' }, {});
    const e2 = readZip(out).entries.find((x) => x.name === 'word/comments.xml');
    const body = (b, x) => Buffer.from(b.subarray(x.rawEnd - 64, x.rawEnd));
    assert.ok(body(bytes, e).equals(body(out, e2)), 'the broken part is copied byte for byte');
  });

  test('an unknown part is named by its path', () => {
    const [note] = hiddenNotes([{ type: 'unreadable-part', message: 'could not read x', parts: ['customXml/item9.xml'] }]);
    assert.match(note.text, /couldn't read the part customXml\/item9\.xml,/);
  });
});

describe('names in an embedded document', () => {
  test('comment, tracked-change and people names join the note, which says what each save does', async () => {
    const outer = docx([['word/embeddings/Inner.docx', chatty('Gus Inkerman')]]);
    const w = byType(readOfficeMetadata(outer).warnings)['embedded-documents'];
    assert.equal(w.count, 1);
    assert.deepEqual(w.names, ['Gus Inkerman']);
    assert.deepEqual(w.keptNames, ['Pell Quarrington', 'Tamsin Vole', 'Ivo Brackenbury']);
    assert.equal(w.keptCount, 1);
    const doc = await openFile('outer.docx', outer);
    const note = doc.hidden.find((n) => n.type === 'embedded-documents');
    assert.match(note.text, /It names Gus Inkerman\. metaset leaves this out of the new copy\./);
    assert.match(note.text, /name Pell Quarrington, Tamsin Vole, Ivo Brackenbury; “Remove everything” puts “Author” in their place, and other saves keep them\./);
    assert.equal(note.fix, undefined, 'no rename fix for names inside the embedded document');

    // After another save the metadata is gone, the names stay, and the note says so.
    const saved = await openFile('outer.docx', writeOfficeMetadata(outer, { core: { title: 'Plan' } }));
    const after = saved.hidden.find((n) => n.type === 'embedded-documents');
    assert.ok(after.keptOnly);
    assert.match(after.text, /^Comments, tracked changes or a list of people inside a document embedded in this one name Pell Quarrington/);
    assert.deepEqual(hiddenGone(doc.hidden, saved.hidden).filter((l) => /embedded/.test(l)), ['metadata of embedded documents']);
  });

  test('an embedded document with only comments is reported, before and after a save that keeps them', () => {
    const inner = chatty('');
    const outer = docx([['word/embeddings/Inner.docx', inner]]);
    const w = byType(readOfficeMetadata(outer).warnings)['embedded-documents'];
    assert.equal(w.count, 0);
    assert.equal(w.dropped, undefined);
    assert.deepEqual(w.keptNames, ['Pell Quarrington', 'Tamsin Vole', 'Ivo Brackenbury']);
    const out = writeOfficeMetadata(outer, { core: { title: 'Plan' } });
    const kept = readOfficeMetadata(out).warnings.find((x) => x.type === 'embedded-documents');
    assert.deepEqual(kept.keptNames, w.keptNames);
    const all = writeOfficeMetadata(outer, {}, { removeAll: true });
    assert.equal(readOfficeMetadata(all).warnings.find((x) => x.type === 'embedded-documents'), undefined, 'Remove everything leaves no name to report');
  });

  test('names two levels down reach the outer note', () => {
    const mid = docx([['word/embeddings/Deeper.docx', chatty('')]], '');
    const outer = docx([['word/embeddings/Mid.docx', mid]]);
    const w = byType(readOfficeMetadata(outer).warnings)['embedded-documents'];
    assert.deepEqual(w.keptNames, ['Pell Quarrington', 'Tamsin Vole', 'Ivo Brackenbury']);
    assert.deepEqual(w.parts, ['word/embeddings/Mid.docx']);
  });
});

describe('PDF scripts outside the catalog', () => {
  // A link with a JavaScript action (and a /Next script), a field with a
  // keystroke script that is also the page's widget, and a page-open script.
  const pdf = () => {
    const ps = pages(['Scripts']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [20 0 R 23 0 R] /AA << /O 24 0 R >>')] : [n, b]));
    return makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [23 0 R] >> >>'], ...ps,
        [20, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (https://example.com/) /Next 21 0 R >> >>'],
        [21, '<< /S /JavaScript /JS (made-up-next-js) >>'],
        [23, '<< /FT /Tx /T (field1) /AA << /K << /S /JavaScript /JS (made-up-field-js) >> >> /Rect [0 0 1 1] /Type /Annot /Subtype /Widget /P 3 0 R >>'],
        [24, '<< /S /JavaScript /JS (made-up-page-js) >>'],
      ],
      trailer: '/Root 1 0 R',
    }]);
  };

  test('they are counted, the note says where, and that they stay', async () => {
    const w = readMetadata(pdf()).warnings.find((x) => x.type === 'javascript');
    assert.ok(w);
    assert.equal(w.count, 3);
    assert.equal(w.other, 3);
    const doc = await openFile('form.pdf', pdf());
    const note = doc.hidden.find((n) => n.type === 'javascript');
    assert.match(note.text, /3 scripts \(JavaScript\), which can run when someone clicks a link, uses a form field or turns to a page\. metaset keeps them unless you remove them\./);
    assert.equal(note.fix.id, 'javascript');
    const plain = writeMetadata(pdf(), {});
    assert.equal(readMetadata(plain).warnings.find((x) => x.type === 'javascript').count, 3, 'kept without the fix');
    const removed = writeMetadata(pdf(), { removeJavaScript: true });
    assert.equal(readMetadata(removed).warnings.find((x) => x.type === 'javascript'), undefined, 'the fix removes them');
  });

  test('a catalog script alone keeps the old wording', async () => {
    const bytes = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R /OpenAction 30 0 R >>'], ...pages(['One']), [30, '<< /S /JavaScript /JS (made-up-open-js) >>']],
      trailer: '/Root 1 0 R',
    }]);
    const doc = await openFile('open.pdf', bytes);
    const note = doc.hidden.find((n) => n.type === 'javascript');
    assert.match(note.text, /a script \(JavaScript\), which can run when the file is opened\./);
  });
});
