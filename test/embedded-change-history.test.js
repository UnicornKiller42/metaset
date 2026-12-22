// A deck embedded in a document can keep PowerPoint's change history
// (ppt/changesInfos), which names each person who changed a slide, with
// their account ID. "Remove everything" leaves it out, as in the deck
// itself, so the outer file's note names those people too and says so;
// other saves keep the history.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const types = (main) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="pptx" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/></Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const deck = () => zip([
  ['[Content_Types].xml', types('ppt/presentation.xml')], ['_rels/.rels', rels('ppt/presentation.xml')],
  ['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`],
  ['ppt/_rels/presentation.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2016/11/relationships/changesInfo" Target="changesInfos/changesInfo1.xml"/></Relationships>`],
  ['ppt/changesInfos/changesInfo1.xml', `${XML}<pc:chgInfo xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docChgLst><pc:chgData name="Chad Changeling" userId="S::chad@slides.example::1234" providerId="AD"/></pc:docChgLst></pc:chgInfo>`],
]);
const outer = () => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ['word/embeddings/Deck.pptx', deck()],
]);
const note = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'embedded-documents');

test('the note names the people in an embedded change history', () => {
  const w = note(outer());
  assert.ok(w, 'an embedded-documents note');
  assert.deepEqual(w.keptNames, ['Chad Changeling']);
  assert.deepEqual(w.parts, ['word/embeddings/Deck.pptx']);
  assert.match(w.message, /^Comments, tracked changes, a list of people or a change history in 1 embedded document name Chad Changeling; "Remove everything" puts "Author" in their place and leaves the change history out, and other saves keep them\.$/);
});

test('the page says so, and after Remove everything nothing is left to report', async () => {
  const doc = await openFile('outer.docx', outer());
  const shown = doc.hidden.find((n) => n.type === 'embedded-documents');
  assert.match(shown.text, /^Comments, tracked changes, a list of people or a change history inside a document embedded in this one name Chad Changeling; “Remove everything” puts “Author” in their place and leaves the change history out, and other saves keep them\.$/);
  assert.ok(!/\bsafe/i.test(shown.text));
  const out = await doc.write({ removeAll: true, info: {} });
  const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Deck.pptx').read();
  assert.ok(!readZip(inner).entries.some((e) => /changesInfo/i.test(e.name)), 'the history is left out');
  assert.equal(note(out), undefined);
  assert.equal(doc.reread(out).hidden.some((n) => n.type === 'embedded-documents'), false);
});

test('other saves keep the history and the note', () => {
  const out = writeOfficeMetadata(outer(), { core: { title: 'Plan' } });
  assert.deepEqual(note(out).keptNames, ['Chad Changeling']);
});
