// A deck edited in PowerPoint for the web or saved to OneDrive or SharePoint
// keeps ppt/changesInfos/changesInfo1.xml: who changed which slide, with
// their name, account ID (often an e-mail address) and the time. The notes
// name the people in it, and "Remove everything" leaves the part out, with
// its relationship and content type, so the deck still opens.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NAME = 'Quincy Vantablack';
const USER = 'S::quincy@glorbcorp.example::4f1c2b7e-9a1d-4c55-8e0b-2a6f3d9c1e70';
const CHANGES = `${XML}<pc:chgInfo xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable=""><pc:docChgLst><pc:chgData name="${NAME}" userId="${USER}" providerId="AD" clId="Web-{6E1B0C1F-2D4A-4B7C-9E3F-1A2B3C4D5E6F}" dt="2026-11-02T09:14:51.873"/><pc:docChg chg="modSld"><pc:chgData name="${NAME}" userId="${USER}" providerId="AD" clId="Web-{6E1B0C1F-2D4A-4B7C-9E3F-1A2B3C4D5E6F}" dt="2026-11-02T09:14:51.873"/><pc:sldChg chg="modSp"><pc:chgData name="${NAME}" userId="${USER}" providerId="AD" clId="Web-{6E1B0C1F-2D4A-4B7C-9E3F-1A2B3C4D5E6F}" dt="2026-11-02T09:14:51.873"/><pc:sldMkLst><pc:docMk/><pc:sldMk cId="1234567890" sldId="256"/></pc:sldMkLst></pc:sldChg></pc:docChg></pc:docChgLst></pc:chgInfo>`;

const pptx = (changes = CHANGES) => writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/changesInfos/changesInfo1.xml" ContentType="application/vnd.ms-powerpoint.changesinfo+xml"/><Override PartName="/ppt/revisionInfo.xml" ContentType="application/vnd.ms-powerpoint.revisioninfo+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
  ['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>`],
  ['ppt/_rels/presentation.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${R}/slide" Target="slides/slide1.xml"/><Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2016/11/relationships/changesInfo" Target="changesInfos/changesInfo1.xml"/><Relationship Id="rId8" Type="http://schemas.microsoft.com/office/2015/10/relationships/revisionInfo" Target="revisionInfo.xml"/></Relationships>`],
  ['ppt/slides/slide1.xml', `${XML}<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>`],
  ...(changes ? [['ppt/changesInfos/changesInfo1.xml', changes]] : []),
  ['ppt/revisionInfo.xml', `${XML}<p1510:revInfo xmlns:p1510="http://schemas.microsoft.com/office/powerpoint/2015/10/main"><p1510:revLst><p1510:client id="{6E1B0C1F-2D4A-4B7C-9E3F-1A2B3C4D5E6F}" v="3" dt="2026-11-02T09:14:51.873"/></p1510:revLst><p1510:revInfo/></p1510:revInfo>`],
  ['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${NAME}</dc:creator></cp:coreProperties>`],
].map(([name, data]) => ({ name, data, method: 8, ...T })));

const textOf = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return e ? new TextDecoder().decode(e.read()) : null;
};
const allText = (bytes) => readZip(bytes).entries.map((e) => `${e.name}\n${new TextDecoder().decode(e.read())}`).join('\n');

test('the notes name the people in the deck\'s change history', async () => {
  const w = readOfficeMetadata(pptx()).warnings.find((x) => x.type === 'change-history');
  assert.deepEqual(w?.names, [NAME]);
  assert.deepEqual(w?.parts, ['ppt/changesInfos/changesInfo1.xml']);
  const doc = await openFile('deck.pptx', pptx());
  const note = doc.hidden.find((n) => n.type === 'change-history');
  assert.ok(note, 'a note for the change history');
  assert.match(note.text, /Quincy Vantablack/);
  assert.match(note.text, /“Remove everything” leaves it out/);
  assert.ok(!/\bsafe/i.test(note.text));
});

test('"Remove everything" leaves the change history out and the deck stays whole', async () => {
  const doc = await openFile('deck.pptx', pptx());
  const out = await doc.write({ removeAll: true, info: {} });
  const all = allText(out);
  assert.ok(!all.includes(NAME), 'the name is gone from every part');
  assert.ok(!all.includes('quincy@glorbcorp.example'), 'the account ID is gone');
  assert.equal(textOf(out, 'ppt/changesInfos/changesInfo1.xml'), null);
  assert.ok(!textOf(out, '[Content_Types].xml').includes('changesInfo'));
  const rels = textOf(out, 'ppt/_rels/presentation.xml.rels');
  assert.ok(!rels.includes('changesInfo'), 'no relationship points at the missing part');
  assert.ok(rels.includes('Target="slides/slide1.xml"') && rels.includes('Target="revisionInfo.xml"'), 'the other relationships stay');
  assert.equal(textOf(out, 'ppt/revisionInfo.xml'), textOf(pptx(), 'ppt/revisionInfo.xml'));
  const after = doc.reread(out);
  assert.equal(after.hidden.some((n) => n.type === 'change-history'), false);
  assert.ok(hiddenGone(doc.hidden, after.hidden).includes('history of changes'));
});

test('other saves keep the change history as it is', () => {
  const out = writeOfficeMetadata(pptx(), { core: { title: 'Plan' } });
  assert.equal(textOf(out, 'ppt/changesInfos/changesInfo1.xml'), CHANGES);
  assert.ok(textOf(out, 'ppt/_rels/presentation.xml.rels').includes('changesInfo'));
});

test('a deck without a change history gets no note', () => {
  const m = readOfficeMetadata(pptx(null));
  assert.equal(m.warnings.some((x) => x.type === 'change-history'), false);
});

// A deck embedded in a document: only "Remove everything" on the outer file
// drops its change history; another save keeps the part byte for byte.
const docxWith = (deck, creator = '') => writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="pptx" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
  ...(creator ? [['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${creator}</dc:creator></cp:coreProperties>`]] : []),
  ['word/embeddings/Deck.pptx', deck],
].map(([name, data]) => ({ name, data, method: 8, ...T })));
const deckIn = (bytes) => readZip(bytes).entries.find((e) => e.name === 'word/embeddings/Deck.pptx').read();

test('an embedded deck keeps its change history on another save, also when it is cleaned', () => {
  const out = writeOfficeMetadata(docxWith(pptx(), 'Gus Inkerman'), { core: { title: 'Plan' } });
  const deck = deckIn(out);
  assert.equal(readOfficeMetadata(deck).core.creator, null, 'the deck itself was cleaned');
  assert.equal(textOf(deck, 'ppt/changesInfos/changesInfo1.xml'), CHANGES);
  assert.ok(textOf(deck, 'ppt/_rels/presentation.xml.rels').includes('changesInfo'));
});

test('"Remove everything" drops an embedded deck\'s change history, even when the deck has nothing else', () => {
  // The same deck without docProps/core.xml: only the change history names anyone.
  const plain = writeZip(readZip(pptx()).entries.filter((e) => e.name !== 'docProps/core.xml').map((e) => ({ name: e.name, data: e.read(), method: 8, ...T })));
  for (const deck of [pptx(), plain]) {
    const deckIn2 = deckIn(writeOfficeMetadata(docxWith(deck), {}, { removeAll: true }));
    assert.equal(textOf(deckIn2, 'ppt/changesInfos/changesInfo1.xml'), null);
    assert.ok(!textOf(deckIn2, 'ppt/_rels/presentation.xml.rels').includes('changesInfo'));
  }
});
