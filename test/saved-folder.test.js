// Excel remembers the folder a workbook was last saved in: an
// <x15ac:absPath url="C:\Users\jdoe\Documents\"/> in xl/workbook.xml
// (Excel for Mac writes /Users/jdoe/...). The path names the author's
// account and folders. metaset reports it and leaves it out of every save,
// unless keepSavedFolder is set.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const AC = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac';
const WIN = 'C:\\Users\\jdoe\\Documents\\Bewerbung\\';
const MAC = '/Users/jdoe/Documents/Bewerbung/';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder('latin1').decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));

// What Excel for Windows writes, between workbookPr and bookViews.
const WRAPPED = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x15"><x15ac:absPath url="${WIN}" xmlns:x15ac="${AC}"/></mc:Choice></mc:AlternateContent>`;
const workbook = (inner) => `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}" xmlns:mc="${MC}" mc:Ignorable="x15" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">`
  + `<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27425"/><workbookPr defaultThemeVersion="202300"/>${inner}`
  + '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300"/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';

const xlsx = (inner, { props = true } = {}) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + `${props ? '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' : ''}</Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>`
    + `${props ? `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>` : ''}</Relationships>`],
  ['xl/workbook.xml', workbook(inner)],
  ...(props ? [['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Jane Doe</dc:creator></cp:coreProperties>`]] : []),
]);

// A Word document with that workbook embedded (the data behind a chart).
const docx = (inner) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/document.xml" ContentType="application/xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document/>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', xlsx(inner, { props: false })],
]);

describe('the folder a workbook was saved in (x15ac:absPath)', () => {
  test('is reported, with the folder', () => {
    const w = byType(readOfficeMetadata(xlsx(WRAPPED)).warnings)['saved-folder'];
    assert.ok(w, 'a saved-folder warning');
    assert.deepEqual(w.folders, [WIN]);
    assert.deepEqual(w.parts, ['xl/workbook.xml']);
    assert.equal(w.dropped, true);
  });

  test('a plain save leaves it out, with its wrapper, and keeps the rest of workbook.xml', () => {
    const out = writeOfficeMetadata(xlsx(WRAPPED), { core: { creator: 'Erika Muster' } });
    assert.equal(text(out, 'xl/workbook.xml'), workbook(''));
    assert.ok(!allText(out).includes('jdoe'), 'the user name is gone from every part');
    assert.equal(byType(readOfficeMetadata(out).warnings)['saved-folder'], undefined);
  });

  test('"Remove everything" leaves it out too', () => {
    const out = writeOfficeMetadata(xlsx(WRAPPED), {}, { removeAll: true });
    assert.ok(!allText(out).includes('jdoe'));
  });

  test('a Mac path without the wrapper, with another prefix and single quotes', () => {
    const bare = `<ac:absPath xmlns:ac="${AC}" url='${MAC}'/>`;
    const input = xlsx(bare);
    assert.deepEqual(byType(readOfficeMetadata(input).warnings)['saved-folder'].folders, [MAC]);
    const out = writeOfficeMetadata(input, {});
    assert.equal(text(out, 'xl/workbook.xml'), workbook(''));
  });

  test('only the absPath goes when its wrapper holds something else', () => {
    const other = '<x15:workbookPr chartTrackingRefBase="1"/>';
    const inner = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x15">${other}<x15ac:absPath url="${WIN}" xmlns:x15ac="${AC}"/></mc:Choice></mc:AlternateContent>`;
    const out = writeOfficeMetadata(xlsx(inner), {});
    assert.equal(text(out, 'xl/workbook.xml'), workbook(`<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x15">${other}</mc:Choice></mc:AlternateContent>`));
  });

  test('keepSavedFolder copies workbook.xml as it is', () => {
    const input = xlsx(WRAPPED);
    const out = writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } }, { keepSavedFolder: true });
    assert.equal(text(out, 'xl/workbook.xml'), workbook(WRAPPED));
  });

  test('a workbook without it is copied byte for byte', () => {
    const input = xlsx('');
    const out = writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } });
    const raw = (b) => {
      const e = readZip(b).entries.find((x) => x.name === 'xl/workbook.xml');
      return b.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
    };
    assert.deepEqual(raw(out), raw(input));
  });

  test('a workbook embedded in a Word document loses it too', () => {
    const input = docx(WRAPPED);
    assert.ok(byType(readOfficeMetadata(input).warnings)['embedded-documents'], 'the embedded workbook is reported');
    const out = writeOfficeMetadata(input, {});
    const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Microsoft_Excel_Worksheet.xlsx').read();
    assert.equal(text(inner, 'xl/workbook.xml'), workbook(''));
  });

  test('the note in the app, and the line after saving', async () => {
    const doc = await openFile('budget.xlsx', xlsx(WRAPPED));
    const note = doc.hidden.find((n) => n.type === 'saved-folder');
    assert.ok(note, 'a note');
    assert.equal(note.text, `The workbook remembers the folder it was last saved in, ${WIN}, which can show a user name and folder names. metaset leaves this out of the new copy.`);
    assert.equal(note.dropped, true);
    assert.doesNotMatch(note.text, /safe/i);
    const after = await openFile('budget.xlsx', writeOfficeMetadata(xlsx(WRAPPED), {}));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['folder it was saved in']);
  });
});
