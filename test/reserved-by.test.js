// "Password to modify" and "Read-only recommended" (Save As > General
// Options) make Excel write <fileSharing userName="Jane Doe" .../> to
// xl/workbook.xml, and Excel shows that name as "reserved by" when the file
// is opened. metaset reports it and leaves the name out of every save,
// unless keepReservedBy is set; the password hash and the recommendation stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder('latin1').decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));

// What Excel writes after Save As > General Options, before workbookPr.
const LOCK = 'readOnlyRecommended="1" algorithmName="SHA-512" hashValue="bWV0YXNldCB0ZXN0IGhhc2g=" saltValue="c2FsdHNhbHQ=" spinCount="100000"';
const SHARING = `<fileSharing ${LOCK} userName="Jane Doe"/>`;
const workbook = (inner) => `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}">`
  + `<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27425"/>${inner}<workbookPr defaultThemeVersion="202300"/>`
  + '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300"/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';

const xlsx = (inner, { props = true } = {}) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + `${props ? '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' : ''}</Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>`
    + `${props ? `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>` : ''}</Relationships>`],
  ['xl/workbook.xml', workbook(inner)],
  ...(props ? [['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Erika Muster</dc:creator></cp:coreProperties>`]] : []),
]);

// A Word document with that workbook embedded (the data behind a chart).
const docx = (inner) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/document.xml" ContentType="application/xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document/>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', xlsx(inner, { props: false })],
]);

describe('the name on a workbook reservation (fileSharing userName)', () => {
  test('is reported, with the name', () => {
    const w = byType(readOfficeMetadata(xlsx(SHARING)).warnings)['reserved-by'];
    assert.ok(w, 'a reserved-by warning');
    assert.deepEqual(w.names, ['Jane Doe']);
    assert.deepEqual(w.parts, ['xl/workbook.xml']);
    assert.equal(w.dropped, true);
  });

  test('a plain save leaves the name out and keeps the password and the rest of workbook.xml', () => {
    const out = writeOfficeMetadata(xlsx(SHARING), { core: { creator: 'Erika Muster' } });
    assert.equal(text(out, 'xl/workbook.xml'), workbook(`<fileSharing ${LOCK}/>`));
    assert.ok(!allText(out).includes('Jane Doe'), 'the name is gone from every part');
    assert.equal(byType(readOfficeMetadata(out).warnings)['reserved-by'], undefined);
  });

  test('"Remove everything" leaves it out too', () => {
    const out = writeOfficeMetadata(xlsx(SHARING), {}, { removeAll: true });
    assert.ok(!allText(out).includes('Jane Doe'));
  });

  test('another prefix, single quotes and an escaped name', () => {
    const inner = `<x:fileSharing xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" userName='J&amp;D Doe' readOnlyRecommended='1'/>`;
    const input = xlsx(inner);
    assert.deepEqual(byType(readOfficeMetadata(input).warnings)['reserved-by'].names, ['J&D Doe']);
    const out = writeOfficeMetadata(input, {});
    assert.equal(text(out, 'xl/workbook.xml'), workbook(`<x:fileSharing xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" readOnlyRecommended='1'/>`));
  });

  test('a fileSharing without a name is not reported and is copied byte for byte', () => {
    const input = xlsx(`<fileSharing ${LOCK}/>`);
    assert.equal(byType(readOfficeMetadata(input).warnings)['reserved-by'], undefined);
    const out = writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } });
    const raw = (b) => {
      const e = readZip(b).entries.find((x) => x.name === 'xl/workbook.xml');
      return b.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
    };
    assert.deepEqual(raw(out), raw(input));
  });

  test('keepReservedBy copies workbook.xml as it is', () => {
    const out = writeOfficeMetadata(xlsx(SHARING), { core: { creator: 'Erika Muster' } }, { keepReservedBy: true });
    assert.equal(text(out, 'xl/workbook.xml'), workbook(SHARING));
  });

  test('the saved folder and the name both go from the same workbook.xml', () => {
    const AC = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac';
    const folder = `<x15ac:absPath url="C:\\Users\\jdoe\\Documents\\" xmlns:x15ac="${AC}"/>`;
    const out = writeOfficeMetadata(xlsx(`${SHARING}${folder}`), {});
    assert.equal(text(out, 'xl/workbook.xml'), workbook(`<fileSharing ${LOCK}/>`));
  });

  test('a workbook embedded in a Word document loses it too', () => {
    const input = docx(SHARING);
    const w = byType(readOfficeMetadata(input).warnings)['embedded-documents'];
    assert.ok(w, 'the embedded workbook is reported');
    assert.ok(w.names.includes('Jane Doe'));
    const out = writeOfficeMetadata(input, {});
    const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Microsoft_Excel_Worksheet.xlsx').read();
    assert.equal(text(inner, 'xl/workbook.xml'), workbook(`<fileSharing ${LOCK}/>`));
  });

  test('the note in the app, and the line after saving', async () => {
    const doc = await openFile('budget.xlsx', xlsx(SHARING));
    const note = doc.hidden.find((n) => n.type === 'reserved-by');
    assert.ok(note, 'a note');
    assert.equal(note.text, 'The workbook names the person who set its password to modify or read-only recommendation, Jane Doe, and Excel shows that name when the file is opened. metaset leaves the name out of the new copy; the password and the recommendation stay.');
    assert.equal(note.dropped, true);
    assert.doesNotMatch(note.text, /safe/i);
    const after = await openFile('budget.xlsx', writeOfficeMetadata(xlsx(SHARING), {}));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['name on the password to modify']);
  });
});
