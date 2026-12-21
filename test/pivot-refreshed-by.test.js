// A pivot table's cache (xl/pivotCache/pivotCacheDefinition1.xml) names
// whoever refreshed it last in its refreshedBy attribute. metaset reports
// it and leaves the name out of every save, unless keepRefreshedBy is set;
// the cached data and the refresh date stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone, hiddenNotes } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder('latin1').decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));

// What Excel writes for a pivot table over A1:B3 of Sheet1.
const ATTRS = 'r:id="rId1" refreshOnLoad="1" refreshedDate="45580.4983" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="2"';
const cacheDef = (by) => `${XML}<pivotCacheDefinition xmlns="${S}" xmlns:r="${R}" ${ATTRS}${by}>`
  + '<cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="Sheet1"/></cacheSource>'
  + '<cacheFields count="2"><cacheField name="Item" numFmtId="0"><sharedItems/></cacheField><cacheField name="Amount" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="2"/></cacheField></cacheFields></pivotCacheDefinition>';
const DEF = 'xl/pivotCache/pivotCacheDefinition1.xml';
const RECORDS = 'xl/pivotCache/pivotCacheRecords1.xml';
const RECORDS_XML = `${XML}<pivotCacheRecords xmlns="${S}" count="2"><r><s v="a"/><n v="1"/></r><r><s v="b"/><n v="2"/></r></pivotCacheRecords>`;

const xlsx = (by = ' refreshedBy="Paula Pivot"', { props = true, second = null } = {}) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + `<Override PartName="/${DEF}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>`
    + `<Override PartName="/${RECORDS}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>`
    + `${props ? '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' : ''}</Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>`
    + `${props ? `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>` : ''}</Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><pivotCaches><pivotCache cacheId="1" r:id="rId3"/></pivotCaches></workbook>`],
  ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId3" Type="${R}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`],
  [DEF, cacheDef(by)],
  ['xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`],
  [RECORDS, RECORDS_XML],
  ...(second ? [['xl/pivotCache/pivotCacheDefinition2.xml', cacheDef(second)]] : []),
  ...(props ? [['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Erika Muster</dc:creator></cp:coreProperties>`]] : []),
]);

// A Word document with that workbook embedded (the data behind a chart).
const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/document.xml" ContentType="application/xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document/>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', xlsx(undefined, { props: false })],
]);

const raw = (b, name) => {
  const e = readZip(b).entries.find((x) => x.name === name);
  return b.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
};

describe('the name on a pivot table refresh (refreshedBy)', () => {
  test('is reported, with the name', () => {
    const w = byType(readOfficeMetadata(xlsx()).warnings)['refreshed-by'];
    assert.ok(w, 'a refreshed-by warning');
    assert.deepEqual(w.names, ['Paula Pivot']);
    assert.deepEqual(w.parts, [DEF]);
    assert.equal(w.count, 1);
    assert.equal(w.dropped, true);
  });

  test('a plain save leaves the name out and keeps the rest of the cache', () => {
    const input = xlsx();
    const out = writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } });
    assert.equal(text(out, DEF), cacheDef(''));
    assert.ok(!allText(out).includes('Paula Pivot'), 'the name is gone from every part');
    assert.deepEqual(raw(out, RECORDS), raw(input, RECORDS), 'the records are copied byte for byte');
    assert.deepEqual(raw(out, 'xl/workbook.xml'), raw(input, 'xl/workbook.xml'));
    assert.equal(byType(readOfficeMetadata(out).warnings)['refreshed-by'], undefined);
  });

  test('"Remove everything" leaves it out too', () => {
    const out = writeOfficeMetadata(xlsx(), {}, { removeAll: true });
    assert.ok(!allText(out).includes('Paula Pivot'));
  });

  test('two caches, single quotes and an escaped name', () => {
    const input = xlsx(" refreshedBy='P&amp;P Pivot'", { second: ' refreshedBy="Otto Other"' });
    const w = byType(readOfficeMetadata(input).warnings)['refreshed-by'];
    assert.deepEqual(w.names, ['P&P Pivot', 'Otto Other']);
    assert.equal(w.count, 2);
    const out = writeOfficeMetadata(input, {});
    assert.equal(text(out, DEF), cacheDef(''));
    assert.equal(text(out, 'xl/pivotCache/pivotCacheDefinition2.xml'), cacheDef(''));
  });

  test('a cache without a name is not reported and is copied byte for byte', () => {
    const input = xlsx('');
    assert.equal(byType(readOfficeMetadata(input).warnings)['refreshed-by'], undefined);
    const out = writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } });
    assert.deepEqual(raw(out, DEF), raw(input, DEF));
  });

  test('keepRefreshedBy copies the cache as it is', () => {
    const out = writeOfficeMetadata(xlsx(), { core: { creator: 'Erika Muster' } }, { keepRefreshedBy: true });
    assert.equal(text(out, DEF), cacheDef(' refreshedBy="Paula Pivot"'));
  });

  test('a workbook embedded in a Word document loses it too', () => {
    const input = docx();
    const w = byType(readOfficeMetadata(input).warnings)['embedded-documents'];
    assert.ok(w, 'the embedded workbook is reported');
    assert.ok(w.names.includes('Paula Pivot'));
    const out = writeOfficeMetadata(input, {});
    const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Microsoft_Excel_Worksheet.xlsx').read();
    assert.equal(text(inner, DEF), cacheDef(''));
  });

  test('the note in the app, and the line after saving', async () => {
    const doc = await openFile('sales.xlsx', xlsx());
    const note = doc.hidden.find((n) => n.type === 'refreshed-by');
    assert.ok(note, 'a note');
    assert.equal(note.text, 'A pivot table in this workbook names the person who last refreshed it, Paula Pivot. metaset leaves the name out of the new copy; the data and the refresh date stay.');
    assert.equal(note.dropped, true);
    const after = await openFile('sales.xlsx', writeOfficeMetadata(xlsx(), {}));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['name on the pivot table refresh']);
  });

  test('the note names six people at most and counts the rest', () => {
    const names = ['Ann', 'Ben', 'Cy', 'Di', 'Ed', 'Flo', 'Gus', 'Hal'];
    const noteFor = (n) => hiddenNotes([{ type: 'refreshed-by', count: 1, names: names.slice(0, n) }])[0].text;
    assert.match(noteFor(6), /refreshed it, Ann, Ben, Cy, Di, Ed, Flo\. metaset/);
    assert.match(noteFor(7), /refreshed it, Ann, Ben, Cy, Di, Ed, Flo and 1 more\. metaset/);
    assert.match(noteFor(8), /refreshed it, Ann, Ben, Cy, Di, Ed, Flo and 2 more\. metaset/);
  });
});
