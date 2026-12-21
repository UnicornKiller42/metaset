// A cell formula that links to another program's document by DDE, such as
// =WINWORD|'C:\Users\jdoe\Documents\Report.docx'!OLE_LINK1, keeps the path
// in xl/externalLinks/externalLinkN.xml as text, not as a relationship:
// <ddeLink ddeService="WINWORD" ddeTopic="C:\Users\...\Report.docx">.
// metaset reports it with the other local links, and "remove everything"
// shortens it to the file name.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const DOC = 'C:\\Users\\quinn.marlowe\\Documents\\Report #2.docx';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));

const CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
  + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
  + '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>'
  + '<Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>';
const PKG_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
const WB_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>`
  + `<Relationship Id="rId2" Type="${R}/externalLink" Target="externalLinks/externalLink1.xml"/>`
  + `<Relationship Id="rId3" Type="${R}/externalLink" Target="externalLinks/externalLink2.xml"/></Relationships>`;
const WORKBOOK = `${XML}<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>`
  + '<externalReferences><externalReference r:id="rId2"/><externalReference r:id="rId3"/></externalReferences></workbook>';
const SHEET = `${XML}<worksheet xmlns="${S}"><sheetData><row r="1"><c r="A1"><f>[1]!OLE_LINK1</f><v>12</v></c><c r="B1"><f>[2]!Topics</f><v>0</v></c></row></sheetData></worksheet>`;
const dde = (service, topic, item) => `${XML}<externalLink xmlns="${S}"><ddeLink ddeService="${service}" ddeTopic="${topic.replace(/&/g, '&amp;')}">`
  + `<ddeItems><ddeItem name="${item}" advise="1"><values rows="1" cols="1"><value t="n"><val>12</val></value></values></ddeItem></ddeItems></ddeLink></externalLink>`;

const book = (topic) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['xl/workbook.xml', WORKBOOK], ['xl/_rels/workbook.xml.rels', WB_RELS],
  ['xl/worksheets/sheet1.xml', SHEET],
  ['xl/externalLinks/externalLink1.xml', dde('WINWORD', topic, 'OLE_LINK1')],
  ['xl/externalLinks/externalLink2.xml', dde('WINWORD', 'System', 'Topics')],
]);

describe('DDE links in a workbook', () => {
  test('readOfficeMetadata reports the document a DDE link names', () => {
    const links = byType(readOfficeMetadata(book(DOC)).warnings)['local-file-links'];
    assert.ok(links);
    assert.equal(links.count, 1, 'the System topic is not a path');
    assert.deepEqual(links.targets, [DOC]);
    assert.deepEqual(links.parts, ['xl/externalLinks/externalLink1.xml']);
  });

  test('remove everything shortens the topic to the file name and keeps the rest', () => {
    const input = book(DOC);
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    for (const v of ['quinn', 'marlowe', 'Users']) assert.ok(!allText(out).includes(v), v);
    assert.equal(text(out, 'xl/externalLinks/externalLink1.xml'), dde('WINWORD', 'Report #2.docx', 'OLE_LINK1'), 'only the path changes');
    assert.equal(text(out, 'xl/externalLinks/externalLink2.xml'), text(input, 'xl/externalLinks/externalLink2.xml'));
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
  });

  test('a Mac path is shortened too; a plain save keeps the link', () => {
    const mac = '/Users/qmarlowe/Documents/Report.docx';
    const out = writeOfficeMetadata(book(mac), {}, { removeAll: true });
    assert.equal(text(out, 'xl/externalLinks/externalLink1.xml'), dde('WINWORD', 'Report.docx', 'OLE_LINK1'));
    const kept = writeOfficeMetadata(book(DOC), { core: { title: 'Budget' } }, {});
    assert.equal(text(kept, 'xl/externalLinks/externalLink1.xml'), text(book(DOC), 'xl/externalLinks/externalLink1.xml'));
  });
});
