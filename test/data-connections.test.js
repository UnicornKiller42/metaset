// A workbook that imports data (From Text/CSV, From Access, an .odc data
// source, a web query on a local file) keeps the source in xl/connections.xml
// as attribute text, not as a relationship: textPr sourceFile, connection
// odcFile and sourceFile, webPr url, and the dbPr / olapPr connection string
// and command ("...;Data Source=C:\Users\jdoe\...;..."). Every one names the
// folder the data came from, and so the author's account. metaset reports
// these paths with the other local links, and "remove everything" shortens
// them to the file name.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const CSV = 'C:\\Users\\jane.doe\\Desktop\\Exports\\sales 2026.csv';
const ACCDB = 'C:\\Users\\jane.doe\\Documents\\Finance\\Orders.accdb';
const ODC = 'C:\\Users\\jane.doe\\Documents\\My Data Sources\\Orders.odc';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');

const CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
  + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
  + '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>';
const PKG_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
const WB_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>`
  + `<Relationship Id="rId2" Type="${R}/connections" Target="connections.xml"/></Relationships>`;
const WORKBOOK = `${XML}<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`;
const SHEET = `${XML}<worksheet xmlns="${S}"><sheetData/></worksheet>`;

// What Excel for Windows writes for Data > From Text/CSV (legacy import)
// and for Data > From Access through an .odc file.
const ace = (path) => `Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=${path};Mode=Share Deny Write;Extended Properties="";Jet OLEDB:Engine Type=6`;
const textConn = (path) => `<connection id="1" name="sales 2026" type="6" refreshedVersion="8" background="1" saveData="1"><textPr codePage="65001" sourceFile="${esc(path)}" comma="1"><textFields count="2"><textField/><textField/></textFields></textPr></connection>`;
const accessConn = (path, odc) => `<connection id="2" odcFile="${esc(odc)}" keepAlive="1" name="Orders" type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="${esc(ace(path))}" command="Orders" commandType="3"/></connection>`;
const webConn = (url) => `<connection id="3" name="Report" type="4" refreshedVersion="8" background="1" saveData="1"><webPr sourceData="1" parsePre="1" consecutive="1" xl2000="1" url="${esc(url)}" htmlTables="1"/></connection>`;
// Power Query: the connection string names no file, and stays as it is.
const queryConn = '<connection id="4" keepAlive="1" name="Query - Table1" description="Connection to the \'Table1\' query in the workbook." type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Table1;Extended Properties=&quot;&quot;" command="SELECT * FROM [Table1]"/></connection>';
const connections = (inner) => `${XML}<connections xmlns="${S}">${inner}</connections>`;

const xlsx = (inner) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['xl/workbook.xml', WORKBOOK], ['xl/_rels/workbook.xml.rels', WB_RELS],
  ['xl/worksheets/sheet1.xml', SHEET],
  ['xl/connections.xml', connections(inner)],
]);
const imports = () => xlsx(textConn(CSV) + accessConn(ACCDB, ODC) + queryConn);

describe('Excel data connections', () => {
  test('readOfficeMetadata reports the paths in xl/connections.xml with the other local links', () => {
    const links = byType(readOfficeMetadata(imports()).warnings)['local-file-links'];
    assert.ok(links, 'the paths are reported');
    assert.equal(links.count, 3, 'the CSV file, the .odc file and the Access database');
    assert.deepEqual(links.targets, [ODC, ACCDB, CSV].sort());
    assert.deepEqual(links.parts, ['xl/connections.xml']);
  });

  test('a Power Query connection names no file and is not reported', () => {
    assert.equal(byType(readOfficeMetadata(xlsx(queryConn)).warnings)['local-file-links'], undefined);
  });

  test('remove everything shortens them to the file name and keeps the rest of each connection', () => {
    const out = writeOfficeMetadata(imports(), {}, { removeAll: true });
    for (const v of ['jane.doe', 'Exports', 'Finance', 'My Data Sources', 'Users']) assert.ok(!allText(out).includes(v), v);
    assert.equal(text(out, 'xl/connections.xml'), connections(textConn('sales 2026.csv') + accessConn('Orders.accdb', 'Orders.odc') + queryConn), 'only the paths change');
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
    const again = writeOfficeMetadata(out, {}, { removeAll: true });
    assert.equal(text(again, 'xl/connections.xml'), text(out, 'xl/connections.xml'), 'a second save has nothing left to do');
  });

  test('a web query on a local file, a network share and a Mac', () => {
    for (const [inner, short, gone] of [
      [webConn('file:///C:/Users/jane.doe/Reports/q4.htm'), webConn('q4.htm'), 'Reports'],
      [textConn('\\\\fileserver\\home\\jdoe\\sales.csv'), textConn('sales.csv'), 'fileserver'],
      [textConn('/Users/jane.doe/Desktop/sales.csv'), textConn('sales.csv'), 'Desktop'],
      [textConn('Macintosh HD:Users:jane.doe:Desktop:sales.csv'), textConn('sales.csv'), 'Desktop'],
    ]) {
      const input = xlsx(inner);
      assert.equal(byType(readOfficeMetadata(input).warnings)['local-file-links']?.count, 1, short);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'xl/connections.xml'), connections(short));
      assert.ok(!allText(out).includes(gone), gone);
    }
  });

  test('the offline cube file of an OLAP connection (olapPr localConnection)', () => {
    // A PivotTable on an OLAP cube, with an offline cube file for when the
    // server can't be reached: the server stays, the .cub path is shortened.
    const cub = 'C:\\Users\\jane.doe\\Documents\\Cubes\\Sales.cub';
    const olap = (path) => '<connection id="5" keepAlive="1" name="Sales cube" type="5" refreshedVersion="8" background="1">'
      + '<dbPr connection="Provider=MSOLAP.8;Integrated Security=SSPI;Data Source=olap.example.com;Initial Catalog=Sales" command="Sales" commandType="1"/>'
      + `<olapPr local="1" localConnection="${esc(`Provider=MSOLAP.8;Data Source=${path};Initial Catalog=Sales`)}" localRefresh="0" rowDrillCount="1000"/></connection>`;
    const input = xlsx(olap(cub));
    const links = byType(readOfficeMetadata(input).warnings)['local-file-links'];
    assert.deepEqual(links?.targets, [cub]);
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(olap('Sales.cub')), 'only the path changes');
    assert.ok(!allText(out).includes('jane.doe'));
  });

  test('a connection only the Data Model has (x15:oledbPr and x15:dataFeedPr)', () => {
    // A table imported in the Power Pivot window gets a connection of type
    // 100 whose connection string sits in the x15 extension alone.
    const ext = (inner) => '<extLst><ext uri="{DE250136-89BD-433C-8126-D09CA5730AF9}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
      + `<x15:connection id="Orders">${inner}</x15:connection></ext></extLst>`;
    const model = (path, feed) => `<connection id="6" keepAlive="1" name="Orders" type="100" refreshedVersion="8" minRefreshableVersion="5" saveData="1">${ext(
      `<x15:oledbPr connection="${esc(`Provider=Microsoft.ACE.OLEDB.12.0;Data Source=${path};Persist Security Info=false`)}"><x15:dbTables><x15:dbTable name="Orders"/></x15:dbTables></x15:oledbPr>`)}</connection>`
      + `<connection id="7" keepAlive="1" name="Feed" type="100" refreshedVersion="8" minRefreshableVersion="5" saveData="1">${ext(
        `<x15:dataFeedPr connection="${esc(`Data Source=${feed};Namespaces to Include=*;Max Received Message Size=4398046511104;Integrated Security=SSPI`)}"><x15:dbTables><x15:dbTable name="Orders"/></x15:dbTables></x15:dataFeedPr>`)}</connection>`;
    const feed = 'C:\\Users\\jane.doe\\Documents\\Feeds\\orders.atomsvc';
    const input = xlsx(model(ACCDB, feed));
    assert.deepEqual(byType(readOfficeMetadata(input).warnings)['local-file-links']?.targets, [ACCDB, feed].sort());
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(model('Orders.accdb', 'orders.atomsvc')), 'only the paths change');
    assert.ok(!allText(out).includes('jane.doe'));
  });

  test('a web query on the internet is not a local link', () => {
    const input = xlsx(webConn('https://example.com/report.htm'));
    assert.equal(byType(readOfficeMetadata(input).warnings)['local-file-links'], undefined);
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
  });

  test('a plain save keeps the connections as they are', () => {
    const input = imports();
    const out = writeOfficeMetadata(input, { core: { title: 'Sales' } }, {});
    assert.equal(text(out, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
  });

  test('the note in the app, and what the save removed', async () => {
    const doc = await openFile('sales.xlsx', imports());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.ok(note);
    assert.match(note.text, /^3 links in this document point to files on the computer it was made on/);
    const after = await openFile('sales.xlsx', writeOfficeMetadata(imports(), {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['folder paths of linked files']);
  });
});
