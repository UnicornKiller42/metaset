// An Excel web query keeps the address it reads in xl/connections.xml
// (<webPr url="...">), and a data source file can be named by its address
// (odcFile, sourceFile). An address written as https://user:password@host/
// keeps the user name and the password, as a connection string's User ID=
// and Password= do: metaset reports the user name and that a password is
// there, never the password, and "Remove everything" takes the user:password@
// part out; the rest of the address stays.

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
const PASSWORD = 'Fake-Pa55word';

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
const connections = (inner) => `${XML}<connections xmlns="${S}">${inner}</connections>`;
const xlsx = (inner) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['xl/workbook.xml', WORKBOOK], ['xl/_rels/workbook.xml.rels', WB_RELS],
  ['xl/worksheets/sheet1.xml', SHEET],
  ['xl/connections.xml', connections(inner)],
]);
const webConn = (url) => `<connection id="3" name="Report" type="4" refreshedVersion="8" background="1" saveData="1"><webPr sourceData="1" parsePre="1" consecutive="1" xl2000="1" url="${esc(url)}" htmlTables="1"/></connection>`;
const odcConn = (odc) => `<connection id="4" name="Cube" type="5" refreshedVersion="8" odcFile="${esc(odc)}"><dbPr connection="Provider=MSOLAP.8;Data Source=olap.example.org" command="Sales" commandType="1"/></connection>`;

describe('a user name and password in the address of a web query', () => {
  test('readOfficeMetadata names the user and says a password is saved, never the password', () => {
    const input = xlsx(webConn(`https://jdoe_fake:${PASSWORD}@reports.example.com/sales/today.html?q=1`));
    const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.deepEqual(w.users, ['jdoe_fake']);
    assert.equal(w.passwords, 1);
    assert.deepEqual(w.parts, ['xl/connections.xml']);
    assert.ok(!JSON.stringify(readOfficeMetadata(input)).includes(PASSWORD), 'never the password itself');
  });

  test('remove everything takes user:password@ out and keeps the rest; a plain save keeps it', () => {
    const input = xlsx(webConn(`https://jdoe_fake:${PASSWORD}@reports.example.com/sales/today.html?q=a@b`)
      + odcConn(`https://jane.doe%40example.org:${PASSWORD}@share.example.org/Data Sources/Sales.odc`));
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(webConn('https://reports.example.com/sales/today.html?q=a@b')
      + odcConn('https://share.example.org/Data Sources/Sales.odc')));
    for (const v of [PASSWORD, 'jdoe_fake', 'jane.doe']) assert.ok(!allText(out).includes(v), v);
    assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined);
    const plain = writeOfficeMetadata(input, { core: { title: 'Sales' } }, {});
    assert.equal(text(plain, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
  });

  test('a user name alone counts; an address without one, or an @ after the host, does not', () => {
    const w = byType(readOfficeMetadata(xlsx(webConn('ftp://jdoe_fake@ftp.example.com/pub/sales.txt'))).warnings)['connection-logins'];
    assert.deepEqual({ users: w?.users, passwords: w?.passwords }, { users: ['jdoe_fake'], passwords: 0 });
    for (const url of ['https://reports.example.com/sales/today.html', 'https://reports.example.com/people/@jdoe', 'https://reports.example.com/?mail=a@example.org']) {
      const input = xlsx(webConn(url));
      assert.equal(byType(readOfficeMetadata(input).warnings)['connection-logins'], undefined, url);
      assert.equal(text(writeOfficeMetadata(input, {}, { removeAll: true }), 'xl/connections.xml'), connections(webConn(url)), url);
    }
  });

  test('the note in the app, and what the save removed', async () => {
    const input = xlsx(webConn(`https://jdoe_fake:${PASSWORD}@reports.example.com/sales/today.html`));
    const doc = await openFile('sales.xlsx', input);
    const note = doc.hidden.find((n) => n.type === 'connection-logins');
    assert.ok(note);
    assert.match(note.text, /^A data connection in this workbook keeps the user name it signs in with, .*jdoe_fake.* and a saved password\./);
    assert.ok(!note.text.includes(PASSWORD));
    const after = await openFile('sales.xlsx', writeOfficeMetadata(input, {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['sign-in details in data connections']);
  });
});
