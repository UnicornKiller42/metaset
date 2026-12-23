// In a connection string a ';' ends an address unless what follows it is no
// key=value pair: jdbc:sqlserver://host:1433;user=jdoe@contoso.com;password=...
// keeps no sign-in in its address, and the '@' of the user name or of the
// password belongs to the pairs after it.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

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
const dbConn = (conn) => `<connection id="5" name="Feed" type="5" refreshedVersion="8" background="1"><dbPr connection="${esc(conn)}" command="Orders" commandType="2"/></connection>`;

describe('an @ in a pair after an address with no sign-in', () => {
  test('the pairs are read as pairs and the address stays whole', () => {
    const before = [
      dbConn(`Provider=MSDASQL.1;Extended Properties="jdbc:sqlserver://sql.example.com:1433;databaseName=Orders;user=ad_fake@contoso.example.com;password=${PASSWORD}"`),
      dbConn(`Provider=MSDASQL.1;Extended Properties="jdbc:sqlserver://sql.example.com:1433;databaseName=Orders;user=uid_fake;password=p@${PASSWORD}"`),
      dbConn(`Provider=MSDASQL.1;Extended Properties="https://web_fake:p;${PASSWORD}@feed.example.com/x;Timeout=30"`),
    ];
    const after = [
      dbConn('Provider=MSDASQL.1;Extended Properties="jdbc:sqlserver://sql.example.com:1433;databaseName=Orders"'),
      dbConn('Provider=MSDASQL.1;Extended Properties="jdbc:sqlserver://sql.example.com:1433;databaseName=Orders"'),
      dbConn('Provider=MSDASQL.1;Extended Properties="https://feed.example.com/x;Timeout=30"'),
    ];
    const input = xlsx(before.join(''));
    const all = readOfficeMetadata(input);
    const w = byType(all.warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.deepEqual(w.users, ['ad_fake@contoso.example.com', 'uid_fake', 'web_fake']);
    assert.equal(w.passwords, 3);
    assert.equal(w.count, 3);
    assert.ok(!JSON.stringify(all).includes(PASSWORD), 'never the password itself');
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(after.join('')));
    for (const v of [PASSWORD, '_fake']) assert.ok(!allText(out).includes(v), v);
    const plain = writeOfficeMetadata(input, { core: { title: 'Orders' } }, {});
    assert.equal(text(plain, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
  });

  test('a long run of pairs after an address reads at once', () => {
    const conn = `Provider=MSDASQL.1;Extended Properties="jdbc:x://h${';a=b@c'.repeat(40000)};user=uid_fake@example.com"`;
    const input = xlsx(dbConn(conn));
    const t = Date.now();
    const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
    writeOfficeMetadata(input, {}, { removeAll: true });
    assert.deepEqual(w.users, ['uid_fake@example.com']);
    assert.ok(Date.now() - t < 2000);
  });
});
