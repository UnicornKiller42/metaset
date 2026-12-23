// An address whose scheme has more than one part, as a JDBC URL does
// (jdbc:mysql://user:password@host/db), keeps its sign-in in the same place
// as https:// (see connection-string-url-logins), and so does an address that
// is the whole of a quoted Extended Properties="..." value. Both are found
// and taken out the same way; the rest of the string stays.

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
const webConn = (url) => `<connection id="3" name="Report" type="4" refreshedVersion="8" background="1" saveData="1"><webPr sourceData="1" parsePre="1" consecutive="1" xl2000="1" url="${esc(url)}" htmlTables="1"/></connection>`;

describe('a sign-in in a JDBC address or a quoted Extended Properties address', () => {
  test('reported and removed, the rest of each value kept', () => {
    const before = [
      dbConn(`Provider=MSDASQL.1;Data Source=jdbc:mysql://jdoe_fake:${PASSWORD}@db.example.com:3306/orders?ssl=true`),
      dbConn(`Data Source="jdbc:postgresql://jane_fake:${PASSWORD}@pg.example.org/sales";Catalog=x`),
      dbConn(`Provider=MSDASQL.1;Data Source=mongodb+srv://mo_fake:${PASSWORD}@cluster.example.com/db`),
      dbConn(`Provider=MSDASQL.1;Extended Properties="https://ep_fake:${PASSWORD}@feed.example.com/x?a=b"`),
      webConn(`jdbc:sqlserver://web_fake:${PASSWORD}@db.example.org/report`),
    ];
    const after = [
      dbConn('Provider=MSDASQL.1;Data Source=jdbc:mysql://db.example.com:3306/orders?ssl=true'),
      dbConn('Data Source="jdbc:postgresql://pg.example.org/sales";Catalog=x'),
      dbConn('Provider=MSDASQL.1;Data Source=mongodb+srv://cluster.example.com/db'),
      dbConn('Provider=MSDASQL.1;Extended Properties="https://feed.example.com/x?a=b"'),
      webConn('jdbc:sqlserver://db.example.org/report'),
    ];
    const input = xlsx(before.join(''));
    const all = readOfficeMetadata(input);
    const w = byType(all.warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.deepEqual(w.users, ['jdoe_fake', 'jane_fake', 'mo_fake', 'ep_fake', 'web_fake']);
    assert.equal(w.passwords, 5);
    assert.ok(!JSON.stringify(all).includes(PASSWORD), 'never the password itself');
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(after.join('')));
    for (const v of [PASSWORD, '_fake']) assert.ok(!allText(out).includes(v), v);
    assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined);
    const plain = writeOfficeMetadata(input, { core: { title: 'Orders' } }, {});
    assert.equal(text(plain, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
  });

  test('no sign-in, or an @ after the host or in the query, stays as it is', () => {
    for (const conn of [
      dbConn('Data Source=jdbc:mysql://db.example.com/people/@jdoe'),
      dbConn('Data Source=jdbc:mysql://db.example.com/x?user=a@example.org'),
      dbConn('Extended Properties="https://feed.example.com/x?mail=a@example.org"'),
      dbConn('Extended Properties="DSN=Feed;Timeout=30"'),
      dbConn('Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Orders;Extended Properties=""'),
      dbConn('Data Source=jdbc:mysql:db@example.com'),
    ]) {
      const input = xlsx(conn);
      assert.equal(byType(readOfficeMetadata(input).warnings)['connection-logins'], undefined, conn);
      assert.equal(text(writeOfficeMetadata(input, {}, { removeAll: true }), 'xl/connections.xml'), connections(conn), conn);
    }
  });

  test('a long value with no sign-in takes no time', () => {
    const conns = [
      `Data Source=${'a:'.repeat(100000)}`,
      `Data Source=jdbc${':a'.repeat(100000)}`,
      `Extended Properties="${'a:'.repeat(100000)}"`,
    ];
    for (const conn of conns) {
      const input = xlsx(dbConn(conn));
      const t0 = Date.now();
      readOfficeMetadata(input);
      writeOfficeMetadata(input, {}, { removeAll: true });
      assert.ok(Date.now() - t0 < 2000, `${Date.now() - t0} ms`);
    }
  });
});
