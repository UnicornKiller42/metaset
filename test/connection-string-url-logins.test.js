// A connection string can hold an address as one of its values, as an
// OData feed or a Power Query source does: Data Source=https://user:password@
// host/feed. Like an address in webPr url (see connection-url-logins), its
// user name is reported, the password only said to be there, and "Remove
// everything" takes the user:password@ part out; the rest of the string,
// quotes included, stays.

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
const dbConn = (conn) => `<connection id="5" name="Feed" type="5" refreshedVersion="8" background="1"><dbPr connection="${esc(conn)}" command="Orders" commandType="2"/></connection>`;
const FEED = 'Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Orders;Extended Properties=""';

describe('a user name and password in an address inside a connection string', () => {
  test('readOfficeMetadata names the user and says a password is saved, never the password', () => {
    const input = xlsx(dbConn(`Provider=MSDASQL.1;Data Source = https://jdoe_fake:${PASSWORD}@feed.example.com/odata/Orders ;Persist Security Info=True`));
    const all = readOfficeMetadata(input);
    const w = byType(all.warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.deepEqual(w.users, ['jdoe_fake']);
    assert.equal(w.passwords, 1);
    assert.deepEqual(w.parts, ['xl/connections.xml']);
    assert.match(w.message, /out of the connection\.$/);
    assert.ok(!JSON.stringify(all).includes(PASSWORD), 'never the password itself');
  });

  test('remove everything takes user:password@ out of plain, quoted and nested values and keeps the rest', () => {
    const before = [
      `Provider=MSDASQL.1;Data Source = https://jdoe_fake:${PASSWORD}@feed.example.com/odata/Orders ;Persist Security Info=True`,
      `Provider=MSOLAP;Data Source="https://jane.doe%40example.org:Pa""ss@olap.example.org/cube?q=a@b";Catalog=Sales`,
      `Provider=MSDASQL.1;Extended Properties="DSN=Feed;URL=https://jdoe_fake:${PASSWORD}@feed.example.org/v4/;Timeout=30"`,
    ];
    const after = [
      'Provider=MSDASQL.1;Data Source = https://feed.example.com/odata/Orders ;Persist Security Info=True',
      'Provider=MSOLAP;Data Source="https://olap.example.org/cube?q=a@b";Catalog=Sales',
      'Provider=MSDASQL.1;Extended Properties="DSN=Feed;URL=https://feed.example.org/v4/;Timeout=30"',
    ];
    const input = xlsx(before.map(dbConn).join(''));
    const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
    assert.deepEqual({ users: w.users, passwords: w.passwords, count: w.count }, { users: ['jdoe_fake', 'jane.doe@example.org'], passwords: 3, count: 3 });
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(after.map(dbConn).join('')));
    for (const v of [PASSWORD, 'jdoe_fake', 'jane.doe', 'Pa""ss']) assert.ok(!allText(out).includes(esc(v)), v);
    assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined);
    const plain = writeOfficeMetadata(input, { core: { title: 'Orders' } }, {});
    assert.equal(text(plain, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
  });

  test('an address with no sign-in, or an @ after the host, stays as it is', () => {
    for (const conn of [FEED, 'Provider=MSDASQL.1;Data Source=https://feed.example.com/people/@jdoe', 'Data Source=https://feed.example.com/?mail=a@example.org;Catalog=x']) {
      const input = xlsx(dbConn(conn));
      assert.equal(byType(readOfficeMetadata(input).warnings)['connection-logins'], undefined, conn);
      assert.equal(text(writeOfficeMetadata(input, {}, { removeAll: true }), 'xl/connections.xml'), connections(dbConn(conn)), conn);
    }
  });

  test('the note in the app, and what the save removed', async () => {
    const input = xlsx(dbConn(`Provider=MSDASQL.1;Data Source=https://jdoe_fake:${PASSWORD}@feed.example.com/odata`));
    const doc = await openFile('orders.xlsx', input);
    const note = doc.hidden.find((n) => n.type === 'connection-logins');
    assert.ok(note);
    assert.match(note.text, /jdoe_fake.* and a saved password\./);
    assert.ok(!note.text.includes(PASSWORD));
    const after = await openFile('orders.xlsx', writeOfficeMetadata(input, {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['sign-in details in data connections']);
  });
});
