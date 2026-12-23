// A connection to SQL Server, an ODBC source or a password-protected Access
// database keeps more than a path in its connection string: Excel writes
// the computer it was set up on (Workstation ID=, WSID=), the user name
// (User ID=, UID=) and, when "Save password" was ticked, the password
// (Password=, PWD=). metaset reports the computer and user names and that a
// password is there, never the password, and "Remove everything" takes those
// pairs out of the string; the server and every other byte stay.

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
const dbConn = (id, conn, type = 5) => `<connection id="${id}" name="Sales ${id}" type="${type}" refreshedVersion="8" savePassword="1" background="1" saveData="1"><dbPr connection="${esc(conn)}" command="&quot;Sales&quot;.&quot;dbo&quot;.&quot;Orders&quot;" commandType="2"/></connection>`;

// What Excel writes for Data > From SQL Server (OLE DB, SQL login, "Save
// password" ticked) and for an ODBC data source.
const SQL = (login) => `Provider=SQLOLEDB.1;${login ? `Password=${PASSWORD};` : ''}Persist Security Info=True;${login ? 'User ID=jdoe_fake;' : ''}Initial Catalog=Sales;Data Source=sql01.example.com;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;${login ? 'Workstation ID=JDOE-LAPTOP;' : ''}Use Encryption for Data=False;Tag with column collation when possible=False`;
const ODBC = (login) => `DRIVER=SQL Server;SERVER=sql01.example.com;${login ? `UID=jdoe_fake;PWD=${PASSWORD};` : ''}APP=Microsoft Office;${login ? 'WSID=JDOE-LAPTOP;' : ''}DATABASE=Sales`;

describe('sign-in details in Excel data connections', () => {
  test('readOfficeMetadata names the computer and the user, and says a password is saved', () => {
    const w = byType(readOfficeMetadata(xlsx(dbConn(1, SQL(true)) + dbConn(2, ODBC(true), 1))).warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.equal(w.count, 2);
    assert.deepEqual(w.computers, ['JDOE-LAPTOP']);
    assert.deepEqual(w.users, ['jdoe_fake']);
    assert.equal(w.passwords, 2);
    assert.deepEqual(w.parts, ['xl/connections.xml']);
    assert.ok(!JSON.stringify(w).includes(PASSWORD), 'never the password itself');
  });

  test('remove everything takes the pairs out and keeps every other byte', () => {
    const input = xlsx(dbConn(1, SQL(true)) + dbConn(2, ODBC(true), 1));
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'xl/connections.xml'), connections(dbConn(1, SQL(false)) + dbConn(2, ODBC(false), 1)));
    for (const v of [PASSWORD, 'JDOE-LAPTOP', 'jdoe_fake']) assert.ok(!allText(out).includes(v), v);
    assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined);
    const plain = writeOfficeMetadata(input, { core: { title: 'Sales' } }, {});
    assert.equal(text(plain, 'xl/connections.xml'), text(input, 'xl/connections.xml'), 'a plain save keeps them');
  });

  test('quotes, braces, spaces around "=", any case, and the last pair', () => {
    for (const [conn, kept, found] of [
      // A quoted password can hold ';' and a doubled quote.
      ['Provider=MSOLAP.8;password = "x;y""z" ;Data Source=olap.example.com;user id = \'jane;doe\';Initial Catalog=Sales',
        'Provider=MSOLAP.8;Data Source=olap.example.com;Initial Catalog=Sales', { users: ['jane;doe'], passwords: 1 }],
      ['DRIVER={SQL Server};SERVER=sql01.example.com;pwd={fa;ke}}};DATABASE=Sales;wsid=JDOE-PC;',
        'DRIVER={SQL Server};SERVER=sql01.example.com;DATABASE=Sales;', { computers: ['JDOE-PC'], passwords: 1 }],
      ['Data Source=sql01.example.com;Initial Catalog=Sales;Workstation ID=JDOE-PC',
        'Data Source=sql01.example.com;Initial Catalog=Sales', { computers: ['JDOE-PC'] }],
      ['USER NAME=jdoe_fake', '', { users: ['jdoe_fake'] }],
      // An ODBC source reached through OLE DB: its own string in Extended Properties.
      ['Provider=MSDASQL.1;Persist Security Info=True;Extended Properties="DSN=Sales;UID=jdoe_fake;PWD=fake;WSID=JDOE-PC;DATABASE=Sales"',
        'Provider=MSDASQL.1;Persist Security Info=True;Extended Properties="DSN=Sales;DATABASE=Sales"', { computers: ['JDOE-PC'], users: ['jdoe_fake'], passwords: 1 }],
      // An Access database password, in what Excel writes for From Access.
      ['Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=Orders.accdb;Mode=Share Deny Write;Extended Properties="";Jet OLEDB:Database Password="fake";Jet OLEDB:Engine Type=6',
        'Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=Orders.accdb;Mode=Share Deny Write;Extended Properties="";Jet OLEDB:Engine Type=6', { passwords: 1 }],
    ]) {
      const input = xlsx(dbConn(1, conn));
      const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
      assert.deepEqual({ computers: w?.computers, users: w?.users, passwords: w?.passwords }, { computers: [], users: [], passwords: 0, ...found }, conn);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'xl/connections.xml'), connections(dbConn(1, kept)), conn);
    }
  });

  test('what names no one is not reported: Access\'s own user Admin, an empty password, Windows sign-in', () => {
    for (const conn of [
      'Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=Orders.accdb;Jet OLEDB:Database Password="";Jet OLEDB:Engine Type=6',
      'Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=Sales;Data Source=sql01.example.com;Password=',
      'Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Table1;Extended Properties=""',
    ]) assert.equal(byType(readOfficeMetadata(xlsx(dbConn(1, conn))).warnings)['connection-logins'], undefined, conn);
  });

  test('the note in the app, and what the save removed', async () => {
    const input = xlsx(dbConn(1, SQL(true)));
    const doc = await openFile('sales.xlsx', input);
    const note = doc.hidden.find((n) => n.type === 'connection-logins');
    assert.ok(note);
    assert.match(note.text, /^A data connection in this workbook keeps the name of the computer it was set up on, JDOE-LAPTOP, the user name it signs in with, jdoe_fake and a saved password\./);
    assert.ok(!note.text.includes(PASSWORD));
    const after = await openFile('sales.xlsx', writeOfficeMetadata(input, {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['sign-in details in data connections']);
  });
});

// The workbook behind a chart in a Word document or a slide deck is a
// package of its own, in word/embeddings or ppt/embeddings; one more can sit
// inside it. Its connections are cleaned with the outer file's, so the outer
// file's note names them too.
const DOCX_CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const docx = (embedded) => zip([
  ['[Content_Types].xml', DOCX_CT],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', embedded],
]);
const withInner = (bytes, inner) => zip([...readZip(bytes).entries.map((e) => [e.name, e.read()]), ['xl/embeddings/Microsoft_Excel_Worksheet1.xlsx', inner]]);
const EMB = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';

describe('sign-in details in an embedded workbook', () => {
  test('the outer file\'s note names them, two levels deep, never the password', () => {
    const inner = xlsx(dbConn(1, SQL(true)));
    const input = docx(withInner(xlsx(dbConn(1, ODBC(true), 1)), inner));
    const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.equal(w.count, 2);
    assert.deepEqual(w.computers, ['JDOE-LAPTOP']);
    assert.deepEqual(w.users, ['jdoe_fake']);
    assert.equal(w.passwords, 2);
    assert.deepEqual(w.parts, [`${EMB} > xl/connections.xml`, `${EMB} > xl/embeddings/Microsoft_Excel_Worksheet1.xlsx > xl/connections.xml`]);
    assert.ok(!JSON.stringify(w).includes(PASSWORD), 'never the password itself');
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined);
  });

  test('the note in the app, and what the save removed', async () => {
    const input = docx(xlsx(dbConn(1, SQL(true))));
    const doc = await openFile('report.docx', input);
    const note = doc.hidden.find((n) => n.type === 'connection-logins');
    assert.ok(note);
    assert.match(note.text, /^A data connection in a document embedded in this one keeps the name of the computer it was set up on, JDOE-LAPTOP, the user name it signs in with, jdoe_fake and a saved password\./);
    assert.ok(!note.text.includes(PASSWORD));
    const after = await openFile('report.docx', writeOfficeMetadata(input, {}, { removeAll: true }));
    assert.ok(hiddenGone(doc.hidden, after.hidden).includes('sign-in details in data connections'));
  });
});

describe('sign-in details the first pass missed', () => {
  test('a doubled quote inside Extended Properties: the pairs go and the quote stays doubled', () => {
    for (const [conn, kept] of [
      ['Provider=MSDASQL.1;Persist Security Info=True;Extended Properties="DSN=Sales;UID=jdoe_fake;PWD=fa""ke;WSID=JDOE-PC;DATABASE=Sa""les"',
        'Provider=MSDASQL.1;Persist Security Info=True;Extended Properties="DSN=Sales;DATABASE=Sa""les"'],
      ["Provider=MSDASQL.1;Extended Properties='DSN=Sales;UID=jdoe_fake;PWD=fa''ke'", "Provider=MSDASQL.1;Extended Properties='DSN=Sales'"],
    ]) {
      const input = xlsx(dbConn(1, conn));
      const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
      assert.deepEqual(w?.users, ['jdoe_fake'], conn);
      assert.equal(w?.passwords, 1, conn);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'xl/connections.xml'), connections(dbConn(1, kept)), conn);
      assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined, conn);
    }
  });

  test('a password that looks like a path is not shown as a linked file', async () => {
    for (const pwd of ['\\\\Fake-Pa55word', 'C:/Fake-Pa55word', '/home/Fake-Pa55word']) {
      const input = xlsx(dbConn(1, `Provider=SQLOLEDB.1;Password=${pwd};User ID=jdoe_fake;Data Source=sql01.example.com`));
      const ws = readOfficeMetadata(input).warnings;
      assert.ok(!JSON.stringify(ws).includes(PASSWORD), pwd);
      assert.equal(byType(ws)['local-file-links'], undefined, pwd);
      assert.equal(byType(ws)['connection-logins']?.passwords, 1, pwd);
      const doc = await openFile('sales.xlsx', input);
      assert.ok(!JSON.stringify(doc.hidden).includes(PASSWORD), pwd);
    }
  });
});
