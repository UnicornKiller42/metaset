// A Word mail merge from SQL Server or an ODBC source keeps the same
// connection string as an Excel data connection, twice: in <w:connectString>
// and in the ODSO copy <w:udl> in word/settings.xml. With "Save password"
// ticked it holds the computer it was set up on (Workstation ID=, WSID=),
// the user name (User ID=, UID=) and the password (Password=, PWD=) as plain
// text. metaset reports them as for an Excel connection, never the password,
// and "Remove everything" takes those pairs out; every other byte stays.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const PASSWORD = 'Fake-Pa55word';
const ODC = 'C:\\Users\\jdoe\\Documents\\My Data Sources\\sql01 Sales Customers.odc';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');

const CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>';
const PKG_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOC_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`;
const SOURCE_RELS = `${XML}<Relationships xmlns="${PR}">`
  + `<Relationship Id="rId1" Type="${R}/mailMergeSource" Target="file:///${esc(ODC.replace(/ /g, '%20'))}" TargetMode="External"/>`
  + `<Relationship Id="rId2" Type="${R}/mailMergeSource" Target="file:///${esc(ODC.replace(/ /g, '%20'))}" TargetMode="External"/></Relationships>`;

// What Word for Windows writes for a letter merged from a SQL Server table
// through an .odc file, with a SQL login and "Save password" ticked.
const SQL = (login) => `Provider=SQLOLEDB.1;${login ? `Password=${PASSWORD};` : ''}Persist Security Info=True;${login ? 'User ID=jdoe_fake;' : ''}Initial Catalog=Sales;Data Source=sql01.example.com;Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;${login ? 'Workstation ID=JDOE-LAPTOP;' : ''}Use Encryption for Data=False;Tag with column collation when possible=False`;
const sqlMerge = (conn, query = 'SELECT * FROM "Customers"') => '<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="native"/>'
  + `<w:connectString w:val="${esc(conn)}"/><w:query w:val="${esc(query)}"/><w:dataSource r:id="rId1"/><w:viewMergedData/>`
  + `<w:odso><w:udl w:val="${esc(conn)}"/><w:table w:val="Customers"/><w:src r:id="rId2"/><w:colDelim w:val="9"/><w:type w:val="database"/><w:fHdr/></w:odso></w:mailMerge>`;
const settings = (merge) => `${XML}<w:settings ${W}><w:zoom w:percent="100"/>${merge}<w:defaultTabStop w:val="708"/></w:settings>`;
const docx = (merge) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Dear friend</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', DOC_RELS],
  ['word/settings.xml', settings(merge)],
  ['word/_rels/settings.xml.rels', SOURCE_RELS],
]);

describe('sign-in details in a Word mail merge', () => {
  test('readOfficeMetadata names the computer and the user, and says a password is saved', () => {
    const w = byType(readOfficeMetadata(docx(sqlMerge(SQL(true)))).warnings)['connection-logins'];
    assert.ok(w, 'reported');
    assert.equal(w.count, 1, 'the connection string and its ODSO copy are one data source');
    assert.deepEqual(w.computers, ['JDOE-LAPTOP']);
    assert.deepEqual(w.users, ['jdoe_fake']);
    assert.equal(w.passwords, 1);
    assert.deepEqual(w.parts, ['word/settings.xml']);
    assert.ok(!JSON.stringify(w).includes(PASSWORD), 'never the password itself');
  });

  test('remove everything takes the pairs out, shortens the paths and keeps every other byte', () => {
    const input = docx(sqlMerge(SQL(true)));
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'word/settings.xml'), settings(sqlMerge(SQL(false))));
    assert.match(text(out, 'word/_rels/settings.xml.rels'), /Target="sql01%20Sales%20Customers\.odc" TargetMode="External"/);
    for (const v of [PASSWORD, 'JDOE-LAPTOP', 'jdoe_fake', 'My Data Sources']) assert.ok(!allText(out).includes(v), v);
    const after = byType(readOfficeMetadata(out).warnings);
    assert.equal(after['connection-logins'], undefined);
    assert.equal(after['local-file-links'], undefined);
    const plain = writeOfficeMetadata(input, { core: { title: 'Letter' } }, {});
    assert.equal(text(plain, 'word/settings.xml'), text(input, 'word/settings.xml'), 'a plain save keeps them');
  });

  test('an ODBC source with a local path; the query is not a connection string', () => {
    const conn = 'DSN=Sales;UID=jdoe_fake;PWD=fake;WSID=JDOE-PC;DBQ=C:\\Users\\jdoe\\Documents\\Sales.accdb;DriverId=25';
    const query = 'SELECT * FROM Customers WHERE Password=1';
    const input = docx(sqlMerge(conn, query));
    const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
    assert.deepEqual({ computers: w?.computers, users: w?.users, passwords: w?.passwords }, { computers: ['JDOE-PC'], users: ['jdoe_fake'], passwords: 1 });
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'word/settings.xml'), settings(sqlMerge('DSN=Sales;DBQ=Sales.accdb;DriverId=25', query)));
  });

  test('an Excel list names no one: Access\'s own user Admin', () => {
    const conn = 'Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=C:\\Users\\jdoe\\Documents\\List.xlsx;Mode=Read;Extended Properties="HDR=YES;IMEX=1;";Jet OLEDB:Database Password=""';
    assert.equal(byType(readOfficeMetadata(docx(sqlMerge(conn))).warnings)['connection-logins'], undefined);
  });

  test('the note in the app, and what the save removed', async () => {
    const input = docx(sqlMerge(SQL(true)));
    const doc = await openFile('letter.docx', input);
    const note = doc.hidden.find((n) => n.type === 'connection-logins');
    assert.ok(note);
    assert.match(note.text, /^The mail merge data source of this document keeps the name of the computer it was set up on, JDOE-LAPTOP, the user name it signs in with, jdoe_fake and a saved password\./);
    assert.ok(!note.text.includes(PASSWORD));
    const after = await openFile('letter.docx', writeOfficeMetadata(input, {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['folder paths of linked files', 'sign-in details in data connections']);
  });
});

describe('sign-in details in a Word mail merge the first pass missed', () => {
  test('a password that looks like a path is not shown, a doubled quote in Extended Properties stays doubled', async () => {
    const conn = 'Provider=MSDASQL.1;Password=C:/Fake-Pa55word;Extended Properties="DSN=Sales;UID=jdoe_fake;PWD=fa""ke;DATABASE=Sales"';
    const input = docx(sqlMerge(conn));
    const ws = readOfficeMetadata(input).warnings;
    assert.ok(!JSON.stringify(ws).includes(PASSWORD));
    assert.deepEqual(byType(ws)['local-file-links'].parts, ['word/_rels/settings.xml.rels'], 'only the .odc file');
    assert.equal(byType(ws)['connection-logins']?.passwords, 2);
    const doc = await openFile('letter.docx', input);
    assert.ok(!JSON.stringify(doc.hidden).includes(PASSWORD));
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'word/settings.xml'), settings(sqlMerge('Provider=MSDASQL.1;Extended Properties="DSN=Sales;DATABASE=Sales"')));
    assert.ok(!allText(out).includes('jdoe_fake'));
  });
});
