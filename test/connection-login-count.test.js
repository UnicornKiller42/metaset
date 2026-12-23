// One data connection can keep its sign-in in more than one place: the
// address of its .odc file (odcFile), the connection string of its dbPr, the
// localConnection of its olapPr and the x15:connection Excel 2013 writes into
// its extLst. The note counts connections, not the places: such a connection
// is one, and its user names are listed once.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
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
const connections = (inner) => `${XML}<connections xmlns="${S}" xmlns:x15="${X15}">${inner}</connections>`;
const xlsx = (inner) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['xl/workbook.xml', WORKBOOK], ['xl/_rels/workbook.xml.rels', WB_RELS],
  ['xl/worksheets/sheet1.xml', SHEET],
  ['xl/connections.xml', connections(inner)],
]);

const STRING = (user) => `Provider=SQLOLEDB.1;Password=${PASSWORD};User ID=${user};Initial Catalog=Sales;Data Source=sql01.example.com`;
// The address of the .odc file and the connection string.
const odcAndDb = (id, user = 'jdoe_fake') => `<connection id="${id}" name="Sales ${id}" type="5" refreshedVersion="8" odcFile="${esc(`https://u_fake:${PASSWORD}@share.example.org/x.odc`)}">`
  + `<dbPr connection="${esc(STRING(user))}" command="Orders" commandType="2"/></connection>`;
// The connection string and an OLAP cube's local connection.
const dbAndOlap = (id) => `<connection id="${id}" name="Cube ${id}" type="5" refreshedVersion="8"><dbPr connection="${esc(STRING('jdoe_fake'))}" command="Sales" commandType="1"/>`
  + `<olapPr localConnection="${esc(`Provider=MSOLAP.8;User ID=olap_fake;Password=${PASSWORD};Data Source=C:\\cubes\\sales.cub`)}" local="1" rowDrillCount="1000"/></connection>`;
// The connection string and its copy in the extLst, as Excel 2013 and later write it.
const dbAndX15 = (id) => `<connection id="${id}" name="Model ${id}" type="5" refreshedVersion="8"><dbPr connection="${esc(STRING('jdoe_fake'))}" command="Orders" commandType="2"/>`
  + '<extLst><ext uri="{DE250136-89BD-433C-8126-D09CA5730AF9}"><x15:connection id="" model="1">'
  + `<x15:oledbPr connection="${esc(STRING('jdoe_fake'))}"><x15:dbTables><x15:dbTable name="Orders"/></x15:dbTables></x15:oledbPr>`
  + '</x15:connection></ext></extLst></connection>';
const plainConn = (id) => `<connection id="${id}" name="Plain ${id}" type="5" refreshedVersion="8"><dbPr connection="Provider=SQLOLEDB.1;Integrated Security=SSPI;Data Source=sql01.example.com" command="Orders" commandType="2"/></connection>`;

describe('sign-in details in more than one place of one data connection', () => {
  for (const [name, conn, users] of [
    ['odcFile and dbPr', odcAndDb(1), ['u_fake', 'jdoe_fake']],
    ['dbPr and olapPr', dbAndOlap(1), ['jdoe_fake', 'olap_fake']],
    ['dbPr and the x15:connection of its extLst', dbAndX15(1), ['jdoe_fake']],
  ]) {
    test(`${name} make one connection`, async () => {
      const input = xlsx(plainConn(7) + conn);
      const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
      assert.ok(w, 'reported');
      assert.equal(w.count, 1);
      assert.deepEqual(w.users, users);
      assert.match(w.message, /^A data connection keeps /);
      assert.ok(!JSON.stringify(w).includes(PASSWORD), 'never the password itself');
      const note = (await openFile('sales.xlsx', input)).hidden.find((n) => n.type === 'connection-logins');
      assert.match(note.text, /^A data connection in this workbook keeps /);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.ok(!allText(out).includes(PASSWORD));
      assert.equal(byType(readOfficeMetadata(out).warnings)['connection-logins'], undefined);
      const plain = writeOfficeMetadata(input, { core: { title: 'Orders' } }, {});
      assert.equal(text(plain, 'xl/connections.xml'), text(input, 'xl/connections.xml'));
    });
  }

  test('each connection counts once, with the user names listed once', () => {
    const w = byType(readOfficeMetadata(xlsx(odcAndDb(1) + dbAndX15(2) + plainConn(3) + odcAndDb(4, 'jane_fake'))).warnings)['connection-logins'];
    assert.equal(w.count, 3);
    assert.deepEqual(w.users, ['u_fake', 'jdoe_fake', 'jane_fake']);
    assert.match(w.message, /^3 data connections keep the user name \(u_fake, jdoe_fake, jane_fake\), a saved password;/);
  });

  test('in an embedded workbook too', () => {
    const DOCX_CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
    const input = zip([
      ['[Content_Types].xml', DOCX_CT],
      ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
      ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>`],
      ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', xlsx(dbAndOlap(1))],
    ]);
    const w = byType(readOfficeMetadata(input).warnings)['connection-logins'];
    assert.deepEqual({ count: w.count, embedded: w.embedded, users: w.users }, { count: 1, embedded: 1, users: ['jdoe_fake', 'olap_fake'] });
  });
});
