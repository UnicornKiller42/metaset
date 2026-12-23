// One connection string can name the same user many times (a copy in
// extLst, User ID= and UID= side by side), and each user counts once, in the
// order found. Those were sorted out by searching the list again for each
// login, so a long string with tens of thousands of different users took
// seconds; now a lookup per kind and value does it. The result is the same:
// the same logins, once each, in the same order, case kept apart.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata } from '../src/office.js';
import { writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`;
const N = 30000;

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
const types = (part, type) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}"/></Types>`;
const pkgRels = (part) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${part}"/></Relationships>`;
const xlsx = (conn) => zip([
  ['[Content_Types].xml', types('xl/workbook.xml', 'spreadsheetml.sheet.main+xml')], ['_rels/.rels', pkgRels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`],
  ['xl/connections.xml', `${XML}<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" name="Orders" type="5"><dbPr connection="${esc(conn)}" command="Orders"/></connection></connections>`],
]);
const docx = (conn) => zip([
  ['[Content_Types].xml', types('word/document.xml', 'wordprocessingml.document.main+xml')], ['_rels/.rels', pkgRels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body/></w:document>`],
  ['word/settings.xml', `${XML}<w:settings ${W}><w:mailMerge><w:connectString w:val="${esc(conn)}"/><w:query w:val="SELECT * FROM Orders"/></w:mailMerge></w:settings>`],
]);

// Each user twice (User ID= and UID=), every other one also in capitals,
// which is another name; the data source sits in the user's folder.
const users = Array.from({ length: N }, (_, i) => (i % 2 ? `JDOE${i}` : `jdoe${i}`));
const conn = `Data Source=C:\\Users\\jdoe\\Orders.accdb;${users.map((u, i) => `User ID=${u};UID=${u};WSID=PC${i % 7}`).join(';')}`;

describe('a connection string with many logins', () => {
  for (const [name, make] of [['a data connection', xlsx], ['a mail merge', docx]]) {
    test(`${name}: each user and computer once, in order, quickly`, () => {
      const input = make(conn);
      const start = performance.now();
      const w = readOfficeMetadata(input).warnings.find((x) => x.type === 'connection-logins');
      const ms = performance.now() - start;
      assert.ok(w, 'reported');
      assert.equal(w.count, 1);
      assert.deepEqual(w.users, users);
      assert.deepEqual(w.computers, Array.from({ length: 7 }, (_, i) => `PC${i}`));
      const found = w.logins[0].found;
      assert.equal(found.length, N + 7);
      assert.deepEqual(found.slice(0, 3), [{ kind: 'user', value: 'jdoe0' }, { kind: 'computer', value: 'PC0' }, { kind: 'user', value: 'JDOE1' }]);
      assert.ok(ms < 3000, `took ${Math.round(ms)} ms`);
    });
  }
});
