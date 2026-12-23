// A form, a database field in Writer and a database range or pivot table
// in Calc can be bound to a database file on the author's computer: an
// .odb named in form:connection-resource xlink:href, or as the data source
// name itself in text:database-name or table:database-name. The full path,
// user name included, stayed in the copy without a note. Now it gets the
// "local-file-links" note and "Remove everything" shortens it to the file
// name; a registered data source name (Bibliography, Clients) stays.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0" '
  + 'xmlns:xlink="http://www.w3.org/1999/xlink"';
const content = (body) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body>${body}</office:body></office:document-content>`;
const pkg = (mime, c) => writeZip([
  { name: 'mimetype', data: mime, method: 0 },
  { name: 'content.xml', data: c },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/>\n</manifest:manifest>` },
]);
const ODT = 'application/vnd.oasis.opendocument.text';
const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

const ODT_BODY = '<office:text><office:forms><form:form form:name="Clients" form:command="clients" form:command-type="table">'
  + '<form:connection-resource xlink:href="file:///C:/Users/jdoe/Data/clients.odb"/>'
  + '</form:form></office:forms>'
  + '<text:p><text:database-display text:table-name="orders" text:table-type="table" text:column-name="total">'
  + '<form:connection-resource xlink:href="file:///D:/Work/jdoe/Shop/orders.odb"/>12</text:database-display>'
  + '<text:database-name text:database-name="C:\\Users\\jdoe\\Data\\staff.odb" text:table-name="staff"/>'
  + '<text:database-display text:database-name="Bibliography" text:table-name="biblio" text:column-name="Author">Smith</text:database-display></text:p>'
  + '</office:text>';
const ODS_BODY = '<office:spreadsheet><table:table table:name="Sheet1"/><table:database-ranges>'
  + '<table:database-range table:name="Import1" table:target-range-address="Sheet1.A1:Sheet1.D9">'
  + '<table:database-source-table table:database-name="file:///C:/Users/jdoe/Data/clients.odb" table:database-table-name="clients"/></table:database-range>'
  + '<table:database-range table:name="Import2" table:target-range-address="Sheet1.F1:Sheet1.G9">'
  + '<table:database-source-sql table:sql-statement="SELECT * FROM t"><form:connection-resource xlink:href="file:///D:/Work/jdoe/Shop/orders.odb"/></table:database-source-sql></table:database-range>'
  + '<table:database-range table:name="Import3" table:target-range-address="Sheet1.I1:Sheet1.J9">'
  + '<table:database-source-query table:database-name="Clients" table:query-name="q1"/></table:database-range>'
  + '</table:database-ranges></office:spreadsheet>';

test('odt: a form and database fields bound to a local .odb are reported', () => {
  const w = note(pkg(ODT, content(ODT_BODY)));
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 3);
  assert.equal(w.pictures, 0);
  assert.deepEqual(w.targets, ['C:/Users/jdoe/Data/clients.odb', 'C:\\Users\\jdoe\\Data\\staff.odb', 'D:/Work/jdoe/Shop/orders.odb']);
});

test('odt: Remove everything shortens them to the file name; a data source name stays', () => {
  const out = writeOdfMetadata(pkg(ODT, content(ODT_BODY)), {}, { removeAll: true });
  const c = part(out, 'content.xml');
  assert.ok(!c.includes('jdoe'), c);
  assert.match(c, /<form:connection-resource xlink:href="clients\.odb"\/>/);
  assert.match(c, /<form:connection-resource xlink:href="orders\.odb"\/>12/);
  assert.match(c, /text:database-name="staff\.odb" text:table-name="staff"/);
  assert.match(c, /text:database-name="Bibliography"/);
  assert.equal(note(out), undefined);
});

test('ods: database ranges reading a local .odb are reported and shortened; a data source name stays', () => {
  const input = pkg(ODS, content(ODS_BODY));
  const w = note(input);
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 2);
  assert.deepEqual(w.targets, ['C:/Users/jdoe/Data/clients.odb', 'D:/Work/jdoe/Shop/orders.odb']);
  const c = part(writeOdfMetadata(input, {}, { removeAll: true }), 'content.xml');
  assert.match(c, /table:database-name="clients\.odb" table:database-table-name="clients"/);
  assert.match(c, /<form:connection-resource xlink:href="orders\.odb"\/>/);
  assert.match(c, /table:database-name="Clients"/);
  assert.ok(!c.includes('jdoe'), c);
});

test('an ordinary save keeps database bindings byte for byte', () => {
  for (const input of [pkg(ODT, content(ODT_BODY)), pkg(ODS, content(ODS_BODY))]) {
    const out = writeOdfMetadata(input, { title: 'Q4' });
    assert.equal(part(out, 'content.xml'), part(input, 'content.xml'));
  }
});
