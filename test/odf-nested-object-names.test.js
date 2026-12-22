// An object inside an embedded object (a chart in a spreadsheet inside a
// text document) sits under its parent's folder, as `Object 1/Object 1/`,
// with its own meta.xml, comments and tracked changes. Only folders one
// level down were looked at, so the note on embedded objects never named
// the people in it, and Remove everything kept its author, who saved it
// last and the names on its comments and tracked changes, though Office
// files are cleaned two levels deep. Every depth now counts, except META-INF.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';
const meta = (who) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta><meta:initial-creator>${who} First</meta:initial-creator><dc:creator>${who} Last</dc:creator><meta:document-statistic meta:object-count="0"/></office:meta></office:document-meta>`;
const content = (who) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:text>`
  + `<text:tracked-changes><text:changed-region text:id="ct1"><text:insertion><office:change-info><dc:creator>${who} Tracker</dc:creator><dc:date>2024-05-04T11:00:00</dc:date></office:change-info></text:insertion></text:changed-region></text:tracked-changes>`
  + `<text:p>x<office:annotation><dc:creator>${who} Commenter</dc:creator><dc:date>2024-05-05T12:00:00</dc:date><meta:creator-initials>NC</meta:creator-initials><text:p>note</text:p></office:annotation></text:p>`
  + '</office:text></office:body></office:document-content>';
const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  { name: 'Object 1/meta.xml', data: meta('Outer') },
  { name: 'Object 1/content.xml', data: content('Outer') },
  { name: 'Object 1/Object 1/meta.xml', data: meta('Nested') },
  { name: 'Object 1/Object 1/content.xml', data: content('Nested') },
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

test('the note names the people in an object inside an object', () => {
  const w = readOdfMetadata(odt()).warnings.find((x) => x.type === 'odf-objects');
  assert.deepEqual(w.parts, ['Object 1/', 'Object 1/Object 1/']);
  assert.equal(w.count, 2);
  for (const n of ['First', 'Last', 'Tracker', 'Commenter']) assert.ok(w.names.includes(`Nested ${n}`), n);
});

test('Remove everything cleans it as it cleans the object around it', () => {
  const out = writeOdfMetadata(odt(), {}, { removeAll: true });
  const m = textOf(out, 'Object 1/Object 1/meta.xml');
  assert.ok(!m.includes('Nested') && m.includes('document-statistic'), m);
  const c = textOf(out, 'Object 1/Object 1/content.xml');
  assert.ok(!c.includes('Nested') && !c.includes('creator-initials'), c);
  assert.ok(c.includes('<dc:creator>Author</dc:creator>'), c);
  assert.equal(readOdfMetadata(out).warnings.find((x) => x.type === 'odf-objects'), undefined);
});

test('other saves keep it as it is', () => {
  const out = writeOdfMetadata(odt(), { title: 'New' });
  assert.equal(textOf(out, 'Object 1/Object 1/meta.xml'), meta('Nested'));
  assert.equal(textOf(out, 'Object 1/Object 1/content.xml'), content('Nested'));
});
