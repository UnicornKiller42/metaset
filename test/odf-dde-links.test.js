// A DDE link in an OpenDocument file names the document it reads from as
// text, not as an xlink:href: office:dde-topic on a Writer DDE field's
// declaration (text:dde-connection-decl), a section linked by DDE
// (text:section-source-dde) and a Calc DDE link (office:dde-source). The
// same link in an Excel workbook (ddeLink ddeTopic) was reported and
// shortened, but in an .odt or .ods the full path, user name included,
// stayed in the copy without a note. Now it gets the "local-file-links"
// note and "Remove everything" shortens it to the file name; a topic that
// is not a path (System, a file name alone) stays.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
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

const ODT_BODY = '<office:text><text:dde-connection-decls>'
  + '<text:dde-connection-decl office:name="Prices" office:dde-application="soffice" office:dde-topic="C:/Users/jdoe/Documents/Prices 2026.ods" office:dde-item="Sheet1.A1:B4" office:automatic-update="true"/>'
  + '<text:dde-connection-decl office:name="Sys" office:dde-application="soffice" office:dde-topic="System" office:dde-item="Topics"/>'
  + '</text:dde-connection-decls>'
  + '<text:p><text:dde-connection text:connection-name="Prices">12</text:dde-connection></text:p>'
  + '<text:section text:name="S1"><text:section-source-dde office:dde-application="soffice" office:dde-topic="file:///C:/Users/quinn.marlowe/Reports/Intro.odt" office:dde-item="Intro"/></text:section>'
  + '</office:text>';
const ODS_BODY = '<office:spreadsheet><table:table table:name="Sheet1"/><table:dde-links>'
  + '<table:dde-link><office:dde-source office:dde-application="soffice" office:dde-topic="/Users/qmarlowe/Budget/Q4.ods" office:dde-item="Sheet1.A1" office:conversion-mode="into-default-style-data-style"/><table:table/></table:dde-link>'
  + '<table:dde-link><office:dde-source office:dde-application="soffice" office:dde-topic="Rates.ods" office:dde-item="A1"/><table:table/></table:dde-link>'
  + '</table:dde-links></office:spreadsheet>';

test('odt: the documents DDE fields and sections read from are reported', () => {
  const w = note(pkg(ODT, content(ODT_BODY)));
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 2);
  assert.equal(w.pictures, 0);
  assert.deepEqual(w.targets, ['C:/Users/jdoe/Documents/Prices 2026.ods', 'C:/Users/quinn.marlowe/Reports/Intro.odt']);
});

test('odt: Remove everything shortens a DDE topic to the file name; System stays', () => {
  const out = writeOdfMetadata(pkg(ODT, content(ODT_BODY)), {}, { removeAll: true });
  const c = part(out, 'content.xml');
  assert.ok(!c.includes('Users'), c);
  assert.match(c, /office:dde-topic="Prices 2026\.ods" office:dde-item="Sheet1\.A1:B4"/);
  assert.match(c, /office:dde-topic="Intro\.odt"/);
  assert.match(c, /office:dde-topic="System"/);
  assert.equal(note(out), undefined);
});

test('ods: a Calc DDE link is reported and shortened; a file name alone stays', () => {
  const input = pkg(ODS, content(ODS_BODY));
  const w = note(input);
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 1);
  assert.deepEqual(w.targets, ['/Users/qmarlowe/Budget/Q4.ods']);
  const c = part(writeOdfMetadata(input, {}, { removeAll: true }), 'content.xml');
  assert.match(c, /office:dde-topic="Q4\.ods"/);
  assert.match(c, /office:dde-topic="Rates\.ods"/);
  assert.ok(!c.includes('qmarlowe'), c);
});

test('an ordinary save keeps DDE topics byte for byte', () => {
  const input = pkg(ODS, content(ODS_BODY));
  const out = writeOdfMetadata(input, { title: 'Q4' });
  assert.equal(part(out, 'content.xml'), part(input, 'content.xml'));
});
