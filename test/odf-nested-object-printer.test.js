// An object embedded in an embedded object (a chart in a spreadsheet inside
// a text document) is stored under its parent's folder, as
// `Object 1/Object 1/`, with its own settings.xml and printer. Only the
// folders one level down were looked at, so that printer was neither
// reported nor left out, though the README says every save leaves out the
// printer of an embedded object.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const settings = (printer) => '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
  + 'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings>'
  + '<config:config-item-set config:name="ooo:configuration-settings">'
  + `<config:config-item config:name="PrinterName" config:type="string">${printer}</config:config-item>`
  + '<config:config-item config:name="PrinterSetup" config:type="base64Binary">SlNNSVRILVBSTg==</config:config-item>'
  + '<config:config-item config:name="PrintReversed" config:type="boolean">false</config:config-item>'
  + '</config:config-item-set></office:settings></office:document-settings>';
const CONTENT = '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:body><office:text/></office:body></office:document-content>';
const entry = (path, type) => ` <manifest:file-entry manifest:full-path="${path}" manifest:media-type="${type}"/>\n`;
const MANIFEST = '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + entry('/', MIME) + entry('content.xml', 'text/xml')
  + entry('Object 1/', 'application/vnd.oasis.opendocument.spreadsheet') + entry('Object 1/content.xml', 'text/xml') + entry('Object 1/settings.xml', 'text/xml')
  + entry('Object 1/Object 1/', 'application/vnd.oasis.opendocument.text') + entry('Object 1/Object 1/content.xml', 'text/xml') + entry('Object 1/Object 1/settings.xml', 'text/xml')
  + '</manifest:manifest>';
const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: CONTENT },
  { name: 'Object 1/content.xml', data: CONTENT },
  { name: 'Object 1/settings.xml', data: settings('PRN-ONE') },
  { name: 'Object 1/Object 1/content.xml', data: CONTENT },
  { name: 'Object 1/Object 1/settings.xml', data: settings('\\\\print-02\\JSmith Office') },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const printer = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'printer');

test("the printer of an object inside an object is reported", () => {
  const w = printer(odt());
  assert.deepEqual(w.parts, ['Object 1/settings.xml', 'Object 1/Object 1/settings.xml']);
  assert.deepEqual(w.printers, ['PRN-ONE', '\\\\print-02\\JSmith Office']);
});

test('every save leaves it out', () => {
  for (const options of [{}, { removeAll: true }]) {
    const out = writeOdfMetadata(odt(), {}, options);
    const s = textOf(out, 'Object 1/Object 1/settings.xml');
    assert.ok(!s.includes('JSmith') && !s.includes('PrinterSetup'), s);
    assert.match(s, /PrintReversed/);
    assert.equal(printer(out), undefined);
  }
});
