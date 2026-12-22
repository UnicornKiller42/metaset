// An object embedded in an OpenDocument file (a spreadsheet or text
// document under `Object 1/`) keeps its own settings.xml, and with it the
// printer it was set up for (PrinterName and PrinterSetup), as the file's
// own settings.xml does. metaset only looked at the top settings.xml, so the
// printer of an embedded object was neither reported nor left out. Now it is
// reported with the file's own and every save leaves it out.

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
const MANIFEST = '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + ` <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>\n`
  + ' <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>\n'
  + ' <manifest:file-entry manifest:full-path="Object 1/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>\n'
  + ' <manifest:file-entry manifest:full-path="Object 1/content.xml" manifest:media-type="text/xml"/>\n'
  + ' <manifest:file-entry manifest:full-path="Object 1/settings.xml" manifest:media-type="text/xml"/>\n</manifest:manifest>';
const odt = ({ top = true } = {}) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: CONTENT },
  ...(top ? [{ name: 'settings.xml', data: settings('FINANCE-PRN-07') }] : []),
  { name: 'Object 1/content.xml', data: CONTENT },
  { name: 'Object 1/settings.xml', data: settings('\\\\print-02\\JSmith Office') },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const printer = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'printer');

test("an embedded object's printer is reported with the file's own", () => {
  const w = printer(odt());
  assert.deepEqual(w.parts, ['settings.xml', 'Object 1/settings.xml']);
  assert.deepEqual(w.printers, ['FINANCE-PRN-07', '\\\\print-02\\JSmith Office']);
});

test('it is reported when only the object names a printer', () => {
  const w = printer(odt({ top: false }));
  assert.deepEqual(w.parts, ['Object 1/settings.xml']);
  assert.deepEqual(w.printers, ['\\\\print-02\\JSmith Office']);
});

test('every save leaves it out, and the rest of its settings stay', () => {
  for (const options of [{}, { removeAll: true }]) {
    const out = writeOdfMetadata(odt(), {}, options);
    const s = textOf(out, 'Object 1/settings.xml');
    assert.ok(!s.includes('JSmith') && !s.includes('PrinterName') && !s.includes('PrinterSetup'), s);
    assert.match(s, /PrintReversed/);
    assert.ok(!textOf(out, 'settings.xml').includes('FINANCE-PRN-07'));
    assert.equal(printer(out), undefined);
  }
});
