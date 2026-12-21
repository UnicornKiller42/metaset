// LibreOffice Writer keeps the fax printer chosen under Tools > Options >
// Writer > Print in settings.xml as PrintFaxName, next to PrinterName. It
// names a printer queue just as PrinterName does, often a network one, but
// metaset only looked at PrinterName and PrinterSetup: a fax printer name was
// neither reported nor left out. Now it is, when it has a value; the empty
// item every Writer file has stays as it is and is not reported.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const item = (name, type, v) => (v == null ? `<config:config-item config:name="${name}" config:type="${type}"/>`
  : `<config:config-item config:name="${name}" config:type="${type}">${v}</config:config-item>`);
const settings = (fax, printer = '') => '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
  + 'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings>'
  + `<config:config-item-set config:name="ooo:configuration-settings">${printer}${fax}${item('PrintReversed', 'boolean', 'false')}`
  + '</config:config-item-set></office:settings></office:document-settings>';
const MANIFEST = '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + ` <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>\n`
  + ' <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>\n'
  + ' <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>\n</manifest:manifest>';
const CONTENT = '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:body><office:text/></office:body></office:document-content>';
const odt = (s) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: CONTENT },
  { name: 'settings.xml', data: s },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);
const settingsOf = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'settings.xml').read());
const printer = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'printer');

test('a fax printer name in settings.xml is reported and left out of the new copy', () => {
  const input = odt(settings(item('PrintFaxName', 'string', '\\\\print-07\\Fax jdoe &amp; team')));
  assert.deepEqual(printer(input)?.printers, ['\\\\print-07\\Fax jdoe & team']);
  const out = writeOdfMetadata(input, {});
  const s = settingsOf(out);
  assert.ok(!s.includes('jdoe') && !s.includes('PrintFaxName'), s);
  assert.match(s, /PrintReversed/);
  assert.equal(printer(out), undefined);
});

test('with a printer too, both are named; an empty fax item is not reported and stays', () => {
  const both = odt(settings(item('PrintFaxName', 'string', 'FAX-02'), item('PrinterName', 'string', 'FINANCE-PRN-07')));
  assert.deepEqual(printer(both).printers, ['FINANCE-PRN-07', 'FAX-02']);
  for (const empty of [item('PrintFaxName', 'string'), item('PrintFaxName', 'string', '  ')]) {
    const input = odt(settings(empty));
    assert.equal(printer(input), undefined);
    assert.ok(settingsOf(writeOdfMetadata(input, {})).includes(empty));
  }
});
