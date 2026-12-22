// LibreOffice writes PrinterName and PrinterSetup into settings.xml even
// when no printer was ever set up, as empty items, which is common in
// presentations and drawings. Such a file got the note that the print setup
// names the printer it was set up for, and after a save the copy was said to
// no longer have it, though it named none. An empty item now counts as no
// printer, as an empty PrintFaxName already did: no note, and it stays.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.presentation';
const item = (name, type, v) => (v == null ? `<config:config-item config:name="${name}" config:type="${type}"/>`
  : `<config:config-item config:name="${name}" config:type="${type}">${v}</config:config-item>`);
const settings = (items) => '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
  + 'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings>'
  + `<config:config-item-set config:name="ooo:configuration-settings">${items}${item('PrinterIndependentLayout', 'string', 'low-resolution')}`
  + '</config:config-item-set></office:settings></office:document-settings>';
const MANIFEST = '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + ` <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>\n`
  + ' <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>\n</manifest:manifest>';
const odp = (s) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>' },
  { name: 'settings.xml', data: s },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);
const settingsOf = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'settings.xml').read());
const printer = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'printer');

test('empty printer items get no note and stay as they are', () => {
  for (const items of [
    item('PrinterName', 'string') + item('PrinterSetup', 'base64Binary'),
    item('PrinterName', 'string', '') + item('PrinterSetup', 'base64Binary', ' '),
  ]) {
    const input = odp(settings(items));
    assert.equal(printer(input), undefined);
    assert.ok(settingsOf(writeOdfMetadata(input, {})).includes(items));
  }
});

test('a printer setup with data but no printer name is still reported and left out', () => {
  const input = odp(settings(item('PrinterName', 'string') + item('PrinterSetup', 'base64Binary', 'UExPVFRFUg==')));
  const w = printer(input);
  assert.deepEqual(w?.printers, []);
  const s = settingsOf(writeOdfMetadata(input, {}));
  assert.ok(!s.includes('UExPVFRFUg==') && !s.includes('PrinterSetup'), s);
  assert.equal(printer(writeOdfMetadata(input, {})), undefined);
});

test('a named printer is reported and left out as before', () => {
  const input = odp(settings(item('PrinterName', 'string', 'PRN-07') + item('PrinterSetup', 'base64Binary')));
  assert.deepEqual(printer(input).printers, ['PRN-07']);
  const s = settingsOf(writeOdfMetadata(input, {}));
  assert.ok(!s.includes('PRN-07') && !s.includes('PrinterName'), s);
  assert.match(s, /PrinterIndependentLayout/);
});

test('the note reads right with and without a printer name', async () => {
  const { openFile } = await import('../src/ui-formats.js');
  const unnamed = await openFile('talk.odp', odp(settings(item('PrinterName', 'string') + item('PrinterSetup', 'base64Binary', 'UExPVFRFUg=='))));
  const note = unnamed.hidden.find((n) => n.type === 'printer');
  assert.ok(note, 'a note');
  assert.equal(note.text, 'The print setup keeps the printer driver’s data from when it was last set up, which can name the printer, a company, an office or a computer, sometimes with a user name. metaset leaves it out of the new copy; paper size and the rest of the print setup stay.');
  assert.doesNotMatch(note.text, /for which|safe/i);
  const named = await openFile('talk.odp', odp(settings(item('PrinterName', 'string', 'PRN-07') + item('PrinterSetup', 'base64Binary'))));
  assert.match(named.hidden.find((n) => n.type === 'printer').text, /^The print setup names the printer it was last set up for, PRN-07, which can name a company/);
});
