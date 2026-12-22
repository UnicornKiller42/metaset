// Patch 49 kept known folders (Basic, Dialogs, Pictures and the like) out of
// the embedded-object cleaning, but any other folder holding a meta.xml,
// content.xml or styles.xml still counted as an object. A producer that keeps
// its own data in such a folder, here Extras/Notes/meta.xml, had it named as
// an object and rewritten by Remove everything. The manifest lists each
// object's folder with an OpenDocument media type, so only those folders
// count, at any depth; without a manifest the folder names still decide.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const meta = (who) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS}><office:meta><meta:initial-creator>${who} First</meta:initial-creator></office:meta></office:document-meta>`;
const entry = (path, type) => ` <manifest:file-entry manifest:full-path="${path}" manifest:media-type="${type}"/>\n`;
const MANIFEST = '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + entry('/', MIME) + entry('content.xml', 'text/xml')
  + entry('Extras/Notes/', 'application/x-notes') + entry('Extras/Notes/meta.xml', 'text/xml')
  + entry('Object 1/', 'application/vnd.oasis.opendocument.spreadsheet')
  + entry('Object 1/Object 1/', 'application/vnd.oasis.opendocument.chart') + entry('Object 1/Object 1/meta.xml', 'text/xml')
  + '</manifest:manifest>';
const OTHER = { 'Extras/Notes/meta.xml': meta('Odd') };
const odt = (manifest = MANIFEST) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  ...Object.entries(OTHER).map(([name, data]) => ({ name, data })),
  { name: 'Object 1/Object 1/meta.xml', data: meta('Nested') },
  ...(manifest ? [{ name: 'META-INF/manifest.xml', data: manifest }] : []),
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const objects = (bytes) => readOdfMetadata(bytes).warnings.find((x) => x.type === 'odf-objects');

test('only folders the manifest lists as OpenDocument objects are named', () => {
  const w = objects(odt());
  assert.deepEqual(w.parts, ['Object 1/Object 1/']);
  assert.deepEqual(w.names, ['Nested First']);
});

test('Remove everything keeps the other folder and cleans the nested object', () => {
  const out = writeOdfMetadata(odt(), {}, { removeAll: true });
  for (const [name, data] of Object.entries(OTHER)) assert.equal(textOf(out, name), data, name);
  assert.ok(!textOf(out, 'Object 1/Object 1/meta.xml').includes('Nested'));
});

test('without a manifest the folder names decide, as before', () => {
  assert.deepEqual(objects(odt(null)).parts, ['Extras/Notes/', 'Object 1/Object 1/']);
});
