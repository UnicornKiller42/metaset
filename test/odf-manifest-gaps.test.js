// Patch 50 took embedded objects only from the folders META-INF/manifest.xml
// lists with an OpenDocument media type. A manifest that lists an object's
// files but not its folder, writes the folder without its closing "/" or
// percent-escaped, or gives the media type in capitals, left that object out:
// its people were no longer named and Remove everything kept them, though
// patches 48 and 49 cleaned it. A folder the manifest lists with another media
// type is still not an object; one it doesn't list as a folder at all is
// judged by its name, as without a manifest.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const meta = (who) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS}><office:meta><meta:initial-creator>${who} First</meta:initial-creator></office:meta></office:document-meta>`;
const entry = (path, type) => ` <manifest:file-entry manifest:full-path="${path}" manifest:media-type="${type}"/>\n`;
const manifest = (entries) => '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + entry('/', MIME) + entry('content.xml', 'text/xml') + entries + '</manifest:manifest>';
const odt = (entries) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  { name: 'Object 1/meta.xml', data: meta('Chart') },
  { name: 'Extras/Notes/meta.xml', data: meta('Odd') },
  { name: 'META-INF/manifest.xml', data: manifest(entries) },
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const objects = (bytes) => readOdfMetadata(bytes).warnings.find((x) => x.type === 'odf-objects');
const NOTES = entry('Extras/Notes/', 'application/x-notes') + entry('Extras/Notes/meta.xml', 'text/xml');
const CHART = 'application/vnd.oasis.opendocument.chart';

const cases = {
  'files listed, folder not': entry('Object 1/meta.xml', 'text/xml'),
  'folder without its closing slash': entry('Object 1', CHART),
  'percent-escaped folder': entry('Object%201/', CHART),
  'media type in capitals': entry('Object 1/', 'Application/VND.OASIS.OpenDocument.Chart'),
};
for (const [label, entries] of Object.entries(cases)) {
  test(`object still named and cleaned: ${label}`, () => {
    const bytes = odt(NOTES + entries);
    assert.deepEqual(objects(bytes).parts, ['Object 1/']);
    const out = writeOdfMetadata(bytes, {}, { removeAll: true });
    assert.ok(!textOf(out, 'Object 1/meta.xml').includes('Chart First'));
    assert.equal(textOf(out, 'Extras/Notes/meta.xml'), meta('Odd'));
  });
}

test('a folder listed with another media type is still not an object', () => {
  const bytes = odt(NOTES + entry('Object 1/', 'application/x-other'));
  assert.equal(objects(bytes), undefined);
});
