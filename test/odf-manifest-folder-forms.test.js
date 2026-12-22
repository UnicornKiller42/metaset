// Patch 51 let folders the manifest does not list be judged by their name, so
// a folder that is listed, but not as an object, has to be recognised in the
// form the manifest writes it. A folder listed with an empty media type (which
// OpenDocument uses for a folder that holds no document), percent-escaped or
// with backslashes was taken as unlisted, and a producer's own
// Extras/My Notes/meta.xml was named as an object and rewritten by Remove
// everything, though patch 50 kept it. A malformed % escape must not stop the
// file from opening.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const CHART = 'application/vnd.oasis.opendocument.chart';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const meta = (who) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS}><office:meta><meta:initial-creator>${who} First</meta:initial-creator></office:meta></office:document-meta>`;
const entry = (path, type) => ` <manifest:file-entry manifest:full-path="${path}" manifest:media-type="${type}"/>\n`;
const manifest = (entries) => '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n'
  + entry('/', MIME) + entry('content.xml', 'text/xml') + entries + '</manifest:manifest>';
const odt = (entries) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  { name: 'Object 1/meta.xml', data: meta('Chart') },
  { name: 'Extras/My Notes/meta.xml', data: meta('Odd') },
  { name: 'META-INF/manifest.xml', data: manifest(entries) },
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const objects = (bytes) => readOdfMetadata(bytes).warnings.find((x) => x.type === 'odf-objects');

const cases = {
  'an empty media type': entry('Extras/My Notes/', ''),
  'a percent-escaped folder': entry('Extras/My%20Notes/', 'application/x-notes'),
  'backslashes': entry('Extras\\My Notes\\', 'application/x-notes'),
  'a malformed % escape next to it': entry('Extras/My Notes/', 'application/x-notes') + entry('Bad%ZZ/', CHART) + entry('Bad%/', 'x/y'),
};
for (const [label, entries] of Object.entries(cases)) {
  test(`a folder listed as no object stays one: ${label}`, () => {
    const bytes = odt(entries + entry('Object 1/', CHART));
    assert.deepEqual(objects(bytes).parts, ['Object 1/']);
    const out = writeOdfMetadata(bytes, {}, { removeAll: true });
    assert.equal(textOf(out, 'Extras/My Notes/meta.xml'), meta('Odd'));
    assert.ok(!textOf(out, 'Object 1/meta.xml').includes('Chart First'));
  });
}

test('an object listed percent-escaped or with backslashes is still one', () => {
  for (const e of [entry('Object%201/', CHART), entry('Object 1\\', CHART)]) {
    const bytes = odt(entry('Extras/My Notes/', 'application/x-notes') + e);
    assert.deepEqual(objects(bytes).parts, ['Object 1/']);
  }
});
