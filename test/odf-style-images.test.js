// OpenDocument styles can link a picture instead of embedding it: a page or
// paragraph background (style:background-image) or a fill bitmap
// (draw:fill-image), each with xlink:href. A link to a file on the author's
// computer there is reported as a picture's path, like a linked draw:image,
// and "Remove everything" shortens it to the file name; pictures inside the
// package (Pictures/...) stay.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODT = 'application/vnd.oasis.opendocument.text';
const STYLES = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${NS} office:version="1.3"><office:styles>`
  + '<draw:fill-image draw:name="Logo" xlink:href="file:///C:/Users/jdoe/Pictures/logo%231.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>'
  + '<draw:fill-image draw:name="Inside" xlink:href="Pictures/1000.png" xlink:type="simple"/>'
  + '</office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties>'
  + '<style:background-image xlink:href="/home/jdoe/Desktop/paper.jpg" xlink:type="simple" xlink:actuate="onLoad"/>'
  + '</style:page-layout-properties></style:page-layout></office:automatic-styles></office:document-styles>';
const CONTENT = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:text><text:p>Hi</text:p></office:text></office:body></office:document-content>`;
const odt = () => writeZip([
  { name: 'mimetype', data: ODT, method: 0 },
  { name: 'content.xml', data: CONTENT },
  { name: 'styles.xml', data: STYLES },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODT}"/>\n</manifest:manifest>` },
]);
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
const styles = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'styles.xml').read());

test('linked background and fill pictures in styles.xml are reported as pictures', () => {
  const w = note(odt());
  assert.ok(w, 'a local-file-links note');
  assert.equal(w.count, 2);
  assert.equal(w.pictures, 2);
  assert.deepEqual(w.targets, ['/home/jdoe/Desktop/paper.jpg', 'C:/Users/jdoe/Pictures/logo#1.png']);
});

test('"Remove everything" shortens them to the file name, and the package picture stays', () => {
  const out = writeOdfMetadata(odt(), {}, { removeAll: true });
  const s = styles(out);
  assert.doesNotMatch(s, /jdoe/);
  assert.match(s, /<draw:fill-image draw:name="Logo" xlink:href="logo%231\.png"/);
  assert.match(s, /<style:background-image xlink:href="paper\.jpg"/);
  assert.match(s, /xlink:href="Pictures\/1000\.png"/);
  assert.equal(note(out), undefined);
});

test('other saves keep them', () => {
  assert.match(styles(writeOdfMetadata(odt(), { title: 'x' })), /\/home\/jdoe\/Desktop\/paper\.jpg/);
});
