// After a save, the line "The saved copy no longer has the ... the original
// had" named "camera data in images" for an SVG picture whose only finding
// was a link to a file on the author's computer. It had no camera data, and
// the copy still has the link, shortened to the file name. Such a picture
// now counts as "folder paths of linked files", the words the line uses for
// the other shortened links; one with camera data too counts as both.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const SVG_NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
  + 'xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd"';
const linked = `<svg ${SVG_NS}><image xlink:href="/home/jdoe/Pictures/beach.png" width="1" height="1"/></svg>`;
const both = `<svg ${SVG_NS} sodipodi:docname="beach-map.svg"><image xlink:href="file:///D:/jdoe/dunes.jpg" width="1" height="1"/></svg>`;
const plain = `<svg ${SVG_NS} sodipodi:docname="logo.svg"><rect width="1" height="1"/></svg>`;

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="svg" ContentType="image/svg+xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';
const docx = (...svgs) => writeZip([
  { name: '[Content_Types].xml', data: CT },
  { name: '_rels/.rels', data: RELS },
  { name: 'word/document.xml', data: DOC },
  ...svgs.map((s, i) => ({ name: `word/media/image${i + 1}.svg`, data: s })),
]);

const ODT = 'application/vnd.oasis.opendocument.text';
const odt = (...svgs) => writeZip([
  { name: 'mimetype', data: ODT, method: 0 },
  { name: 'content.xml', data: '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:body><office:text/></office:body></office:document-content>' },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODT}"/>\n</manifest:manifest>` },
  ...svgs.map((s, i) => ({ name: `Pictures/image${i + 1}.svg`, data: s })),
]);

async function gone(name, bytes) {
  const doc = await openFile(name, bytes);
  const after = doc.reread(await doc.write({}));
  return hiddenGone(doc.hidden, after.hidden);
}

test('a picture whose only finding is a local link: its folder path is gone, not camera data', async () => {
  assert.deepEqual(await gone('beach.docx', docx(linked)), ['folder paths of linked files']);
  assert.deepEqual(await gone('beach.odt', odt(linked)), ['folder paths of linked files']);
});

test('camera data and a local link: both are named', async () => {
  assert.deepEqual(await gone('beach.docx', docx(both)), ['camera data in images', 'folder paths of linked files']);
  assert.deepEqual(await gone('beach.docx', docx(plain, linked)), ['camera data in images', 'folder paths of linked files']);
});

test('camera data alone is named as before', async () => {
  assert.deepEqual(await gone('logo.docx', docx(plain)), ['camera data in images']);
});
