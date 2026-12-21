// The report's message on pictures in an Office or OpenDocument file called
// an SVG's link to a file on the author's computer camera or editing data
// ("1 picture carries camera or editing data inside the picture file
// (local links); metaset leaves it out of the new copy."). It is no camera
// data, and the link is shortened to the file name, not left out, as the
// note on the page already says. The link now gets its own sentence.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip } from '../src/zip.js';
import { readOfficeMetadata } from '../src/office.js';
import { readOdfMetadata } from '../src/odf.js';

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

const messageOf = (m) => m.warnings.find((x) => x.type === 'image-camera-data')?.message;
const LINK_ONE = '1 picture links to a file on the computer it was made on; metaset shortens the link to the file name in the new copy.';

test('a picture whose only finding is a local link: no camera data, shortened', () => {
  assert.equal(messageOf(readOfficeMetadata(docx(linked))), LINK_ONE);
  assert.equal(messageOf(readOdfMetadata(odt(linked))), LINK_ONE);
});

test('two such pictures', () => {
  assert.equal(messageOf(readOfficeMetadata(docx(linked, linked))),
    '2 pictures link to files on the computer they were made on; metaset shortens the links to the file name in the new copy.');
});

test('camera data and a local link get a sentence each', () => {
  const text = messageOf(readOfficeMetadata(docx(both)));
  assert.match(text, /^1 picture carries camera or editing data inside the picture file \([^)]+\); metaset leaves it out of the new copy\. /);
  assert.doesNotMatch(text, /\(.*local links.*\)/);
  assert.match(text, / 1 picture links to a file on the computer it was made on; metaset shortens the link to the file name in the new copy\.$/);
  const two = messageOf(readOfficeMetadata(docx(plain, linked)));
  assert.match(two, /^1 picture carries camera or editing data .* 1 picture links to a file /);
});

test('camera data alone keeps the message it had', () => {
  assert.match(messageOf(readOfficeMetadata(docx(plain))),
    /^1 picture carries camera or editing data inside the picture file \([^)]+\); metaset leaves it out of the new copy\.$/);
});
