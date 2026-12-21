// An SVG picture whose only finding is a link to a file on the author's
// computer (an href or xlink:href, shortened to the file name since the
// SVG links were first handled) got the picture note "A picture ... carries
// camera data ... metaset leaves this out of the new copy". It is no camera
// data, and the link is shortened, not left out. Such a picture now gets a
// note of its own; one with camera or editing data too gets both facts.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';
import { readOfficeMetadata } from '../src/office.js';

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

const noteOf = async (name, bytes) => (await openFile(name, bytes)).hidden.find((n) => n.type === 'image-camera-data')?.text;
const LINK_ONE = 'A picture in this document links to a file on the computer it was made on, which can show a user name and folder names. metaset shortens the link to the file name in the new copy.';

test('a picture whose only finding is a local link is not called camera data', async () => {
  assert.equal(await noteOf('beach.docx', docx(linked)), LINK_ONE);
  assert.equal(await noteOf('beach.odt', odt(linked)), LINK_ONE);
  const w = readOfficeMetadata(docx(linked)).warnings.find((x) => x.type === 'image-camera-data');
  assert.equal(w.count, 1);
  assert.equal(w.linked, 1);
  assert.equal(w.linkOnly, 1);
});

test('two such pictures', async () => {
  assert.equal(await noteOf('beach.docx', docx(linked, linked)),
    '2 pictures in this document link to files on the computer they were made on, which can show a user name and folder names. metaset shortens the links to the file name in the new copy.');
});

test('a picture with camera data and a local link gets both facts', async () => {
  const text = await noteOf('beach.docx', docx(both));
  assert.match(text, /^A picture in this document carries camera data inside the picture file, .* metaset leaves this out of the new copy\. /);
  assert.match(text, / It also links to a file on the computer it was made on, which can show a user name and folder names\. metaset shortens the link to the file name in the new copy\.$/);
});

test('a picture with camera data and another with a local link', async () => {
  const text = await noteOf('beach.docx', docx(plain, linked));
  assert.match(text, /^A picture in this document carries camera data .* metaset leaves this out of the new copy\. Another picture links to a file on the computer it was made on, /);
  assert.match(text, /metaset shortens the link to the file name in the new copy\.$/);
});

test('a picture with camera data alone keeps the wording it had', async () => {
  const text = await noteOf('logo.docx', docx(plain));
  assert.equal(text, 'A picture in this document carries camera data inside the picture file, such as EXIF, a PNG\'s text or an SVG\'s metadata, which can name a camera and its serial number, a place, an editing app, a person or a folder on their computer. metaset leaves this out of the new copy.');
});
