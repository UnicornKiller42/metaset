// A picture, video, sound or bullet embedded in an OpenDocument file is
// linked by a relative xlink:href to its file in the package, resolved from
// the folder of the part the link is in. metaset took such an href for a
// link on the author's computer when its path had a folder named Users in
// it (Pictures/Users/qmarlowe/x.png), reported it, and Remove everything
// shortened it to x.png, so nothing pointed to the embedded file any more.
// An href that names an entry of the package is now never a local link; a
// relative one that does not (../Users/qmarlowe/x.wav, or a file that is
// not in the package) is reported and shortened as before. Office files
// tell their own parts from outside files by TargetMode and need no change.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
  + 'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const doc = (root, body) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:${root} ${NS} office:version="1.3">${body}</office:${root}>`;
const ODP = 'application/vnd.oasis.opendocument.presentation';
const ODT = 'application/vnd.oasis.opendocument.text';
const pkg = (mime, parts, files = []) => writeZip([
  { name: 'mimetype', data: mime, method: 0 },
  ...Object.entries(parts).map(([name, data]) => ({ name, data })),
  ...files.map((name) => ({ name, data: new Uint8Array([1, 2, 3, 4]) })),
]);
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

const SLIDE = doc('document-content', '<office:body><office:presentation><draw:page draw:name="p1">'
  + '<draw:frame><draw:image xlink:href="Pictures/Users/qmarlowe/x.png"/></draw:frame>'
  + '<draw:frame><draw:plugin xlink:href="Media/Users/qmarlowe/v.mp4"/></draw:frame>'
  + '<draw:frame><draw:image xlink:href="Pictures/Users/qmarlowe/my%20y.png"/></draw:frame>'
  + '<presentation:sound xlink:href="./Media/Users/qmarlowe/s.wav"/>'
  + '</draw:page></office:presentation></office:body>');
const STYLES = doc('document-styles', '<office:styles><text:list-style style:name="L1">'
  + '<text:list-level-style-image text:level="1" xlink:href="Pictures/Users/qmarlowe/bullet#2.png"/>'
  + '</text:list-style></office:styles>');
const FILES = ['Pictures/Users/qmarlowe/x.png', 'Media/Users/qmarlowe/v.mp4', 'Pictures/Users/qmarlowe/my y.png', 'Media/Users/qmarlowe/s.wav', 'Pictures/Users/qmarlowe/bullet#2.png'];

test('odp: embedded files in a folder named Users are not local links', () => {
  const input = pkg(ODP, { 'content.xml': SLIDE, 'styles.xml': STYLES }, FILES);
  assert.equal(note(input), undefined);
  const out = writeOdfMetadata(input, {}, { removeAll: true });
  assert.equal(part(out, 'content.xml'), SLIDE);
  assert.equal(part(out, 'styles.xml'), STYLES);
});

test('odp: the same hrefs with no such entry in the package are still reported and shortened', () => {
  const input = pkg(ODP, { 'content.xml': SLIDE, 'styles.xml': STYLES });
  assert.equal(note(input)?.count, 5);
  const out = writeOdfMetadata(input, {}, { removeAll: true });
  assert.equal(part(out, 'content.xml'), SLIDE
    .replace('Pictures/Users/qmarlowe/x.png', 'x.png').replace('Media/Users/qmarlowe/v.mp4', 'v.mp4')
    .replace('Pictures/Users/qmarlowe/my%20y.png', 'my%20y.png').replace('./Media/Users/qmarlowe/s.wav', 's.wav'));
  assert.equal(part(out, 'styles.xml'), STYLES.replace('Pictures/Users/qmarlowe/bullet#2.png', 'bullet#2.png'));
});

const MAIN = doc('document-content', '<office:body><office:text>'
  + '<draw:frame><draw:object xlink:href="./Users/qmarlowe/Object 1"/></draw:frame>'
  + '<text:p><text:a xlink:href="../Users/qmarlowe/x.wav">x</text:a></text:p>'
  + '</office:text></office:body>');
const SUB = doc('document-content', '<office:body><office:drawing><draw:page>'
  + '<draw:frame><draw:image xlink:href="../../../Pictures/Users/qmarlowe/z.png"/></draw:frame>'
  + '<draw:frame><draw:image xlink:href="Pictures/Users/qmarlowe/w.png"/></draw:frame>'
  + '<draw:frame><draw:image xlink:href="../../../../Users/qmarlowe/far.png"/></draw:frame>'
  + '</draw:page></office:drawing></office:body>');

test('odt: an object and the hrefs in it resolve from the object folder', () => {
  const input = pkg(ODT, { 'content.xml': MAIN, 'Users/qmarlowe/Object 1/content.xml': SUB },
    ['Pictures/Users/qmarlowe/z.png', 'Users/qmarlowe/Object 1/Pictures/Users/qmarlowe/w.png', 'Users/qmarlowe/x.wav']);
  // ../Users/qmarlowe/x.wav climbs out of the package: an entry of that
  // name inside it is not what it points to.
  const w = note(input);
  assert.deepEqual(w?.targets, ['../../../../Users/qmarlowe/far.png', '../Users/qmarlowe/x.wav']);
  const out = writeOdfMetadata(input, {}, { removeAll: true });
  assert.equal(part(out, 'content.xml'), MAIN.replace('../Users/qmarlowe/x.wav', 'x.wav'));
  assert.equal(part(out, 'Users/qmarlowe/Object 1/content.xml'), SUB.replace('../../../../Users/qmarlowe/far.png', 'far.png'));
  assert.equal(note(out), undefined);
});

test('docx: a part of the package in a folder named Users is not a local link', () => {
  const src = readZip(readFileSync(new URL('../examples/jane-doe-cover-letter.docx', import.meta.url)));
  const entries = src.entries.map((e) => ({ name: e.name, data: e.read() }));
  const rels = entries.find((e) => e.name === 'word/_rels/document.xml.rels');
  const text = new TextDecoder().decode(rels.data).replace('</Relationships>',
    '<Relationship Id="rIdU1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/Users/qmarlowe/x.png"/></Relationships>');
  rels.data = new TextEncoder().encode(text);
  entries.push({ name: 'word/media/Users/qmarlowe/x.png', data: new Uint8Array([1, 2, 3, 4]) });
  const input = writeZip(entries);
  // The example's own link to a PDF on the author's computer is still there.
  assert.deepEqual(readOfficeMetadata(input).warnings.find((w) => w.type === 'local-file-links')?.targets, ['C:/Users/jdoe/Documents/portfolio.pdf']);
  const out = writeOfficeMetadata(input, {}, { removeAll: true });
  assert.ok(new TextDecoder().decode(readZip(out).entries.find((e) => e.name === 'word/_rels/document.xml.rels').read()).includes('Target="media/Users/qmarlowe/x.png"'));
});
