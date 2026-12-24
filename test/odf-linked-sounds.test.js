// An Impress slide can play a sound on its transition or on a click
// (presentation:sound) and an animation can play one (anim:audio); a list
// can use a linked picture as its bullet (text:list-level-style-image) and
// an alphabetical index can read a concordance file
// (text:alphabetical-index-auto-mark-file). Each names its file in an
// xlink:href that can be a full path on the author's computer. metaset
// neither reported these nor shortened them, so Remove everything kept the
// user's folders while it shortened every other local link. They now get
// the local-file-links note and are shortened to the file name, with a '#'
// kept as part of it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
  + 'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:anim="urn:oasis:names:tc:opendocument:xmlns:animation:1.0" '
  + 'xmlns:smil="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const content = (styles, body) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:automatic-styles>${styles}</office:automatic-styles><office:body>${body}</office:body></office:document-content>`;
const pkg = (mime, c) => writeZip([
  { name: 'mimetype', data: mime, method: 0 },
  { name: 'content.xml', data: c },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/>\n</manifest:manifest>` },
]);
const ODP = 'application/vnd.oasis.opendocument.presentation';
const ODT = 'application/vnd.oasis.opendocument.text';
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

const SOUNDS = content(
  '<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties presentation:transition-type="automatic">'
  + '<presentation:sound xlink:href="file:///C:/Users/jdoe/Music/applause.wav" xlink:type="simple" xlink:show="new" xlink:actuate="onRequest"/>'
  + '</style:drawing-page-properties></style:style>',
  '<office:presentation><draw:page draw:name="p1" draw:style-name="dp1">'
  + '<anim:par presentation:node-type="timing-root"><anim:seq><anim:par smil:begin="0s">'
  + '<anim:audio xlink:href="\\\\fileserver\\audio\\take#2.wav" anim:audio-level="1"/>'
  + '<anim:audio xlink:href="../../share/gallery/sounds/apert.wav"/>'
  + '</anim:par></anim:seq></anim:par>'
  + '<draw:frame><draw:text-box><text:p>Hi</text:p></draw:text-box></draw:frame>'
  + '</draw:page></office:presentation>',
);

test('odp: sounds linked to a transition or an animation are reported as local links', () => {
  const w = note(pkg(ODP, SOUNDS));
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 2);
  assert.equal(w.pictures, 0);
  assert.deepEqual(w.pointTo, ['file']);
  assert.deepEqual(w.targets, ['C:/Users/jdoe/Music/applause.wav', '\\\\fileserver\\audio\\take#2.wav']);
});

test('odp: Remove everything shortens them to the file name, a "#" included', () => {
  const out = writeOdfMetadata(pkg(ODP, SOUNDS), {}, { removeAll: true });
  const c = part(out, 'content.xml');
  assert.ok(!c.includes('jdoe') && !c.includes('fileserver'), c);
  assert.equal(c, SOUNDS
    .replace('file:///C:/Users/jdoe/Music/applause.wav', 'applause.wav')
    .replace('\\\\fileserver\\audio\\take#2.wav', 'take#2.wav'));
  assert.equal(note(out), undefined);
});

test('odp: an ordinary save keeps the sounds as they are', () => {
  const input = pkg(ODP, SOUNDS);
  assert.equal(part(writeOdfMetadata(input, { title: 'Deck' }), 'content.xml'), SOUNDS);
});

const LISTS = content(
  '<text:list-style style:name="L1"><text:list-level-style-image text:level="1" xlink:href="/Users/qmarlowe/Pictures/bullet#2.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></text:list-style>',
  '<office:text><text:list text:style-name="L1"><text:list-item><text:p>One</text:p></text:list-item></text:list>'
  + '<text:alphabetical-index text:name="Index1"><text:alphabetical-index-source text:main-entry-style-name="Main"/>'
  + '<text:alphabetical-index-auto-mark-file xlink:href="file:///home/qmarlowe/index/terms.sdi" xlink:type="simple"/>'
  + '<text:index-body/></text:alphabetical-index></office:text>',
);

test('odt: a linked bullet picture and a concordance file are reported and shortened', () => {
  const input = pkg(ODT, LISTS);
  const w = note(input);
  assert.equal(w?.count, 2);
  assert.equal(w.pictures, 1);
  assert.match(w.message, /^1 link points to a file and 1 picture keeps the path of the file it was inserted from /);
  const c = part(writeOdfMetadata(input, {}, { removeAll: true }), 'content.xml');
  assert.ok(!c.includes('qmarlowe'), c);
  assert.equal(c, LISTS.replace('/Users/qmarlowe/Pictures/bullet#2.png', 'bullet#2.png').replace('file:///home/qmarlowe/index/terms.sdi', 'terms.sdi'));
});
