// Two more kinds of link in OpenDocument files can point to a file on the
// author's computer: the click action of a shape, picture or button ("Go to
// document" under Interaction in Draw and Impress, a presentation:
// event-listener with an xlink:href) and the areas of an image map
// (draw:area-rectangle, draw:area-circle, draw:area-polygon). Neither was
// reported, and "Remove everything" left their full paths in the copy.
// Now they are reported and shortened like the other links; a macro
// (vnd.sun.star.script:) or web address stays.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
  + 'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" '
  + 'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODG = 'application/vnd.oasis.opendocument.graphics';
const listener = (href, action = 'show') => `<presentation:event-listener script:event-name="dom:click" presentation:action="${action}" xlink:href="${href}" xlink:type="simple" xlink:show="embed" xlink:actuate="onRequest"/>`;
const BODY = '<office:drawing><draw:page draw:name="page1">'
  + `<draw:custom-shape svg:x="1cm" svg:y="1cm"><office:event-listeners>${listener('file:///D:/Clients/Smith/plan%20B.odg#page2')}</office:event-listeners></draw:custom-shape>`
  + `<draw:custom-shape svg:x="3cm" svg:y="1cm"><office:event-listeners>${listener('vnd.sun.star.script:Standard.Module1.Main?language=Basic&amp;location=document', 'execute')}</office:event-listeners></draw:custom-shape>`
  + '<draw:frame><draw:image xlink:href="Pictures/1.png"/><draw:image-map>'
  + '<draw:area-rectangle xlink:href="\\\\fileserver\\clients\\Smith\\offer.pdf" svg:x="0cm" svg:y="0cm" svg:width="1cm" svg:height="1cm"/>'
  + '<draw:area-circle xlink:href="https://example.com/" svg:cx="2cm" svg:cy="2cm" svg:r="1cm"/>'
  + '</draw:image-map></draw:frame>'
  + '</draw:page></office:drawing>';
const content = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body>${BODY}</office:body></office:document-content>`;
const pkg = () => writeZip([
  { name: 'mimetype', data: ODG, method: 0 },
  { name: 'content.xml', data: content },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODG}"/>\n</manifest:manifest>` },
]);
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

test('a click action and an image map area that point to local files are reported', () => {
  const w = note(pkg());
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 2);
  assert.equal(w.pictures, 0);
  assert.deepEqual(w.targets, ['D:/Clients/Smith/plan B.odg#page2', '\\\\fileserver\\clients\\Smith\\offer.pdf']);
});

test('Remove everything shortens them; the macro and the web link stay', () => {
  const out = writeOdfMetadata(pkg(), {}, { removeAll: true });
  const c = part(out, 'content.xml');
  assert.doesNotMatch(c, /Smith|Clients|fileserver/);
  assert.match(c, /presentation:action="show" xlink:href="plan%20B\.odg#page2"/);
  assert.match(c, /<draw:area-rectangle xlink:href="offer\.pdf"/);
  assert.match(c, /xlink:href="vnd\.sun\.star\.script:Standard\.Module1\.Main\?language=Basic&amp;location=document"/);
  assert.match(c, /<draw:area-circle xlink:href="https:\/\/example\.com\/"/);
  assert.equal(note(out), undefined);
});

test('other saves keep them as they are', () => {
  const out = writeOdfMetadata(pkg(), { title: 'Plan' });
  assert.equal(part(out, 'content.xml'), content);
});
