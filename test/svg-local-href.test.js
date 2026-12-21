// A linked picture in an SVG names the file it links to. Inkscape writes
// a relative xlink:href when it can and the full path when it can't (a
// picture on another drive, or in a folder above the drawing's), with the
// same full path in sodipodi:absref; other editors write href="file:///...".
// metaset cut sodipodi:absref but left the same path in the href. Now a
// link to a file on the author's computer is shortened to the file name, as
// a picture's path in Office is; web links and links inside the drawing stay.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { svgMetadata, stripSvg } from '../src/image-meta.js';

const L = (s) => new Uint8Array(Buffer.from(s, 'latin1'));
const NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
  + 'xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" xmlns:x2="http://www.w3.org/1999/xlink"';
const svg = (a, b, c, d) => `<svg ${NS}><image xlink:href="${a}" sodipodi:absref="/home/jdoe/Pictures/beach.png" width="1" height="1"/>`
  + `<image href='${b}' width="1" height="1"/><a x2:href="${c}"><rect width="1" height="1"/></a>`
  + `<use xlink:href="#r"/><image xlink:href="https://example.com/a.png"/><image xlink:href="${d}"/></svg>`;

test('a link to a local file in an SVG is shortened to the file name', () => {
  const input = L(svg('/home/jdoe/Pictures/beach.png', 'file:///D:/Shared/jdoe/Desktop/dunes%20map.jpg', 'C:\\Users\\jdoe\\notes.pdf', 'photo.png'));
  assert.deepEqual(svgMetadata(input), ['local links', 'file paths']);
  const out = Buffer.from(stripSvg(input)).toString('latin1');
  assert.equal(out, svg('beach.png', 'dunes%20map.jpg', 'notes.pdf', 'photo.png').replace(' sodipodi:absref="/home/jdoe/Pictures/beach.png"', ''));
  assert.ok(!out.includes('jdoe'));
  assert.deepEqual(svgMetadata(L(out)), []);
  assert.equal(stripSvg(L(out)), null);
});

test('an SVG whose links are all relative, web or internal is left alone', () => {
  const input = L(`<svg ${NS}><image xlink:href="pics/a.png"/><image href="https://example.com/b.png"/><use xlink:href="#r"/>`
    + '<image xlink:href="data:image/png;base64,AAAA"/><a href="mailto:x@example.com"/><image data-href="/home/jdoe/x.png"/></svg>');
  assert.deepEqual(svgMetadata(input), []);
  assert.equal(stripSvg(input), null);
});
