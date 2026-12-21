// A crafted TIFF whose many dropped entries all claim the same large value,
// or whose pages share one huge strip array, is cleaned in one pass or left
// alone, not after minutes. An SVG nested many levels deep resolves its
// prefixes at the same cost at every level, and a declaration on an empty
// element or on the metadata it drops does not reach the elements after it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { stripTiff, tiffMetadata, svgMetadata, stripSvg } from '../src/image-meta.js';

const L = (s) => new Uint8Array(Buffer.from(s, 'latin1'));

test('many dropped TIFF entries that claim the whole file take one pass', () => {
  const N = 1 << 20;
  const E = 20000;
  const d = new Uint8Array(N);
  const v = new DataView(d.buffer);
  d.set([0x49, 0x49, 42, 0, 8, 0, 0, 0]);
  v.setUint16(8, E, true);
  for (let i = 0; i < E; i++) {
    const e = 10 + i * 12;
    v.setUint16(e, 270, true);
    v.setUint16(e + 2, 2, true);
    v.setUint32(e + 4, N - 16, true);
    v.setUint32(e + 8, 16, true);
  }
  d.fill(0x41, 10 + E * 12 + 4);
  const t = Date.now();
  const out = stripTiff(d);
  assert.ok(Date.now() - t < 3000);
  assert.equal(v.getUint16(8, true), E);
  assert.equal(out[8] | (out[9] << 8), 0);
  assert.ok(out.subarray(16).every((b) => b === 0));
});

test('TIFF pages that share one huge strip array are left alone', () => {
  const N = 1 << 20;
  const d = new Uint8Array(N);
  const v = new DataView(d.buffer);
  d.set([0x49, 0x49, 42, 0]);
  let at = 8;
  v.setUint32(4, at, true);
  for (let k = 0; k < 1000; k++) {
    const e = at + 2;
    v.setUint16(at, 3, true);
    for (const [i, tag] of [[0, 273], [1, 279]]) {
      v.setUint16(e + i * 12, tag, true);
      v.setUint16(e + i * 12 + 2, 4, true);
      v.setUint32(e + i * 12 + 4, (N >> 2) - 64000, true);
      v.setUint32(e + i * 12 + 8, 64000, true);
    }
    v.setUint16(e + 24, 305, true);
    v.setUint16(e + 26, 2, true);
    v.setUint32(e + 28, 2, true);
    d[e + 32] = 0x41;
    const next = at + 2 + 36 + 4;
    v.setUint32(at + 2 + 36, k < 999 ? next : 0, true);
    at = next;
  }
  const t = Date.now();
  assert.equal(stripTiff(d), null);
  assert.deepEqual(tiffMetadata(d), []);
  assert.ok(Date.now() - t < 3000);
});

test('a deeply nested SVG is walked in linear time', () => {
  const n = 80000;
  const d = L(`<svg xmlns="http://www.w3.org/2000/svg">${'<g q:x="1">'.repeat(n)}${'</g>'.repeat(n)}</svg>`);
  const t = Date.now();
  assert.deepEqual(svgMetadata(d), []);
  assert.ok(Date.now() - t < 5000);
});

test('an SVG prefix declared on an empty or dropped element stays there', () => {
  const sp = 'http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd';
  const head = '<svg xmlns="http://www.w3.org/2000/svg" xmlns:sodipodi="http://example.com/other">';
  for (const decl of [`<g xmlns:sodipodi="${sp}"/>`, `<metadata xmlns:sodipodi="${sp}">x</metadata>`]) {
    const d = L(`${head}${decl}<g sodipodi:docname="kept.svg"/></svg>`);
    const out = stripSvg(d);
    const text = out ? Buffer.from(out).toString('latin1') : Buffer.from(d).toString('latin1');
    assert.ok(text.includes('sodipodi:docname="kept.svg"'), decl);
  }
  const inner = L(`${head}<g xmlns:sodipodi="${sp}"><g sodipodi:docname="Jane"/></g><g sodipodi:docname="kept.svg"/></svg>`);
  const text = Buffer.from(stripSvg(inner)).toString('latin1');
  assert.ok(!text.includes('Jane') && text.includes('sodipodi:docname="kept.svg"'));
});
