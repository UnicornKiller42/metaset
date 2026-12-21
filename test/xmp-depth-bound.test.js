// XMP elements may nest 256 levels deep, x:xmpmeta included. The limit test
// only parses 100000 levels, so moving the edge by one went unnoticed.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp } from '../src/pdf.js';
import { XMP_MAX_DEPTH } from '../src/xmp.js';

const xmp = (n) => `<x:xmpmeta xmlns:x="adobe:ns:meta/">${'<a>'.repeat(n)}${'</a>'.repeat(n)}</x:xmpmeta>`;

test('256 levels parse and 257 do not', () => {
  assert.equal(XMP_MAX_DEPTH, 256);
  assert.doesNotThrow(() => parseXmp(xmp(255)));
  assert.throws(() => parseXmp(xmp(256)), /nested more than 256 levels deep/);
});

test('an element that closes itself adds no level', () => {
  assert.doesNotThrow(() => parseXmp(xmp(255).replace('</a>', '<b/></a>')));
});
