// sizeText puts a byte count into the limit messages ("unpacks to more than
// the 5 bytes its header declares", "more than 256 MB"). The tests on limits
// only reach it with sizes in KB and MB; these pin the edges between bytes,
// KB and MB and the one-byte wording.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { sizeText } from '../src/inflate.js';

test('bytes, with "1 byte" for one', () => {
  assert.equal(sizeText(0), '0 bytes');
  assert.equal(sizeText(1), '1 byte');
  assert.equal(sizeText(2), '2 bytes');
  assert.equal(sizeText(1023), '1023 bytes');
});

test('KB from 1024 bytes, with one decimal at most', () => {
  assert.equal(sizeText(1024), '1 KB');
  assert.equal(sizeText(1536), '1.5 KB');
  assert.equal(sizeText(64 * 1024), '64 KB');
});

test('MB from 1024 KB', () => {
  assert.equal(sizeText(1024 * 1024), '1 MB');
  assert.equal(sizeText(1.5 * 1024 * 1024), '1.5 MB');
  assert.equal(sizeText(256 * 1024 * 1024), '256 MB');
});
