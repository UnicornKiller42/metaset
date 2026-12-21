// parseXml stops at 256 levels of nesting. The limit tests only feed it
// 100000 levels, so moving the line by one, or counting elements that close
// themselves or that have already closed, went unnoticed. These pin the edge.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXml, XML_MAX_DEPTH } from '../src/office.js';

const nested = (n, inner = '') => '<a>'.repeat(n) + inner + '</a>'.repeat(n);

test('256 levels parse and 257 do not', () => {
  assert.equal(XML_MAX_DEPTH, 256);
  assert.doesNotThrow(() => parseXml(nested(256)));
  assert.throws(() => parseXml(nested(257)), /nested more than 256 levels deep/);
});

test('an element that closes itself adds no level', () => {
  assert.doesNotThrow(() => parseXml(nested(256, '<b/>')));
});

test('closed siblings do not add up to a level each', () => {
  assert.doesNotThrow(() => parseXml(`<r>${'<a><b></b></a>'.repeat(300)}</r>`));
});
