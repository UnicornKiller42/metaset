// PDF arrays and dictionaries may hold values 256 levels deep and no deeper.
// The limit test only parses 5000 open brackets, so moving the edge by one
// went unnoticed. These pin it for arrays and dictionaries.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Lexer, ParseError, parseValue, MAX_NESTING } from '../src/objects.js';

const parse = (s) => parseValue(new Lexer(Buffer.from(s)));
const arrays = (n) => '['.repeat(n) + '1' + ']'.repeat(n);
const dicts = (n) => '<</K '.repeat(n) + '1' + '>>'.repeat(n);
const deep = (err) => err instanceof ParseError && /nested more than 256 levels deep/.test(err.message);

test('a value 256 levels deep in arrays parses, one at 257 does not', () => {
  assert.equal(MAX_NESTING, 256);
  assert.doesNotThrow(() => parse(arrays(256)));
  assert.throws(() => parse(arrays(257)), deep);
});

test('a value 256 levels deep in dictionaries parses, one at 257 does not', () => {
  assert.doesNotThrow(() => parse(dicts(256)));
  assert.throws(() => parse(dicts(257)), deep);
});
