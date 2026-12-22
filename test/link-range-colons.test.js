// Patch 42 lets a colon through in the cell range after a '!' in a linked
// object's source (Book1.xlsx!Sheet1!R1C1:R4C4). A classic Mac path that is
// not recognised as one, with a '!' in its first name, must still shorten
// to "." and not keep its folder names.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { shortTarget } from '../src/local-paths.js';

test('a range after a "!" keeps its colon', () => {
  assert.equal(shortTarget('file:///C:\\Users\\jdoe\\Book1.xlsx!Sheet1!R1C1:R4C4'), 'Book1.xlsx!Sheet1!R1C1:R4C4');
  assert.equal(shortTarget('C:\\x\\Book1.xlsx!Sheet1!A1:D4'), 'Book1.xlsx!Sheet1!A1:D4');
  assert.equal(shortTarget('C:\\x\\Book1.xlsx!Sheet1'), 'Book1.xlsx!Sheet1');
});

test('colons outside a range after a "!" still shorten to "."', () => {
  assert.equal(shortTarget('file:///Data!:Projects:Budget.xlsx'), '.');
  assert.equal(shortTarget('file:///Projects!2024:Clients:jdoe:Budget.xlsx'), '.');
  assert.equal(shortTarget('file:///Work!Clients:jdoe!Budget.xlsx'), '.');
});
