// The lines under "Looking for the old values in the saved file": they
// count the values that are still there and those that are not, and speak
// of one value as one, not as "the other old values".

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import * as m from '../src/ui-model.js';

describe('verify wording', () => {
  test('nothing found', () => {
    assert.equal(m.verifyVerdict(1, 0), 'The old value is not left in the new copy.');
    assert.equal(m.verifyVerdict(4, 0), 'None of the old values are left in the new copy.');
  });

  test('some found', () => {
    assert.equal(m.verifyVerdict(1, 1), 'The old value is still somewhere in the saved file.');
    assert.equal(m.verifyVerdict(3, 1), 'One old value is still somewhere in the saved file.');
    assert.equal(m.verifyVerdict(3, 3), '3 old values are still somewhere in the saved file.');
  });

  test('what was not found is named only when there is some, and counted', () => {
    assert.equal(m.notFoundText(1, 1), '');
    assert.equal(m.notFoundText(3, 3), '');
    assert.equal(m.notFoundText(3, 2), ' The other one was not found.');
    assert.equal(m.notFoundText(5, 2), ' The other 3 were not found.');
  });

  test('the result panel uses them', () => {
    const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
    assert.match(app, /model\.verifyVerdict\(/);
    assert.match(app, /model\.notFoundText\(/);
    assert.doesNotMatch(app, /The other old values were not found/);
  });
});
