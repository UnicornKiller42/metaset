// A long app name or person's name is cut to 40 characters on the verdict
// line. The cut counted UTF-16 code units, so an emoji or a character
// outside the Basic Multilingual Plane at the cut lost its second half and
// showed as a replacement character before the "…".

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { appShortName, verdictLine } from '../src/ui-model.js';

test('a cut never leaves half an emoji', () => {
  const s = appShortName(`Made with ${'😀'.repeat(30)}`);
  assert.ok(s.isWellFormed(), JSON.stringify(s));
  assert.match(s, /😀…$/);
  assert.ok(appShortName(`x${'𠀀'.repeat(30)}`).isWellFormed());
});

test('the verdict line stays well formed with long non-Latin names', () => {
  for (const v of [`${'x'.repeat(14)}${'😀'.repeat(30)}`, '名前'.repeat(30), `Jane ${'👩‍💻'.repeat(20)}`]) {
    const line = verdictLine('pdf', { Author: v, Creator: v });
    assert.ok(line.isWellFormed(), JSON.stringify(line));
  }
});

test('a name of 40 characters or fewer is shown whole', () => {
  assert.equal(appShortName('😀'.repeat(20)), '😀'.repeat(20));
});
