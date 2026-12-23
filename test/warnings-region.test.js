// The hidden region that reads the form's warnings out is a plain div with
// aria-live. A plain div has no role, and aria-label isn't allowed on an
// element without one: screen readers ignore it, and checkers flag it. The
// region needs no name to be read out, so it has none, and no element on
// the page carries aria-label without a role that takes one.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

const tagOf = (id) => {
  const m = html.match(new RegExp(`<[a-z]+\\b[^>]*\\bid="${id}"[^>]*>`));
  assert.ok(m, `#${id} not found in index.html`);
  return m[0];
};

describe('the live region for warnings', () => {
  test('is a polite live region with no aria-label', () => {
    const tag = tagOf('warnings');
    assert.match(tag, /^<div\b/);
    assert.match(tag, /aria-live="polite"/);
    assert.doesNotMatch(tag, /\brole=/);
    assert.doesNotMatch(tag, /aria-label=/);
  });

  test('app.js writes the warnings into it', () => {
    assert.match(app, /\$\('warnings'\)\.replaceChildren\(\.\.\.list\.map\(\(w\) => h\('p', \{\}, withBdi\(w\.parts \?\? \[w\.text\]\)\)\)\)/);
  });

  test('no div, span or p in index.html has aria-label without a role', () => {
    for (const [tag] of html.matchAll(/<(?:div|span|p)\b[^>]*>/g)) {
      if (/aria-label=/.test(tag)) assert.match(tag, /\brole="/, tag);
    }
  });
});
