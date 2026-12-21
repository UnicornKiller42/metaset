// The "Remove everything" tile is a label around the real checkbox. A
// label's text is the checkbox's name, so the hint inside it, hidden only
// to the eye, made the name "Remove everything The new copy will say
// nothing ..." and was then read a second time as the description. The hint
// is now hidden from screen readers too: aria-describedby still reads it,
// since a description may point at hidden text, and the name is just the
// words on the tile.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');

const label = (() => {
  const start = html.indexOf('<label class="tile tile-none" for="remove-all">');
  assert.ok(start >= 0, 'the Remove everything tile is not in index.html');
  return html.slice(start, html.indexOf('</label>', start) + 8);
})();

// The text inside the label that a screen reader takes as the name: every
// element marked aria-hidden="true" is left out, and so is the checkbox.
function spokenName(src) {
  let s = src.replace(/<input\b[^>]*>/g, '');
  s = s.replace(/<(span)\b[^>]*aria-hidden="true"[^>]*>[\s\S]*?<\/\1>/g, '');
  return s.replace(/<[^>]+>/g, ' ').replace(/&empty;/g, '∅').replace(/\s+/g, ' ').trim();
}

describe('the Remove everything checkbox', () => {
  test('its name is the words on the tile', () => {
    assert.equal(spokenName(label), 'Remove everything');
  });

  test('the hint is still its description', () => {
    assert.match(label, /<input type="checkbox" id="remove-all"[^>]*aria-describedby="remove-all-hint"/);
    assert.match(label, /<span class="visually-hidden" id="remove-all-hint" aria-hidden="true">The new copy will say nothing about who made it, with which app, or when\.<\/span>/);
  });
});
