// Forced colours (Windows contrast themes): the browser replaces every
// background and box-shadow with the theme's colours and drops gradients.
// The chosen preset tile, the "Remove everything" tile when ticked, the
// outlines of the buttons and the drop zone, and the arrow on the drop-down
// boxes are all drawn with those, so style.css draws them again with system
// colours and borders in an @media (forced-colors: active) block.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const css = readFileSync(new URL('../style.css', import.meta.url), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');

// The rules inside @media (forced-colors: active), as { selectors, body }.
function forcedRules() {
  const out = [];
  const re = /@media\s*\(forced-colors:\s*active\)\s*\{/g;
  let m;
  while ((m = re.exec(css))) {
    let i = m.index + m[0].length;
    for (;;) {
      const close = css.indexOf('}', i);
      const open = css.indexOf('{', i);
      if (open === -1 || close < open) break;
      const end = css.indexOf('}', open);
      out.push({ selectors: css.slice(i, open).split(',').map((s) => s.trim()), body: css.slice(open + 1, end) });
      i = end + 1;
    }
  }
  return out;
}

const rules = forcedRules();
const decl = (selector, prop) => {
  let value = null;
  for (const r of rules) {
    if (!r.selectors.includes(selector)) continue;
    const m = r.body.match(new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`));
    if (m) value = m[1].trim();
  }
  return value;
};

describe('forced colours', () => {
  test('there is a forced-colors block', () => {
    assert.ok(rules.length > 0);
  });

  test('the chosen preset tile and the ticked "Remove everything" tile stand out with the theme highlight', () => {
    for (const sel of ['.tile[aria-checked="true"]', '.tile-none.on']) {
      assert.equal(decl(sel, 'forced-color-adjust'), 'none', sel);
      assert.equal(decl(sel, 'background'), 'Highlight', sel);
      assert.equal(decl(sel, 'color'), 'HighlightText', sel);
    }
  });

  test('the symbols on a chosen tile take its colour, not grey or red', () => {
    for (const sel of ['.tile[aria-checked="true"] .sym', '.tile-none.on .sym']) assert.equal(decl(sel, 'color'), 'inherit', sel);
  });

  test('the bar under a chosen tile and its focus ring stay visible', () => {
    for (const sel of ['.tile[aria-checked="true"]::after', '.tile-none.on::after']) assert.equal(decl(sel, 'background'), 'HighlightText', sel);
    for (const sel of ['.tile[aria-checked="true"]:focus-visible', '.tile-none.on:has(:focus-visible)']) assert.equal(decl(sel, 'outline-color'), 'HighlightText', sel);
  });

  test('buttons, tiles and the drop zone get a real border', () => {
    for (const sel of ['.btn', '.tile', '.tile-none', '.dropzone']) assert.match(decl(sel, 'border') ?? '', /solid/, sel);
  });

  test('drop-down boxes get the browser’s own arrow back', () => {
    assert.equal(decl('select', 'appearance'), 'auto');
    assert.equal(decl('select', 'background-image'), 'none');
  });
});
