// Colour contrast, computed from the hex values in style.css for the light
// theme and the prefers-color-scheme: dark one. Text needs 4.5:1 (WCAG AA),
// the tile symbols 3:1.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const css = readFileSync(new URL('../style.css', import.meta.url), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');

// Rules in source order, each with the @media it sits in (or null).
function rules(src) {
  const out = [];
  let i = 0;
  const walk = (media) => {
    while (i < src.length) {
      const open = src.indexOf('{', i);
      const close = src.indexOf('}', i);
      if (close !== -1 && (open === -1 || close < open)) { i = close + 1; return; }
      if (open === -1) { i = src.length; return; }
      const head = src.slice(i, open).trim();
      i = open + 1;
      if (head.startsWith('@media')) { walk(head); continue; }
      const end = src.indexOf('}', i);
      out.push({ media, selectors: head.split(',').map((s) => s.trim()), body: src.slice(i, end) });
      i = end + 1;
    }
  };
  walk(null);
  return out;
}

const all = rules(css);
const DARK = '@media (prefers-color-scheme: dark)';
const applies = (r, scheme) => r.media === null || (scheme === 'dark' && r.media === DARK);

function vars(scheme) {
  const v = {};
  for (const r of all) {
    if (!r.selectors.includes(':root') || !applies(r, scheme)) continue;
    for (const [, k, val] of r.body.matchAll(/--([\w-]+)\s*:\s*([^;]+);/g)) v[k] = val.trim();
  }
  return v;
}

// The colour the last applying rule gives, among selectors listed from
// least to most specific; `fallback` when none sets it.
function colour(scheme, selectors, fallback) {
  const v = vars(scheme);
  let best = null;
  for (const r of all) {
    if (!applies(r, scheme)) continue;
    const m = r.body.match(/(?:^|;)\s*color\s*:\s*([^;]+)/);
    if (!m) continue;
    const rank = Math.max(...r.selectors.map((s) => selectors.indexOf(s)));
    if (rank < 0 || (best && rank < best.rank)) continue;
    best = { rank, value: m[1].trim() };
  }
  let value = best ? best.value : fallback;
  if (value === 'inherit') value = fallback;
  return value.replace(/var\(--([\w-]+)\)/, (_, k) => v[k]);
}

const lum = (hex) => {
  const c = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
    .map((x) => (x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4));
  return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2];
};
const ratio = (a, b) => {
  const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p);
  return (x + 0.05) / (y + 0.05);
};

for (const scheme of ['light', 'dark']) {
  const v = vars(scheme);

  test(`${scheme}: muted text is at least 4.5:1 on every background`, () => {
    // Red text (.gone .found .what) only sits on the page, never on the wash.
    const pairs = [['ink-2', 'ink-3'].flatMap((fg) => ['paper', 'sheet', 'field', 'leak-wash'].map((bg) => [fg, bg])),
      [['leak', 'paper'], ['leak', 'sheet']]].flat();
    for (const [fg, bg] of pairs)
      assert.ok(ratio(v[fg], v[bg]) >= 4.5, `${fg} on ${bg}: ${ratio(v[fg], v[bg]).toFixed(2)}`);
    assert.ok(ratio(v['on-acid'] ?? '#000000', v.acid) >= 4.5);
  });

  test(`${scheme}: a chosen tile's symbol is at least 3:1 on its fill`, () => {
    const fill = v.ink; // .tile[aria-checked="true"], .tile-none.on
    const keep = colour(scheme, ['.tile .sym', '.tile.keep .sym', '.tile[aria-checked="true"] .sym'], 'var(--paper)');
    const none = colour(scheme, ['.tile .sym', '.tile-none .sym', '.tile-none.on .sym'], 'var(--paper)');
    assert.ok(ratio(keep, fill) >= 3, `"Keep as it is": ${ratio(keep, fill).toFixed(2)}`);
    assert.ok(ratio(none, fill) >= 3, `"Remove everything": ${ratio(none, fill).toFixed(2)}`);
  });
}
