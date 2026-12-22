// The list of old values after a save: a struck value is gone, an
// underlined one is still in the file. The strike is a background gradient
// and the underline a box-shadow, both dropped in forced colours (Windows
// contrast themes), and a screen reader does not read a strike out at all,
// so a gone value was only told apart from a found one by what was missing.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const css = readFileSync(new URL('../style.css', import.meta.url), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');
const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function forcedBlock() {
  const m = /@media\s*\(forced-colors:\s*active\)\s*\{/.exec(css);
  assert.ok(m, 'no forced-colors block');
  let i = m.index + m[0].length;
  let depth = 1;
  while (depth) { const c = css[i++]; if (c === '{') depth++; else if (c === '}') depth--; }
  return css.slice(m.index, i);
}

const ruleFor = (block, selector) => {
  for (const [, head, body] of block.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
    if (head.split(',').map((s) => s.trim()).includes(selector)) return body;
  }
  return '';
};

describe('gone and still old values', () => {
  test('in forced colours a gone value is struck with a real line-through', () => {
    assert.match(ruleFor(forcedBlock(), '.gone s'), /text-decoration\s*:\s*line-through/);
  });

  test('in forced colours a value still in the file, and one in an earlier version, is underlined', () => {
    const block = forcedBlock();
    for (const sel of ['.gone .still', '.old']) assert.match(ruleFor(block, sel), /text-decoration\s*:\s*underline/, sel);
  });

  test('a screen reader hears that a gone value was not found', () => {
    const item = app.match(/:\s*h\('li', \{\}, h\('s', \{ (?:dir: 'auto', )?text: shownOld\(i\) \}\),([^\n]+)/);
    assert.ok(item, 'gone item not found in app.js');
    assert.match(item[1], /class: 'visually-hidden', text: ', not found'/);
  });
});
