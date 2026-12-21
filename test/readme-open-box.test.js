// The README's first step named an "Open button", but the page has none:
// files are chosen through the "Drop a file here or choose one" box, a
// button that opens the file chooser. The README now names that box, and
// the endings it lists for choosing are the ones the chooser accepts.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const readme = readFileSync(new URL('../README.md', import.meta.url), 'utf8');
const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');

const step1 = readme.slice(readme.indexOf('## How to use'), readme.indexOf('\n2. ', readme.indexOf('## How to use')));
const boxTitle = html.match(/<span class="dropzone-title">([\s\S]*?)<\/span>/)[1].replace(/<br>/g, ' ').trim();

describe('the README on choosing a file', () => {
  test('names no Open button, which the page does not have', () => {
    assert.doesNotMatch(step1, /Open button/);
    assert.doesNotMatch(html, />\s*Open\s*</);
  });

  test('names the box by the words on it', () => {
    assert.equal(boxTitle, 'Drop a file here or choose one');
    assert.ok(step1.includes(`"${boxTitle}" box`), 'step 1 does not name the box');
    assert.match(html, /<button type="button" class="dropzone" id="dropzone"/);
  });

  test('lists the endings the file chooser accepts', () => {
    const accept = html.match(/id="file-input"[\s\S]*?accept="([^"]*)"/)[1];
    const fromHtml = accept.split(',').filter((a) => a.startsWith('.')).sort();
    const listed = step1.match(/lets you choose ([^;]*) files;/)[1].match(/\.[a-z]+/g).sort();
    assert.deepEqual(listed, fromHtml);
  });
});
