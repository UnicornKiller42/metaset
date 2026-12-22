// Dropping several files at once: metaset opens one file at a time, so it
// opens the first and says the others were not opened. app.js runs only in
// a browser, so the drop code is taken from its source and run here with
// stand-ins.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function load(opens = true) {
  const opened = [];
  const messages = [];
  const openBlob = async (f) => { opened.push(f.name); messages.push(['', false]); return opens; };
  // The file name comes as its own element (a bdi); joined back as text here.
  const h = (tag, { text }) => ({ tag, text });
  const openDropped = new Function('openBlob', 'showMessage', 'h', `${fn('async function openDropped(')}\nreturn openDropped;`)(
    openBlob, (text, soft = false) => messages.push([[text].flat().map((c) => c.text ?? c).join(''), soft]), h,
  );
  return { openDropped, opened, messages };
}

describe('dropping several files', () => {
  test('one file opens with no message', async () => {
    const { openDropped, opened, messages } = load();
    await openDropped([{ name: 'cv.pdf' }]);
    assert.deepEqual(opened, ['cv.pdf']);
    assert.deepEqual(messages.filter(([t]) => t), []);
  });

  test('the first of several opens, and a note says the others did not', async () => {
    const { openDropped, opened, messages } = load();
    await openDropped([{ name: 'cv.pdf' }, { name: 'letter.docx' }, { name: 'notes.odt' }]);
    assert.deepEqual(opened, ['cv.pdf']);
    const shown = messages.filter(([t]) => t);
    assert.equal(shown.length, 1);
    assert.match(shown[0][0], /one file at a time/);
    assert.match(shown[0][0], /“cv\.pdf”/);
    assert.match(shown[0][0], /the other 2/);
    assert.equal(shown[0][1], true, 'a soft note, not an error');
  });

  test('two files say "the other one"', async () => {
    const { openDropped, messages } = load();
    await openDropped([{ name: 'cv.pdf' }, { name: 'letter.docx' }]);
    assert.match(messages.filter(([t]) => t)[0][0], /the other one/);
  });

  test('a first file that does not open keeps its own error', async () => {
    const { openDropped, messages } = load(false);
    await openDropped([{ name: 'old.doc' }, { name: 'letter.docx' }]);
    assert.deepEqual(messages.filter(([t]) => t), []);
  });

  test('nothing dropped opens nothing', async () => {
    const { openDropped, opened } = load();
    await openDropped([]);
    assert.deepEqual(opened, []);
  });
});

test('the page drop uses it', () => {
  assert.match(fn('function init('), /openDropped\(e\.dataTransfer\.files/);
});
