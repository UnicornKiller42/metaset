// Hebrew and Arabic names and values on the page. The file name heading and
// the save-as box took the page's left-to-right direction, so a name such as
// "דוח שנתי סופי מאוד ארוך.docx" showed its ".docx" on the wrong side. Values
// in the sheets did the same, and two right-to-left old values in the
// check's sentence swapped places. Each now takes its direction from its own
// text. app.js runs only in a browser, so its code is taken from the source
// and run here with stand-ins.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { olderNoteParts } from '../src/ui-formats.js';
import { showControls } from '../src/ui-model.js';

const root = new URL('../', import.meta.url);
const src = readFileSync(new URL('src/app.js', root), 'utf8');
const html = readFileSync(new URL('index.html', root), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function h(tag, attrs = {}) {
  const e = { tag, attrs: {}, textContent: '', children: [], append: (...c) => { e.children.push(...c); } };
  for (const [k, v] of Object.entries(attrs)) if (k === 'text') e.textContent = showControls(v); else e.attrs[k] = v;
  return e;
}

test('the file name heading and the save-as box take their direction from the name', () => {
  assert.match(html, /<h1 class="file-name" id="file-name" dir="auto"><\/h1>/);
  assert.match(html, /<input type="text" id="out-name" dir="auto"/);
});

test('a value in the sheets takes its direction from its own text', () => {
  const valueView = new Function('h', `${fn('function valueView(')}\nreturn valueView;`)(h);
  const [span] = valueView({ key: 'creator', type: 'text' }, 'דוד כהן (משאבי אנוש)');
  assert.equal(span.attrs.dir, 'auto');
  assert.equal(span.textContent, 'דוד כהן (משאבי אנוש)');
  assert.equal(valueView({ key: 'creator', type: 'text' }, '')[0].attrs.dir, undefined);
});

test('each old value in the earlier-version note keeps its own direction', () => {
  const noteWithOldValues = new Function('h', 'model', 'olderNoteParts', `${fn('function noteWithOldValues(')}\nreturn noteWithOldValues;`)(h, { showControls }, olderNoteParts);
  const p = noteWithOldValues([{ key: 'Author', value: 'محمد علي' }, { key: 'Title', value: 'דוח שנתי' }]);
  const marks = p.children.filter((c) => typeof c !== 'string' && c.attrs.class === 'old');
  assert.deepEqual(marks.map((m) => [m.textContent, m.attrs.dir]), [['محمد علي', 'auto'], ['דוח שנתי', 'auto']]);
});

test('the boxes for new values, the checked values and the earlier values in the check line are isolated', () => {
  assert.match(fn('function textInput('), /type: 'text', id, dir: 'auto',/);
  const verify = fn('function verify(');
  assert.match(verify, /h\('span', \{ class: 'still', dir: 'auto', text: shownOld\(i\) \}\)/);
  assert.match(verify, /h\('s', \{ dir: 'auto', text: shownOld\(i\) \}\)/);
  assert.match(verify, /h\('bdi', \{ text: i\.shown \}\)/);
  assert.doesNotMatch(verify, /“\$\{i\.shown\}”/);
});

test('under a new cache version', () => {
  const sw = readFileSync(new URL('sw.js', root), 'utf8');
  assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 182);
});
