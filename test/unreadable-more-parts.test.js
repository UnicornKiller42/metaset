// The unreadable-part note names the first three parts metaset couldn't
// read and counts the rest: "and one more part" for one, "and 2 more
// parts" for more.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { hiddenNotes } from '../src/ui-formats.js';

const unreadable = (parts) => parts.map((p) => ({ type: 'unreadable-part', message: `could not read ${p}`, parts: [p] }));
const noteFor = (parts) => hiddenNotes(unreadable(parts)).find((n) => n.type === 'unreadable-part').text;

describe('counting the unreadable parts past the first three', () => {
  test('one more part', () => {
    const text = noteFor(['word/footnotes.xml', 'word/header1.xml', 'xl/worksheets/sheet1.xml', 'customXml/item9.xml']);
    assert.match(text, /^metaset couldn't read the footnotes, a header or footer, a worksheet and one more part, so it can't tell whether those parts name anyone\./);
    assert.doesNotMatch(text, /1 more parts/);
  });

  test('two more parts', () => {
    const text = noteFor(['word/footnotes.xml', 'word/header1.xml', 'xl/worksheets/sheet1.xml', 'customXml/item8.xml', 'customXml/item9.xml']);
    assert.match(text, /^metaset couldn't read the footnotes, a header or footer, a worksheet and 2 more parts, so it can't tell whether those parts name anyone\./);
  });

  test('three parts are all named', () => {
    const text = noteFor(['word/footnotes.xml', 'word/header1.xml', 'xl/worksheets/sheet1.xml']);
    assert.match(text, /^metaset couldn't read the footnotes, a header or footer and a worksheet, so/);
  });
});
