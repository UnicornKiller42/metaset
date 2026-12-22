// Patch 45 cuts at %2F, %5C and %3A because a file: URL escapes its
// separators. A plain path (a PDF Launch action's /F, a DDE topic, a field
// code, C:\... or \\server\share\...) escapes nothing: a '%' there is part
// of the name, so "50%2F50.xlsx" is a file name and must stay whole.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { shortTarget } from '../src/local-paths.js';

test('a plain path keeps a literal %2F, %5C or %3A in its file name', () => {
  assert.equal(shortTarget('C:\\Users\\jdoe\\Q3 50%2F50.xlsx', false), 'Q3 50%2F50.xlsx');
  assert.equal(shortTarget('\\\\srv\\share\\jdoe\\a%5Cb.docx'), 'a%5Cb.docx');
  assert.equal(shortTarget('C:\\x\\Book%3A1.xlsx!Sheet1!A1:B2'), 'Book%3A1.xlsx!Sheet1!A1:B2');
});

test('a file: URL still cuts at its escaped separators', () => {
  assert.equal(shortTarget('file:///C:/Users/jdoe/Q3%2F50.xlsx'), '50.xlsx');
  assert.equal(shortTarget('FILE:///%5C%5Csrv%5Cshare%5Cx.xlsx'), 'x.xlsx');
});
