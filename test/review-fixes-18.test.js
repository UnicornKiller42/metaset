// A PDF literal string escapes ( ) and \ as \( \) \\ or in octal, and may
// write any byte in octal; a text string may also be PDFDocEncoding, as is
// or in hex. An old value written that way, in a part the stripper keeps,
// is still found.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { openFile } from '../src/ui-formats.js';
import { oldValuesToCheck, fieldList } from '../src/ui-model.js';
import { checkGone, findValue, textForms } from '../src/verify.js';
import { makePdf, pages } from './helpers.js';

const b = (s) => Buffer.from(s, 'latin1');

test('an old value with a backslash and parentheses, kept in another dictionary, is found', async () => {
  const lit = '(C:\\\\Temp\\\\Smith \\(UK\\))';
  const bytes = makePdf([{
    objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Kept 11 0 R >>'], ...pages(['hi']), [11, `<< /Note ${lit} >>`], [10, `<< /Author ${lit} >>`]],
    trailer: '/Root 1 0 R /Info 10 0 R',
  }]);
  const doc = await openFile('a.pdf', bytes);
  const out = await doc.write({ info: { Author: 'Someone Else' } });
  const items = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older);
  const terms = items.flatMap((i) => i.terms);
  assert.ok(terms.includes('C:\\Temp\\Smith (UK)'));
  assert.ok(Buffer.from(out).toString('latin1').includes(lit));
  const r = checkGone(out, terms).filter((x) => x.found.length);
  assert.deepEqual(r.map((x) => x.value), ['C:\\Temp\\Smith (UK)']);
});

test('literal, octal, PDFDocEncoding and UTF-16BE forms are found', () => {
  const cases = [
    ['C:\\Temp', '(C:\\\\Temp)'],
    ['Smith (UK)', '(Smith \\(UK\\))'],
    ['Smith (UK)', '(Smith (UK))'],
    ['Smith (UK)', '(Smith \\050UK\\051)'],
    ['M\u00fcller', '(M\\374ller)'],
    ['Ann\u2019s', '(Ann\x90s)'],
    ['Ann\u2019s', '(Ann\\220s)'],
    ['Ann\u2019s', '<416e6e9073>'],
    ['Ann\u2019s', '<416E6E9073>'],
    ['Ab(c', '(\\376\\377\\000A\\000b\\000\\(\\000c)'],
    ['Ab(c', '(\xfe\xff\x00A\x00b\x00\\(\x00c)'],
    ['Ab(c', '<FEFF004100620028 0063>'.replace(' ', '')],
  ];
  for (const [value, s] of cases) {
    assert.ok(findValue(b(`<< /Author ${s} >>`), value).length, `${value} in ${s}`);
  }
});

test('short values get no escape forms, and the forms stay few', () => {
  assert.deepEqual(textForms('(a').filter((f) => f.includes('\\')), []);
  assert.deepEqual(checkGone(b('<< /A (\\(a) >>'), ['(a'])[0].found, []);
  const forms = textForms('C:\\Temp (\u00e9t\u00e9) \u2019');
  assert.ok(forms.length <= 40, `${forms.length} forms`);
});
