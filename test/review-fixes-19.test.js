// A writer that keeps every text string as UTF-16BE in a literal string may
// write the bytes outside printable ASCII in octal (\376\377\000S\000m...),
// whatever the value holds. An old value of plain ASCII written that way, in
// a part the stripper keeps, is still found.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { openFile } from '../src/ui-formats.js';
import { oldValuesToCheck, fieldList } from '../src/ui-model.js';
import { checkGone, findValue } from '../src/verify.js';
import { makePdf, pages } from './helpers.js';

const b = (s) => Buffer.from(s, 'latin1');

test('UTF-16BE with octal escapes is found, for plain ASCII and as metaset writes it', () => {
  const cases = [
    ['Smith', '(\\376\\377\\000S\\000m\\000i\\000t\\000h)'],
    ['Smith', '(\xfe\xff\\000S\\000m\\000i\\000t\\000h)'],
    ['M\u00fcller', '(\xfe\xff\\000M\\000\xfc\\000l\\000l\\000e\\000r)'],
  ];
  for (const [value, s] of cases) {
    assert.ok(findValue(b(`<< /Author ${s} >>`), value).length, `${value} in ${s}`);
  }
});

test('a plain ASCII old value kept as octal UTF-16BE in another dictionary is found', async () => {
  const lit = '(\\376\\377\\000A\\000n\\000n\\000 \\000L\\000e\\000e)';
  const bytes = makePdf([{
    objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Kept 11 0 R >>'], ...pages(['hi']), [11, `<< /Note ${lit} >>`], [10, `<< /Author ${lit} >>`]],
    trailer: '/Root 1 0 R /Info 10 0 R',
  }]);
  const doc = await openFile('a.pdf', bytes);
  const out = await doc.write({ info: { Author: 'Someone Else' } });
  const items = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older);
  const terms = items.flatMap((i) => i.terms);
  assert.ok(terms.includes('Ann Lee'));
  assert.ok(Buffer.from(out).toString('latin1').includes('\\000A\\000n\\000n\\000 \\000L'));
  const r = checkGone(out, terms).filter((x) => x.found.length);
  assert.deepEqual(r.map((x) => x.value), ['Ann Lee']);
});
