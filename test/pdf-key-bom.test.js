// Info key names are read as UTF-8 (keyText), but the decoder took a
// leading byte order mark (EF BB BF) off, so a key /#EF#BB#BFTitle showed
// as Title: its value hid the file's real title, and removing the title
// left it in the copy, where it showed as the title again. A name with a
// byte order mark now keeps it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { makePdf } from './helpers.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';

const BASE = [
  [1, '<< /Type /Catalog /Pages 2 0 R >>'],
  [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
  [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] >>'],
];
const pdf = (info) => makePdf([{ objects: [...BASE, [5, `<< ${info} >>`]], trailer: '/Root 1 0 R /Info 5 0 R' }]);

test('a key that starts with a byte order mark does not show as the key without it', () => {
  const src = pdf('/Title (Real) /#EF#BB#BFTitle (Hidden)');
  const m = readMetadata(src);
  assert.equal(m.info.Title, 'Real');
  assert.equal(m.info['﻿Title'], 'Hidden');
  const out = writeMetadata(src, { info: { Title: null } });
  assert.equal(readMetadata(out).info.Title, undefined);
  const gone = writeMetadata(src, { info: { '﻿Title': null } });
  assert.ok(!Buffer.from(gone).toString('latin1').includes('Hidden'));
});
