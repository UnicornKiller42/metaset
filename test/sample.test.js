// The "Try a sample" file, values that only an earlier revision holds, and
// the service worker's precache list.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync, readdirSync } from 'node:fs';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, olderNote } from '../src/ui-formats.js';
import { checkGone } from '../src/verify.js';
import * as m from '../src/ui-model.js';
import { makeSamplePdf, SAMPLE } from '../scripts/make-sample.mjs';
import { FIXTURES } from './fixtures.js';
import { pdfjsRead } from './helpers.js';

const root = new URL('../', import.meta.url);
const sampleBytes = () => new Uint8Array(readFileSync(new URL('examples/jane-doe-cv.pdf', root)));

describe('sample file', () => {
  test('examples/jane-doe-cv.pdf is what scripts/make-sample.mjs writes', () => {
    assert.deepEqual(Buffer.from(sampleBytes()), makeSamplePdf());
  });

  test('reads as Jane Doe from Chrome, with the draft author in an earlier revision', () => {
    const meta = readMetadata(sampleBytes());
    assert.equal(meta.revisions, 2);
    assert.equal(meta.info.Title, 'Jane Doe – CV');
    assert.equal(meta.info.Author, 'Jane Doe');
    assert.equal(meta.info.Creator, SAMPLE.creator);
    assert.equal(meta.info.Producer, 'Skia/PDF m142');
    assert.deepEqual(meta.older.map((o) => [o.key, o.raw]), [['Author', 'J. Doe (draft)'], ['ModDate', SAMPLE.created]]);
  });

  test('opens like a dropped file and says an earlier version is inside', async () => {
    const doc = await openFile('jane-doe-cv.pdf', sampleBytes());
    assert.equal(doc.kind, 'pdf');
    assert.equal(doc.notes.length, 1);
    assert.match(doc.notes[0], /Author “J\. Doe \(draft\)” and an older date/);
  });

  test('pdf.js opens it and reads the page', async () => {
    const r = await pdfjsRead(sampleBytes());
    assert.equal(r.pages, 1);
    assert.match(r.text[0], /Senior product designer/);
    assert.equal(r.info.Author, 'Jane Doe');
  });

  test('after a save the read-back check looks for the draft author and finds it gone', () => {
    const bytes = sampleBytes();
    const before = readMetadata(bytes);
    const fields = m.fieldList('pdf', before.info);
    const out = writeMetadata(bytes, { info: { Producer: 'macOS Version 15.5 (Build 24F74) Quartz PDFContext' } });
    const after = readMetadata(out);
    assert.deepEqual(after.older, []);
    const items = m.oldValuesToCheck(fields, before.raw, after.info, Object.entries(before.xmpFields), before.older);
    const draft = items.find((i) => i.older && !i.date);
    assert.equal(draft.shown, 'J. Doe (draft)');
    assert.equal(draft.label, 'Author, earlier version');
    for (const r of checkGone(out, items.flatMap((i) => i.terms))) assert.deepEqual(r.found, [], r.value);
  });
});

describe('values only an earlier revision holds', () => {
  test('the incremental fixture: the first revision\'s author and producer', () => {
    const meta = readMetadata(FIXTURES.incremental.pdf());
    assert.deepEqual(meta.older.map((o) => [o.key, o.value]), [['Author', 'Bob Firstrevision'], ['Producer', 'Ancient Producer 0.9']]);
  });

  test('a file with one revision has none, and neither does a rewrite', () => {
    assert.deepEqual(readMetadata(FIXTURES.basic.pdf()).older, []);
    const out = writeMetadata(FIXTURES.incremental.pdf(), { info: {} });
    assert.deepEqual(readMetadata(out).older, []);
  });

  test('the note lists names first, then counts the rest', () => {
    assert.equal(olderNote([]), null);
    const note = olderNote([
      { key: 'Author', value: 'A' }, { key: 'Producer', value: 'B' }, { key: 'Creator', value: 'C' },
      { key: 'Title', value: 'D' }, { key: 'CreationDate', value: '2020-01-01T00:00:00Z' }, { key: 'ModDate', value: '2020-01-02T00:00:00Z' },
    ]);
    assert.match(note, /Author “A”, PDF made by “B”, Made with “C”, 1 more and older dates\./);
  });
});

describe('service worker', () => {
  const sw = readFileSync(new URL('sw.js', root), 'utf8');
  const list = [...sw.slice(sw.indexOf('const PRECACHE'), sw.indexOf('];')).matchAll(/'([^']+)'/g)].map((x) => x[1]);

  test('every precached file exists', () => {
    for (const p of list) if (p !== './') assert.ok(existsSync(new URL(p, root)), p);
  });

  test('every app module and the sample are precached', () => {
    for (const f of readdirSync(new URL('src/', root))) if (f.endsWith('.js')) assert.ok(list.includes(`src/${f}`), f);
    assert.ok(list.includes('examples/jane-doe-cv.pdf'));
  });

  test('answers from the network first', () => {
    assert.match(sw, /cache: 'no-cache'/);
    assert.match(sw, /skipWaiting\(\)/);
    assert.match(sw, /clients\.claim\(\)/);
  });
});
