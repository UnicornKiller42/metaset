// The "Try a Word sample" file: made by scripts/make-sample.mjs with
// made-up data only, opened like a dropped file, precached by the service
// worker, and still a valid .docx (unzip, and textutil on macOS) before and
// after a save with the Word preset.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync, mkdtempSync, writeFileSync, rmSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openFile } from '../src/ui-formats.js';
import { readOfficeMetadata, packageTexts } from '../src/office.js';
import { resolvePreset } from '../src/presets.js';
import * as m from '../src/ui-model.js';
import { makeSampleDocx, SAMPLE_DOCX } from '../scripts/make-sample.mjs';

const root = new URL('../', import.meta.url);
const NAME = 'examples/jane-doe-cover-letter.docx';
const sampleBytes = () => new Uint8Array(readFileSync(new URL(NAME, root)));

const have = (cmd) => {
  try {
    execFileSync('/usr/bin/which', [cmd], { stdio: 'ignore' });
    return true;
  } catch {
    return false;
  }
};
const HAVE_UNZIP = have('unzip');
const HAVE_TEXTUTIL = existsSync('/usr/bin/textutil');

function withTemp(bytes, fn) {
  const dir = mkdtempSync(join(tmpdir(), 'metaset-sample-'));
  try {
    const file = join(dir, 'letter.docx');
    writeFileSync(file, bytes);
    return fn(file);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

async function savedWithWord() {
  const doc = await openFile('jane-doe-cover-letter.docx', sampleBytes());
  const fields = m.fieldList(doc.kind, doc.values);
  const initial = m.formFromValues(fields, doc.values, () => 60);
  const r = resolvePreset('word-m365-win', {}, 'docx');
  const form = m.formWithPreset(fields, initial, r, () => 60);
  return doc.write(m.changesForSave(fields, initial, form, { preset: r }));
}

describe('Word sample file', () => {
  test(`${NAME} is what scripts/make-sample.mjs writes`, () => {
    assert.deepEqual(Buffer.from(sampleBytes()), makeSampleDocx());
  });

  test('made-up people only: Jane Doe, saved last as "J. Doe (draft)", with a comment by Jane Doe', () => {
    const meta = readOfficeMetadata(sampleBytes());
    assert.equal(meta.kind, 'docx');
    assert.equal(meta.core.creator, 'Jane Doe');
    assert.equal(meta.core.lastModifiedBy, 'J. Doe (draft)');
    assert.equal(meta.core.title, 'Cover letter – Sample & Co.');
    assert.equal(meta.core.created, SAMPLE_DOCX.created);
    assert.equal(meta.app.Application, resolvePreset('libreoffice-writer', {}, 'docx').office.Application);
    assert.equal(meta.app.Company, 'Example Widgets Ltd.');
    const people = meta.warnings.find((w) => w.type === 'comment-authors');
    assert.deepEqual(people.names, ['Jane Doe']);
    assert.deepEqual(people.parts, ['word/comments.xml']);
    const text = packageTexts(sampleBytes()).map((p) => p.text).join('\n');
    assert.match(text, /jane\.doe@example\.com/);
    assert.doesNotMatch(text, /@(?!example\.com)[a-z0-9-]+\.[a-z]/i, 'only example.com addresses');
  });

  test('opens like a dropped file and shows the comment-author note', async () => {
    const doc = await openFile('jane-doe-cover-letter.docx', sampleBytes());
    assert.equal(doc.kind, 'docx');
    assert.equal(doc.notes.length, 1);
    assert.match(doc.notes[0], /^Comments in this file name the people who wrote them: Jane Doe\./);
  });

  test('its dates have seconds, so picking Word visibly changes them', () => {
    assert.match(SAMPLE_DOCX.created, /:[1-5]\dZ$/);
    assert.match(SAMPLE_DOCX.modified, /:[1-5]\dZ$/);
  });

  test('unzip finds no errors, before and after a save with the Word preset', { skip: !HAVE_UNZIP && 'unzip missing' }, async () => {
    for (const bytes of [sampleBytes(), await savedWithWord()]) {
      assert.match(withTemp(bytes, (f) => execFileSync('unzip', ['-t', f], { encoding: 'utf8' })), /No errors detected/);
    }
  });

  test('textutil reads the letter, before and after a save with the Word preset', { skip: !HAVE_TEXTUTIL && '/usr/bin/textutil missing' }, async () => {
    for (const bytes of [sampleBytes(), await savedWithWord()]) {
      const text = withTemp(bytes, (f) => execFileSync('/usr/bin/textutil', ['-convert', 'txt', '-stdout', f], { encoding: 'utf8' }));
      assert.match(text, /Dear hiring team,/);
      assert.match(text, /booking tools used by 40,000 people a week/);
    }
  });
});

describe('the Word sample in the app', () => {
  const sw = readFileSync(new URL('sw.js', root), 'utf8');
  const list = [...sw.slice(sw.indexOf('const PRECACHE'), sw.indexOf('];')).matchAll(/'([^']+)'/g)].map((x) => x[1]);
  const html = readFileSync(new URL('index.html', root), 'utf8');
  const app = readFileSync(new URL('src/app.js', root), 'utf8');

  test('precached, under a new cache version', () => {
    assert.ok(list.includes(NAME));
    assert.ok(list.includes('examples/jane-doe-cv.pdf'));
    assert.match(sw, /const CACHE_VERSION = 'v10';/);
  });

  test('a second button opens it', () => {
    assert.match(html, /<button type="button" class="btn btn-line" id="try-sample-docx">Try the sample cover letter<\/button>/);
    assert.match(app, /\$\('try-sample-docx'\)\.addEventListener\('click', \(\) => openSample\('docx'\)\)/);
    assert.ok(app.includes(`url: '${NAME}'`));
  });
});
