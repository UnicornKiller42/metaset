// The "Try the sample cover letter" file: made by scripts/make-sample.mjs with
// made-up data only, opened like a dropped file, precached by the service
// worker, and still a valid .docx (unzip, and textutil on macOS) before and
// after a save with the Word preset.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync, mkdtempSync, writeFileSync, rmSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { checkGone } from '../src/verify.js';
import { readZip } from '../src/zip.js';
import { readOfficeMetadata, packageTexts } from '../src/office.js';
import { resolvePreset } from '../src/presets.js';
import * as m from '../src/ui-model.js';
import { makeSampleDocx, SAMPLE_DOCX, PHOTO } from '../scripts/make-sample.mjs';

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

async function savedRemovingAll() {
  const doc = await openFile('jane-doe-cover-letter.docx', sampleBytes());
  return doc.write({ removeAll: true, info: {} });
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
    assert.equal(doc.notes.length, 3);
    assert.match(doc.notes[0], /^Comments in this file name the people who wrote them: Jane Doe\./);
  });

  test('the photo carries camera data and the portfolio link points to Jane\'s computer; both notes show', async () => {
    const meta = readOfficeMetadata(sampleBytes());
    const w = Object.fromEntries(meta.warnings.map((x) => [x.type, x]));
    assert.deepEqual(w['image-camera-data'].parts, ['word/media/image1.jpeg']);
    assert.deepEqual(w['image-camera-data'].kinds, ['EXIF']);
    assert.deepEqual(w['local-file-links'].targets, ['C:/Users/jdoe/Documents/portfolio.pdf']);
    const doc = await openFile('jane-doe-cover-letter.docx', sampleBytes());
    const notes = Object.fromEntries(doc.hidden.map((n) => [n.type, n.text]));
    assert.match(notes['local-file-links'], /^A link in this document points to a file on the computer it was made on, such as /);
    assert.ok(notes['local-file-links'].includes(`such as ${w['local-file-links'].targets[0]},`));
    assert.match(notes['image-camera-data'], /^A picture in this document carries camera data inside the picture file/);
    for (const n of doc.notes) assert.doesNotMatch(n, /safe/i);
    for (const r of checkGone(sampleBytes(), [PHOTO.make, PHOTO.serial, PHOTO.software, 'jdoe'])) assert.notDeepEqual(r.found, [], r.value);
  });

  test('"Remove everything" leaves out the camera data, shortens the link and keeps the comment and the photo', async () => {
    const doc = await openFile('jane-doe-cover-letter.docx', sampleBytes());
    const out = await savedRemovingAll();
    const after = doc.reread(out);
    assert.deepEqual(after.hidden.map((n) => n.type), ['comment-authors']);
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['folder paths of linked files', 'camera data in images']);
    const values = [PHOTO.make, PHOTO.model, PHOTO.serial, PHOTO.software, PHOTO.taken, 'jdoe', 'C:/Users'];
    for (const r of checkGone(out, values)) assert.deepEqual(r.found, [], r.value);
    const zip = readZip(out);
    const rels = new TextDecoder().decode(zip.entries.find((e) => e.name === 'word/_rels/document.xml.rels').read());
    assert.match(rels, /Target="portfolio\.pdf" TargetMode="External"/);
    const photo = zip.entries.find((e) => e.name === 'word/media/image1.jpeg').read();
    assert.deepEqual([...photo.subarray(0, 2)], [0xff, 0xd8]);
    assert.ok(photo.length > 100);
  });

  test('its dates have seconds, so picking Word visibly changes them', () => {
    assert.match(SAMPLE_DOCX.created, /:[1-5]\dZ$/);
    assert.match(SAMPLE_DOCX.modified, /:[1-5]\dZ$/);
  });

  test('unzip finds no errors, before and after a save with the Word preset', { skip: !HAVE_UNZIP && 'unzip missing' }, async () => {
    for (const bytes of [sampleBytes(), await savedWithWord(), await savedRemovingAll()]) {
      assert.match(withTemp(bytes, (f) => execFileSync('unzip', ['-t', f], { encoding: 'utf8' })), /No errors detected/);
    }
  });

  test('textutil reads the letter, before and after a save with the Word preset', { skip: !HAVE_TEXTUTIL && '/usr/bin/textutil missing' }, async () => {
    for (const bytes of [sampleBytes(), await savedWithWord(), await savedRemovingAll()]) {
      const text = withTemp(bytes, (f) => execFileSync('/usr/bin/textutil', ['-convert', 'txt', '-stdout', f], { encoding: 'utf8' }));
      assert.match(text, /Dear hiring team,/);
      assert.match(text, /booking tools used by 40,000 people a week/);
      assert.match(text, /My portfolio is attached as portfolio\.pdf\./);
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
    assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 182);
  });

  test('a second button opens it', () => {
    assert.match(html, /<button type="button" class="btn btn-line" id="try-sample-docx">Try the sample cover letter<\/button>/);
    assert.match(app, /\$\('try-sample-docx'\)\.addEventListener\('click', \(\) => openSample\('docx'\)\)/);
    assert.ok(app.includes(`url: '${NAME}'`));
  });
});
