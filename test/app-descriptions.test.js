// Every short description of what metaset opens should name the same kinds
// of file as the README. The manifest's description, which an installed app
// shows, said "a PDF or Office file" and left out OpenDocument.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const read = (p) => readFileSync(new URL(`../${p}`, import.meta.url), 'utf8');
const manifest = JSON.parse(read('manifest.webmanifest'));
const html = read('index.html');
const readme = read('README.md');
const sw = read('sw.js');

const pick = (re) => {
  const m = html.match(re);
  assert.ok(m, `${re} not found in index.html`);
  return m[1];
};

const descriptions = {
  'manifest description': manifest.description,
  'meta description': pick(/<meta name="description" content="([^"]*)">/),
  'page intro': pick(/<p class="lede">([^<]*)<\/p>/),
  'drop-zone text': pick(/<span class="dropzone-sub"[^>]*>([^<]*)<\/span>/),
  'README first paragraph': readme.split('\n').find((l) => l.startsWith('**')),
};

describe('short descriptions of what metaset opens', () => {
  for (const [where, text] of Object.entries(descriptions)) {
    test(`the ${where} names PDF, Office and OpenDocument files`, () => {
      assert.match(text, /\bPDF\b/);
      assert.match(text, /\bOffice\b|\bWord, Excel(,| or) PowerPoint\b/);
      assert.match(text, /\bOpenDocument\b/);
    });
  }

  test('any file_handlers or share_target accept list takes OpenDocument files', () => {
    const lists = [
      ...(manifest.file_handlers || []).map((f) => JSON.stringify(f.accept)),
      ...[manifest.share_target?.params?.files].flat().filter(Boolean).map((f) => JSON.stringify(f.accept)),
    ];
    for (const l of lists) for (const ext of ['.odt', '.ods', '.odp', '.odg']) assert.ok(l.includes(ext), `${ext} missing in ${l}`);
  });

  test('under a new cache version', () => {
    assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 181);
  });
});
