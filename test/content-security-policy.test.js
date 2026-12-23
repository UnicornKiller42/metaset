// The page's Content-Security-Policy allowed data: and blob: images and
// blob: connections, though nothing on the page loads an image from either
// and the only fetch is the same-origin sample file. A saved copy is offered
// through a blob: URL on a download link, which is a navigation that neither
// img-src nor connect-src governs. These tests pin each directive and read
// the page's code for what it loads, so a source the code does not use, or a
// load the policy would block, fails here.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';

const read = (p) => readFileSync(new URL(`../${p}`, import.meta.url), 'utf8');
const html = read('index.html');
const css = read('style.css');
const manifest = JSON.parse(read('manifest.webmanifest'));
const sw = read('sw.js');
const srcFiles = readdirSync(new URL('../src/', import.meta.url)).filter((f) => f.endsWith('.js')).sort();
const src = Object.fromEntries(srcFiles.map((f) => [f, read(`src/${f}`)]));
const allSrc = Object.values(src).join('\n');

const policy = () => {
  const m = html.match(/<meta http-equiv="Content-Security-Policy" content="([^"]*)">/);
  assert.ok(m, 'no Content-Security-Policy meta in index.html');
  return Object.fromEntries(m[1].split(';').map((d) => d.trim()).filter(Boolean)
    .map((d) => { const [name, ...sources] = d.split(/\s+/); return [name, sources]; }));
};

// A same-origin relative path: no scheme, no protocol-relative start.
const relative = (u) => !/^[a-z][a-z0-9+.-]*:/i.test(u) && !u.startsWith('//');

describe('the Content-Security-Policy', () => {
  test('is exactly what the page needs', () => {
    assert.deepEqual(policy(), {
      'default-src': ["'self'"],
      'script-src': ["'self'"],
      'style-src': ["'self'"],
      'img-src': ["'self'"],
      'connect-src': ["'self'"],
      'worker-src': ["'self'"],
      'object-src': ["'none'"],
      'base-uri': ["'none'"],
      'form-action': ["'none'"],
    });
  });

  test('allows no source but the page itself in any fetch directive', () => {
    for (const [name, sources] of Object.entries(policy())) {
      if (!name.endsWith('-src')) continue;
      for (const s of sources) assert.ok(s === "'self'" || s === "'none'", `${name} allows ${s}`);
    }
  });

  test('the page has no inline script or style for script-src and style-src to allow', () => {
    assert.doesNotMatch(html, /<script(?![^>]*\ssrc=)[^>]*>/);
    assert.doesNotMatch(html, /<style[\s>]/);
    assert.doesNotMatch(html, /\sstyle="/);
    assert.doesNotMatch(html, /\son[a-z]+="/);
  });

  test('every script, style sheet, icon and manifest comes from the page itself', () => {
    const refs = [...html.matchAll(/<(?:script|link)\b[^>]*\s(?:src|href)="([^"]*)"/g)].map((m) => m[1]);
    assert.ok(refs.length >= 5);
    for (const r of refs) assert.ok(relative(r), r);
    for (const i of manifest.icons) assert.ok(relative(i.src), i.src);
    assert.match(manifest.start_url, /^\.\//);
  });

  test('nothing loads an image, from data:, blob: or anywhere else', () => {
    assert.doesNotMatch(html, /<(img|picture|source|video|audio|iframe|frame|object|embed|image)\b/i);
    assert.doesNotMatch(css, /url\(/i);
    assert.doesNotMatch(css, /@import/i);
    for (const [f, code] of Object.entries(src)) {
      assert.doesNotMatch(code, /['"`(]\s*(data|blob):/, f);
      assert.doesNotMatch(code, /new (Image|Audio)\(|(?<!this)\.src\s*=[^=]|setAttribute\(\s*['"](src|srcset|poster|data)['"]|srcdoc|innerHTML|insertAdjacentHTML|backgroundImage/, f);
    }
  });

  test('the page builds no element that loads something', () => {
    const tags = new Set([...src['app.js'].matchAll(/\bh\('([a-z0-9]+)'/g)].map((m) => m[1]));
    assert.ok(tags.size > 5);
    for (const t of ['img', 'picture', 'source', 'video', 'audio', 'track', 'iframe', 'frame', 'object', 'embed', 'script', 'link', 'style', 'image', 'use']) {
      assert.ok(!tags.has(t), `h('${t}') in src/app.js`);
    }
    assert.doesNotMatch(allSrc, /createElement(NS)?\(\s*[^)]*['"](img|iframe|script|link|object|embed|image)['"]/);
    assert.doesNotMatch(allSrc, /type:\s*'image'/);
  });

  test('the only blob: URL is the download link for a saved copy', () => {
    const calls = [...allSrc.matchAll(/URL\.createObjectURL\(/g)];
    assert.equal(calls.length, 1);
    const body = src['app.js'].slice(src['app.js'].indexOf('function download('), src['app.js'].indexOf('\n}\n', src['app.js'].indexOf('function download(')));
    assert.match(body, /const url = URL\.createObjectURL\(/);
    // The URL goes on an <a download> and is revoked, and nowhere else.
    const uses = [...body.matchAll(/\burl\b/g)].length;
    assert.equal(uses, 3);
    assert.match(body, /h\('a', \{ href: url, download: name \}\)/);
    assert.match(body, /URL\.revokeObjectURL\(url\)/);
  });

  test('the only fetch is the same-origin sample file, so connect-src needs no blob:', () => {
    assert.doesNotMatch(allSrc, /XMLHttpRequest|WebSocket|EventSource|sendBeacon|new Request\(/);
    const fetches = [...allSrc.matchAll(/\bfetch\(([^)]*)\)/g)].map((m) => m[1]);
    assert.deepEqual(fetches, ['s.url']);
    const urls = [...src['app.js'].matchAll(/url: '([^']*)'/g)].map((m) => m[1]);
    assert.deepEqual(urls, ['examples/jane-doe-cv.pdf', 'examples/jane-doe-cover-letter.docx']);
    for (const u of urls) {
      assert.ok(relative(u), u);
      assert.ok(sw.includes(`'${u}'`), `${u} is not precached`);
    }
  });

  test('scripts and the service worker load from the page itself', () => {
    assert.doesNotMatch(allSrc, /new (Shared)?Worker\(|importScripts|GlobalWorkerOptions/);
    const imports = [...allSrc.matchAll(/\bimport\(([^)]*)\)/g)].map((m) => m[1]);
    assert.ok(imports.length > 0);
    for (const i of imports) assert.match(i, /^'\.\/[a-z-]+\.js'$/);
    for (const i of imports) assert.ok(srcFiles.includes(i.slice(3, -1)), i);
    const reg = [...allSrc.matchAll(/serviceWorker\.register\('([^']*)'/g)].map((m) => m[1]);
    assert.deepEqual(reg, ['sw.js']);
    // The PDF.js copy in vendor/ is for the tests only; the page never loads it.
    assert.doesNotMatch(html + allSrc, /vendor\//);
  });
});
