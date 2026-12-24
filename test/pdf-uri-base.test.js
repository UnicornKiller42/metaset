// A PDF's base URL for links: the catalog's /URI dictionary has a /Base
// (Acrobat's "Base URL" setting) that relative URI links resolve against.
// A file: base names a folder on the author's computer, often with the
// user's name in it. readMetadata reports it with the local links, and
// "Remove everything" leaves it out, as it does a Launch action's start
// folder: a base is a folder, with no file name to keep. Web bases stay,
// as web links do.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { removeAllDoes } from '../src/local-paths.js';
import { makePdf, pages } from './helpers.js';

const BASE = 'file:///C:/Users/qmarlowe/Reports/';
const hex = (t) => `<${Buffer.from(t, 'latin1').toString('hex')}>`;

// uri: the catalog's /URI value; link: the URI of the page's one link;
// extra: more objects; update: objects of a second revision.
function basePdf({ uri = `<< /Base (${BASE}) >>`, link = '(appendix.pdf)', extra = [], update = null } = {}) {
  const ps = pages(['Base']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [20 0 R]')] : [n, b]));
  const revisions = [{
    objects: [
      [1, `<< /Type /Catalog /Pages 2 0 R /URI ${uri} >>`],
      ...ps,
      [20, `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI ${link} >> >>`],
      ...extra,
    ],
    trailer: '/Root 1 0 R',
  }];
  if (update) revisions.push({ objects: update, trailer: '/Root 1 0 R' });
  return makePdf(revisions);
}

const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');
const text = (b) => Buffer.from(b).toString('latin1');

describe('a local base URL for links in a PDF', () => {
  test('is reported with the local links', () => {
    const w = find(basePdf());
    assert.ok(w, 'a local-file-links warning');
    assert.equal(w.count, 1);
    assert.equal(w.bases, 1);
    assert.deepEqual(w.targets, ['C:/Users/qmarlowe/Reports/']);
    assert.equal(w.message, 'The base URL of the links points to a folder on the computer this was made on (C:/Users/qmarlowe/Reports/); "Remove everything" leaves out the base URL.');
  });

  test('is not reported when it is a name, which the writer leaves', () => {
    const pdf = basePdf({ uri: '<< /Base /file:#2F#2F#2FC:#2FUsers#2Fqmarlowe#2F >>' });
    assert.equal(find(pdf), undefined);
    assert.equal(find(writeMetadata(pdf, { removeAll: true })), undefined);
  });

  test('is counted apart from the links', () => {
    const w = find(basePdf({ link: '(file:///C:/Users/qmarlowe/Reports/appendix.pdf)' }));
    assert.equal(w.count, 2);
    assert.equal(w.message, '1 link points to a file and the base URL of the links points to a folder on the computer this was made on (C:/Users/qmarlowe/Reports/, C:/Users/qmarlowe/Reports/appendix.pdf); "Remove everything" shortens it to the file name and leaves out the base URL.');
  });

  test('"Remove everything" leaves it out and keeps the relative link', () => {
    const out = writeMetadata(basePdf({ link: '(file:///C:/Users/qmarlowe/Reports/appendix.pdf)' }), { removeAll: true });
    assert.doesNotMatch(text(out), /qmarlowe|\/Base\b/);
    assert.match(text(out), /\/URI \(appendix\.pdf\)/);
    assert.equal(find(out), undefined);
  });

  for (const [name, uri, extra] of [
    ['a hex string', `<< /Base ${hex(BASE)} >>`, []],
    ['escaped parentheses', '<< /Base (file:///C:/Users/qmarlowe/Q\\(3\\)/) >>', []],
    ['a UTF-16 string', `<< /Base <feff${Buffer.from(BASE, 'utf16le').swap16().toString('hex')}> >>`, []],
    ['an indirect /URI dictionary', '30 0 R', [[30, `<< /Base (${BASE}) >>`]]],
    ['an indirect /Base', '<< /Base 31 0 R >>', [[31, `(${BASE})`]]],
  ]) {
    test(`in ${name} is reported and left out`, () => {
      const pdf = basePdf({ uri, extra });
      assert.equal(find(pdf)?.bases, 1);
      const out = writeMetadata(pdf, { removeAll: true });
      assert.doesNotMatch(text(out), /qmarlowe|\/Base\b/);
      assert.match(text(out), /\/URI \(appendix\.pdf\)/);
      assert.equal(find(out), undefined);
    });
  }

  test('an incremental update counts as it is now', () => {
    const toWeb = basePdf({ update: [[1, '<< /Type /Catalog /Pages 2 0 R /URI << /Base (https://example.com/Users/) >> >>']] });
    assert.equal(find(toWeb), undefined);
    const webOut = text(writeMetadata(toWeb, { removeAll: true }));
    assert.doesNotMatch(webOut, /qmarlowe/);
    assert.match(webOut, /\/Base \(https:\/\/example\.com\/Users\/\)/);

    const toLocal = basePdf({ uri: '<< /Base (https://example.com/Users/) >>', update: [[1, `<< /Type /Catalog /Pages 2 0 R /URI << /Base (${BASE}) >> >>`]] });
    assert.equal(find(toLocal)?.bases, 1);
    assert.doesNotMatch(text(writeMetadata(toLocal, { removeAll: true })), /qmarlowe|\/Base\b/);
  });

  test('a web base stays and is not reported', () => {
    const pdf = basePdf({ uri: '<< /Base (https://example.com/reports/) >>' });
    assert.equal(find(pdf), undefined);
    assert.match(text(writeMetadata(pdf, { removeAll: true })), /\/Base \(https:\/\/example\.com\/reports\/\)/);
  });

  test('other saves keep it', () => {
    const out = writeMetadata(basePdf(), { info: { Title: 'Base' } });
    assert.match(text(out), /qmarlowe/);
    assert.equal(find(out).bases, 1);
  });

  test('the UI names it, and the new copy no longer has it', async () => {
    const doc = await openFile('base.pdf', basePdf());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^The base URL of the links in this document points to a folder on the computer it was made on, such as /);
    assert.match(note.text, /“Remove everything” leaves out the base URL\.$/);
    const after = doc.reread(doc.write({ removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['folder paths of linked files']);
  });

  test('the wording after "Remove everything"', () => {
    assert.equal(removeAllDoes(1, [], 0, undefined, 1), 'leaves out the base URL');
    assert.equal(removeAllDoes(3, ['dot', 'file'], 0, undefined, 1), 'shortens them to the file name or to ".", the folder the document is in, and leaves out the base URL');
    assert.equal(removeAllDoes(3, ['file'], 1, undefined, 1), 'shortens them to the file name and leaves out the folder a linked program starts in and the base URL');
    assert.equal(removeAllDoes(2, [], 1, undefined, 1), 'leaves out the folder a linked program starts in and the base URL');
  });
});
