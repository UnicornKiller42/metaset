// The keys of the EmbeddedFiles name tree name the attached files too, and
// some apps make each key the whole path the file had on the author's
// computer, often the same path as its /UF and /F. metaset counts such a
// file once with the other links to local files, and "Remove everything"
// shortens the key to the file name. A name tree must stay sorted by key,
// with no key twice, so a tree with a shortened key is written again as one
// node, its keys in one sorted /Names array; a key that would repeat one
// already there gets " (2)", " (3)" and so on before its extension.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict } from '../src/objects.js';
import { decodeText } from '../src/text.js';
import { makePdf, pages, stream, assertAbsent, openPdf } from './helpers.js';

const hex = (t) => {
  const b = Buffer.alloc(t.length * 2);
  for (let i = 0; i < t.length; i++) b.writeUInt16BE(t.charCodeAt(i), i * 2);
  return `<feff${b.toString('hex')}>`;
};

const pdfOf = (catalog, objects, { annots = '' } = {}) => {
  const ps = pages(['Files']).map(([n, b]) => (n === 3 && annots ? [n, b.replace('/Type /Page', `/Type /Page /Annots [${annots}]`)] : [n, b]));
  return makePdf([{ objects: [[1, catalog], ...ps, ...objects, [21, stream('/Type /EmbeddedFile', 'a,b\n1,2\n')]], trailer: '/Root 1 0 R' }]);
};

// A Windows path key whose file has the same path as /F and /UF; a Mac path
// key whose file is named by its name alone (/UF in UTF-16); and a key that
// is a name.
function flatPdf() {
  return pdfOf('<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(/Users/janesvg/Desktop/scan.pdf) 22 0 R (C:\\\\Users\\\\jdoe\\\\Reports\\\\q3.xlsx) 20 0 R (notes.txt) 23 0 R] >> >> >>', [
    [20, '<< /Type /Filespec /F (C:\\\\Users\\\\jdoe\\\\Reports\\\\q3.xlsx) /UF (C:\\\\Users\\\\jdoe\\\\Reports\\\\q3.xlsx) /EF << /F 21 0 R >> >>'],
    [22, `<< /Type /Filespec /F (scan.pdf) /UF ${hex('scan.pdf')} /EF << /F 21 0 R >> >>`],
    [23, '<< /Type /Filespec /F (notes.txt) /UF (notes.txt) /EF << /F 21 0 R >> >>'],
  ]);
}

// The keys of the new copy's EmbeddedFiles name tree, as text, and its root.
function treeOf(bytes) {
  const doc = new PDFDocument(bytes);
  const root = doc.resolve(doc.resolve(doc.resolve(doc.trailer.get('Root')).get('Names')).get('EmbeddedFiles'));
  const names = doc.resolve(root.get('Names')) ?? [];
  return { doc, root, keys: names.filter((_, i) => i % 2 === 0).map((k) => doc.resolve(k)).filter((k) => k?.bytes).map((k) => decodeText(k.bytes)) };
}

async function attachmentKeys(bytes) {
  const doc = await openPdf(bytes);
  try {
    return [...(await doc.getAttachments()).keys()];
  } finally {
    await doc.loadingTask.destroy();
  }
}

const find = (pdf, type = 'local-file-links') => readMetadata(pdf).warnings.find((w) => w.type === type);

describe('paths in the keys of the EmbeddedFiles name tree', () => {
  test('are reported with the names of attached files, each file once', () => {
    const w = find(flatPdf());
    assert.equal(w.count, 2);
    assert.equal(w.attachmentNames, 2);
    assert.deepEqual(w.targets, ['/Users/janesvg/Desktop/scan.pdf', 'C:\\Users\\jdoe\\Reports\\q3.xlsx']);
    assert.match(w.message, /^2 attached files are named by their paths on the computer this was made on \(/);
  });

  test('"Remove everything" shortens them, keeps the tree sorted and the files listed', async () => {
    const out = writeMetadata(flatPdf(), { removeAll: true });
    assertAbsent(out, ['jdoe', 'janesvg', 'Reports', 'Desktop']);
    assert.deepEqual(treeOf(out).keys, ['notes.txt', 'q3.xlsx', 'scan.pdf']);
    assert.equal(find(out), undefined);
    assert.deepEqual(await attachmentKeys(out), ['notes.txt', 'q3.xlsx', 'scan.pdf']);
  });

  test('a key that would repeat another gets a number before its extension', async () => {
    const pdf = pdfOf('<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(C:\\\\Users\\\\jdoe\\\\a\\\\q3.xlsx) 20 0 R (C:\\\\Users\\\\jdoe\\\\b\\\\q3.xlsx) 22 0 R (q3.xlsx) 23 0 R] >> >> >>', [
      [20, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
      [22, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
      [23, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
    ]);
    assert.equal(find(pdf).count, 2);
    const out = writeMetadata(pdf, { removeAll: true });
    assertAbsent(out, ['jdoe']);
    assert.deepEqual(treeOf(out).keys, ['q3 (2).xlsx', 'q3 (3).xlsx', 'q3.xlsx']);
    assert.deepEqual((await attachmentKeys(out)).sort(), ['q3 (2).xlsx', 'q3 (3).xlsx', 'q3.xlsx']);
  });

  test('a tree with /Kids becomes one sorted node, without the old /Limits', async () => {
    const pdf = pdfOf('<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles 30 0 R >> >>', [
      [20, '<< /Type /Filespec /F (b.txt) /EF << /F 21 0 R >> >>'],
      [22, '<< /Type /Filespec /F (a.txt) /EF << /F 21 0 R >> >>'],
      [23, '<< /Type /Filespec /F (m.txt) /EF << /F 21 0 R >> >>'],
      [30, '<< /Kids [31 0 R 32 0 R] >>'],
      [31, '<< /Limits [(C:\\\\Users\\\\jdoe\\\\z\\\\b.txt) (C:\\\\Users\\\\jdoe\\\\z\\\\b.txt)] /Names [(C:\\\\Users\\\\jdoe\\\\z\\\\b.txt) 20 0 R] >>'],
      [32, '<< /Limits [(\\\\\\\\server\\\\share\\\\a.txt) (m.txt)] /Names [(\\\\\\\\server\\\\share\\\\a.txt) 22 0 R (m.txt) 23 0 R] >>'],
    ]);
    assert.equal(find(pdf).attachmentNames, 2);
    const out = writeMetadata(pdf, { removeAll: true });
    assertAbsent(out, ['jdoe', 'server']);
    const { root, keys } = treeOf(out);
    assert.deepEqual(keys, ['a.txt', 'b.txt', 'm.txt']);
    assert.equal(root.has('Kids'), false);
    assert.equal(root.has('Limits'), false);
    assert.deepEqual(await attachmentKeys(out), ['a.txt', 'b.txt', 'm.txt']);
  });

  test('a link to an attached file (GoToE) and the first file of a portfolio follow the new key', () => {
    const pdf = pdfOf('<< /Type /Catalog /Pages 2 0 R /Collection << /Type /Collection /D (C:\\\\Users\\\\jdoe\\\\q3.xlsx) >> /Names << /EmbeddedFiles << /Names [(C:\\\\Users\\\\jdoe\\\\q3.xlsx) 20 0 R (q3.xlsx) 22 0 R] >> >> >>', [
      [10, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /GoToE /D [0 /Fit] /T << /R /C /N (C:\\\\Users\\\\jdoe\\\\q3.xlsx) >> >> >>'],
      [20, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
      [22, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
    ], { annots: '10 0 R' });
    const out = writeMetadata(pdf, { removeAll: true });
    assertAbsent(out, ['jdoe']);
    const { doc } = treeOf(out);
    const catalog = doc.resolve(doc.trailer.get('Root'));
    const text = (v) => decodeText(doc.resolve(v).bytes);
    assert.equal(text(doc.resolve(catalog.get('Collection')).get('D')), 'q3 (2).xlsx');
    const page = doc.resolve(doc.resolve(doc.resolve(catalog.get('Pages')).get('Kids'))[0]);
    const link = doc.resolve(doc.resolve(page.get('Annots'))[0]);
    assert.equal(text(doc.resolve(doc.resolve(link.get('A')).get('T')).get('N')), 'q3 (2).xlsx');
  });

  test('many keys with the same file name are numbered in one pass, skipping numbers already there', () => {
    const n = 20000;
    const keys = Array.from({ length: n }, (_, i) => `(C:\\\\Users\\\\jdoe\\\\d${i}\\\\q3.xlsx) 20 0 R`);
    const pdf = pdfOf(`<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(q3.xlsx) 20 0 R (q3 (3).xlsx) 20 0 R ${keys.join(' ')}] >> >> >>`, [
      [20, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
    ]);
    const t = Date.now();
    const out = writeMetadata(pdf, { removeAll: true });
    assert.ok(Date.now() - t < 3000);
    const got = new Set(treeOf(out).keys);
    assert.equal(got.size, n + 2);
    const want = ['q3.xlsx', 'q3 (2).xlsx', 'q3 (3).xlsx', 'q3 (4).xlsx', `q3 (${n + 2}).xlsx`];
    for (const k of want) assert.ok(got.has(k), k);
    assert.equal(got.has(`q3 (${n + 3}).xlsx`), false);
  });

  test('a malformed tree stays as it is, and the note still lists its paths', () => {
    const pdf = pdfOf('<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(C:\\\\Users\\\\jdoe\\\\q3.xlsx) 20 0 R /odd] >> >> >>', [
      [20, '<< /Type /Filespec /F (q3.xlsx) /EF << /F 21 0 R >> >>'],
    ]);
    const out = writeMetadata(pdf, { removeAll: true });
    assert.ok(treeOf(out).root instanceof PDFDict);
    assert.deepEqual(find(out).targets, ['C:\\Users\\jdoe\\q3.xlsx']);
  });

  test('other saves keep them', () => {
    const out = writeMetadata(flatPdf(), { info: { Title: 'Files' } });
    assert.deepEqual(treeOf(out).keys, ['/Users/janesvg/Desktop/scan.pdf', 'C:\\Users\\jdoe\\Reports\\q3.xlsx', 'notes.txt']);
    assert.equal(find(out).count, 2);
  });
});
