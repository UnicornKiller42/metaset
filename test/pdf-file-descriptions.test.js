// A file specification's description (/Desc) can hold the path of the file
// on the author's computer: some apps fill it in when a file is attached or
// linked. metaset lists such a path with the other links to local files,
// and "Remove everything" shortens it to the file name.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages, stream } from './helpers.js';

// An attached file in the EmbeddedFiles name tree, a file attachment
// annotation and a Launch link, each with a path as its description, and a
// second attached file whose description is plain text.
function describedPdf() {
  const ps = pages(['Files']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R 11 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(data.csv) 20 0 R (notes.txt) 22 0 R] >> >> >>'],
      ...ps,
      [10, '<< /Type /Annot /Subtype /FileAttachment /Rect [0 0 10 10] /FS 23 0 R >>'],
      [11, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /F << /Type /Filespec /F (plan.docx) /Desc (/home/jdoe/Projects/plan.docx) >> >> >>'],
      [20, '<< /Type /Filespec /F (data.csv) /UF (data.csv) /Desc (C:\\\\Users\\\\jdoe\\\\Exports\\\\data.csv) /EF << /F 21 0 R >> >>'],
      [21, stream('/Type /EmbeddedFile', 'a,b\n1,2\n')],
      [22, '<< /Type /Filespec /F (notes.txt) /Desc (Meeting notes) /EF << /F 21 0 R >> >>'],
      [23, '<< /Type /Filespec /F (scan.pdf) /Desc (\\\\\\\\fileserver\\\\jdoe\\\\scan.pdf) /EF << /F 21 0 R >> >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');

describe('paths in the descriptions of file specifications', () => {
  test('are reported with the other links to local files', () => {
    const w = find(describedPdf());
    assert.ok(w, 'a local-file-links warning');
    assert.equal(w.count, 3);
    assert.equal(w.descriptions, 3);
    assert.deepEqual(w.targets, ['/home/jdoe/Projects/plan.docx', 'C:\\Users\\jdoe\\Exports\\data.csv', '\\\\fileserver\\jdoe\\scan.pdf'].sort());
    assert.match(w.message, /^3 file descriptions name files on the computer/);
  });

  test('"Remove everything" shortens them to the file name and keeps other descriptions', () => {
    const out = writeMetadata(describedPdf(), { removeAll: true });
    const text = Buffer.from(out).toString('latin1');
    assert.doesNotMatch(text, /jdoe|fileserver|Exports/);
    assert.match(text, /\/Desc \(data\.csv\)/);
    assert.match(text, /\/Desc \(scan\.pdf\)/);
    assert.match(text, /\/Desc \(plan\.docx\)/);
    assert.match(text, /\/Desc \(Meeting notes\)/);
    assert.equal(find(out), undefined);
  });

  test('other saves keep them', () => {
    const out = writeMetadata(describedPdf(), { info: { Title: 'Files' } });
    assert.equal(find(out).count, 3);
  });

  test('the UI names them, and the new copy no longer has them', async () => {
    const doc = await openFile('files.pdf', describedPdf());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^3 file descriptions in this document name files on the computer it was made on, such as /);
    const after = doc.reread(doc.write({ removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['links to files on this computer']);
  });
});

// A page with `links` file: links and `descs` Launch links whose only path
// is in the description.
function mixedPdf(links, descs) {
  const annots = [];
  const objects = [];
  for (let i = 0; i < links; i++) {
    annots.push(30 + i);
    objects.push([30 + i, `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (file:///home/jdoe/Projects/link${i}.docx) >> >>`]);
  }
  for (let i = 0; i < descs; i++) {
    annots.push(40 + i);
    objects.push([40 + i, `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /F << /Type /Filespec /F (desc${i}.docx) /Desc (/home/jdoe/Projects/desc${i}.docx) >> >> >>`]);
  }
  const ps = pages(['Mixed']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', `/Type /Page /Annots [${annots.map((a) => `${a} 0 R`).join(' ')}]`)] : [n, b]));
  return makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...ps, ...objects], trailer: '/Root 1 0 R' }]);
}

describe('the report message for links and file descriptions', () => {
  const cases = [
    [1, 0, /^1 link points to files on the computer this was made on \(/],
    [2, 0, /^2 links point to files on the computer this was made on \(/],
    [0, 1, /^1 file description names a file on the computer this was made on \(/],
    [0, 2, /^2 file descriptions name files on the computer this was made on \(/],
    [1, 1, /^1 link points to files and 1 file description names a file on the computer this was made on \(/],
    [2, 2, /^2 links point to files and 2 file descriptions name files on the computer this was made on \(/],
  ];
  for (const [links, descs, re] of cases) {
    test(`reads as a sentence with ${links} link(s) and ${descs} description(s)`, () => {
      const w = find(mixedPdf(links, descs));
      assert.equal(w.count, links + descs);
      assert.equal(w.descriptions, descs);
      assert.match(w.message, re);
      assert.match(w.message, new RegExp(`shortens ${links + descs === 1 ? 'it' : 'them'} to the file name\\.$`));
    });
  }
});
