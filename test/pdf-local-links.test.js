// Links to files on the author's computer in a PDF: Word and other apps that
// save as PDF turn a link to a local file into a file: URI or a Launch or
// GoToR action, with the user's folders in the path. readMetadata reports
// them, and "Remove everything" shortens them to the file name, as it does
// in Office files.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages } from './helpers.js';

// Three links on the page and a bookmark: a file: URI, a GoToR to /D/... (a
// drive path, as PDF writes it), a Launch with an indirect file
// specification and a Windows path; a web link that is not local.
function linkedPdf() {
  const ps = pages(['Links']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R 11 0 R 12 0 R 13 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Outlines 20 0 R >>'],
      ...ps,
      [10, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (file:///D:/Clients/jdoe/Budget.xlsx#Sheet1) >> >>'],
      [11, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /GoToR /F (/D/Clients/jdoe/Reports/Q3.pdf) /D [0 /Fit] >> >>'],
      [12, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /F 14 0 R /Win << /F (C:\\\\Users\\\\jdoe\\\\notes.txt) >> >> >>'],
      [13, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (https://example.com/report.pdf) >> >>'],
      [14, '<< /Type /Filespec /F (\\\\\\\\fileserver\\\\jdoe\\\\notes.txt) /UF (\\\\\\\\fileserver\\\\jdoe\\\\notes.txt) >>'],
      [20, '<< /Type /Outlines /First 21 0 R /Last 21 0 R /Count 1 >>'],
      [21, '<< /Title (Budget) /Parent 20 0 R /A << /S /Launch /F (D:\\\\Clients\\\\jdoe\\\\Budget.xlsx) >> >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');

describe('links to files on the computer in a PDF', () => {
  test('are reported with their paths, and web links are not', () => {
    const w = find(linkedPdf());
    assert.ok(w, 'a local-file-links warning');
    assert.equal(w.count, 4);
    assert.deepEqual(w.targets, [
      '/D/Clients/jdoe/Reports/Q3.pdf', 'C:\\Users\\jdoe\\notes.txt', 'D:/Clients/jdoe/Budget.xlsx#Sheet1',
      'D:\\Clients\\jdoe\\Budget.xlsx', '\\\\fileserver\\jdoe\\notes.txt',
    ].sort());
    assert.ok(!w.targets.some((t) => t.includes('example.com')));
  });

  test('"Remove everything" shortens them to the file name and keeps web links', () => {
    const out = writeMetadata(linkedPdf(), { removeAll: true });
    const text = Buffer.from(out).toString('latin1');
    assert.doesNotMatch(text, /jdoe|fileserver|Clients/);
    assert.match(text, /\/URI \(Budget\.xlsx#Sheet1\)/);
    assert.match(text, /\(Q3\.pdf\)/);
    assert.match(text, /\(notes\.txt\)/);
    assert.match(text, /https:\/\/example\.com\/report\.pdf/);
    assert.equal(find(out), undefined);
  });

  test('other saves keep them', () => {
    const out = writeMetadata(linkedPdf(), { info: { Title: 'Links' } });
    assert.equal(find(out).count, 4);
  });

  test('the UI names them, and the new copy no longer has them', async () => {
    const doc = await openFile('links.pdf', linkedPdf());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^4 links in this document point to files on the computer it was made on, such as /);
    const after = doc.reread(doc.write({ removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['links to files on this computer']);
  });
});
