// An attached file's name (/UF, /F and the older /DOS, /Mac and /Unix of
// its file specification) can be the whole path it had on the author's
// computer, with the user name and folders in it. metaset lists such a path
// with the other links to local files, and "Remove everything" shortens it
// to the file name, as it does for a path in the description (/Desc).

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages, stream, assertAbsent, openPdf } from './helpers.js';

// A hex string: UTF-16BE with a byte order mark (utf16), or one byte per character.
const hex = (t, utf16 = false) => {
  if (!utf16) return `<${Buffer.from(t, 'latin1').toString('hex')}>`;
  const b = Buffer.alloc(t.length * 2);
  for (let i = 0; i < t.length; i++) b.writeUInt16BE(t.charCodeAt(i), i * 2);
  return `<feff${b.toString('hex')}>`;
};

// An attached file in the EmbeddedFiles name tree whose /F is a Windows
// path and whose /UF is a Mac path in UTF-16; a file attachment annotation
// whose /F is a drive path with forward slashes and whose /UF is a network
// path written as hex; and an attached file named by its name alone.
function namedPdf() {
  const ps = pages(['Files']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(notes.txt) 22 0 R (q3.xlsx) 20 0 R] >> >> >>'],
      ...ps,
      [10, '<< /Type /Annot /Subtype /FileAttachment /Rect [0 0 10 10] /FS 23 0 R >>'],
      [20, `<< /Type /Filespec /F (C:\\\\Users\\\\jdoe\\\\Reports\\\\q3.xlsx) /UF ${hex('/Users/qmarlowe/Reports/q3.xlsx', true)} /EF << /F 21 0 R >> >>`],
      [21, stream('/Type /EmbeddedFile', 'a,b\n1,2\n')],
      [22, '<< /Type /Filespec /F (notes.txt) /UF (notes.txt) /Desc (Meeting notes) /EF << /F 21 0 R >> >>'],
      [23, `<< /Type /Filespec /F (C:/Users/quinn.marlowe/Desktop/scan.pdf) /UF ${hex('\\\\fileserver\\share\\scan.pdf')} /EF << /F 21 0 R >> >>`],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const find = (pdf, type = 'local-file-links') => readMetadata(pdf).warnings.find((w) => w.type === type);

describe('paths in the names of attached files', () => {
  test('are reported with the other links to local files, before cleaning', () => {
    const w = find(namedPdf());
    assert.ok(w, 'a local-file-links warning');
    assert.equal(w.count, 2);
    assert.equal(w.names.length, 0);
    assert.equal(w.attachmentNames, 2);
    assert.equal(w.descriptions, 0);
    assert.deepEqual(w.targets, [
      '/Users/qmarlowe/Reports/q3.xlsx',
      'C:/Users/quinn.marlowe/Desktop/scan.pdf',
      'C:\\Users\\jdoe\\Reports\\q3.xlsx',
      '\\\\fileserver\\share\\scan.pdf',
    ].sort());
    assert.match(w.message, /^2 attached files are named by their paths on the computer this was made on \(/);
    assert.match(w.message, /"Remove everything" shortens them to the file name\.$/);
  });

  test('"Remove everything" shortens /UF and /F to the file name in either string form', async () => {
    const out = writeMetadata(namedPdf(), { removeAll: true });
    assertAbsent(out, ['jdoe', 'qmarlowe', 'quinn.marlowe', 'fileserver', 'Reports', 'Desktop']);
    const text = Buffer.from(out).toString('latin1');
    assert.match(text, /\/F \(q3\.xlsx\) \/UF \(q3\.xlsx\)/);
    assert.match(text, /\/F \(scan\.pdf\) \/UF \(scan\.pdf\)/);
    assert.equal(find(out), undefined);
    assert.deepEqual(find(out, 'embedded-files').names, ['notes.txt', 'q3.xlsx', 'scan.pdf']);
    const doc = await openPdf(out);
    try {
      const files = await doc.getAttachments();
      assert.deepEqual([...files.values()].map((f) => f.filename).sort(), ['notes.txt', 'q3.xlsx']);
    } finally {
      await doc.loadingTask.destroy();
    }
  });

  test('a file named by its name alone keeps it, and so does its description', () => {
    const text = Buffer.from(writeMetadata(namedPdf(), { removeAll: true })).toString('latin1');
    assert.match(text, /\/F \(notes\.txt\) \/UF \(notes\.txt\) \/Desc \(Meeting notes\)/);
  });

  test('other saves keep them', () => {
    const out = writeMetadata(namedPdf(), { info: { Title: 'Files' } });
    assert.equal(find(out).count, 2);
    assert.match(find(out, 'embedded-files').names.join('|'), /qmarlowe/);
  });

  test('a path in both the name and the description of one file counts the file once for each', () => {
    const pdf = makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(q3.xlsx) 20 0 R] >> >> >>'],
        ...pages(['One']),
        [20, '<< /Type /Filespec /F (C:\\\\Users\\\\jdoe\\\\q3.xlsx) /UF (C:\\\\Users\\\\jdoe\\\\q3.xlsx) /Desc (C:\\\\Users\\\\jdoe\\\\q3.xlsx) /EF << /F 21 0 R >> >>'],
        [21, stream('/Type /EmbeddedFile', 'x')],
      ],
      trailer: '/Root 1 0 R',
    }]);
    const w = find(pdf);
    assert.equal(w.count, 2);
    assert.equal(w.descriptions, 1);
    assert.equal(w.attachmentNames, 1);
    assert.match(w.message, /^1 file description names a file and 1 attached file is named by its path on the computer/);
    const out = writeMetadata(pdf, { removeAll: true });
    assertAbsent(out, ['jdoe']);
    assert.match(Buffer.from(out).toString('latin1'), /\/F \(q3\.xlsx\) \/UF \(q3\.xlsx\) \/Desc \(q3\.xlsx\)/);
  });

  test('the UI names them, and the new copy no longer has them', async () => {
    const doc = await openFile('files.pdf', namedPdf());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^2 attached files in this document are named by their paths on the computer it was made on, such as /);
    const after = doc.reread(doc.write({ removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['folder paths of linked files']);
  });
});
