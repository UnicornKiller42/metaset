// Article threads. Each thread in /Threads can have its own information
// dictionary (/I) with the same keys as Info, and Acrobat fills in the
// author and dates when someone adds an article. The new copy keeps only the
// thread's title (none with removeAll), and the reader warns about it.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict } from '../src/objects.js';
import { decodeText } from '../src/text.js';
import { hiddenNotes } from '../src/ui-formats.js';
import { makePdf, pages, findValue, assertAbsent, pdfjsRead } from './helpers.js';

const LEAKS = ['Jana Threadwriter', 'Draft for the board', '20250102030405', '20250203040506', 'Acrobat Pro 2020', 'thread keyword'];

// Two threads: one with an indirect /I, one with a direct /I; the catalog
// itself names no Info author, so only the threads hold these values.
const threaded = () =>
  makePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /Threads [10 0 R 12 0 R] >>'],
        ...pages(['Article page']),
        [10, '<< /Type /Thread /F 11 0 R /I 14 0 R >>'],
        [11, '<< /Type /Bead /T 10 0 R /N 11 0 R /V 11 0 R /P 3 0 R /R [0 0 612 400] >>'],
        [12, "<< /F 13 0 R /I << /Title (Sidebar) /Author (Jana Threadwriter) /Keywords (thread keyword) /ModDate (D:20250203040506+01'00') >> >>"],
        [13, '<< /Type /Bead /T 12 0 R /N 13 0 R /V 13 0 R /P 3 0 R /R [0 400 612 792] >>'],
        [14, "<< /Title (Main story) /Author (Jana Threadwriter) /Subject (Draft for the board) /CreationDate (D:20250102030405+01'00') /Creator (Acrobat Pro 2020) >>"],
        [20, '<< /Title (Report) >>'],
      ],
      trailer: '/Root 1 0 R /Info 20 0 R',
    },
  ]);

const threadInfos = (bytes) => {
  const doc = new PDFDocument(bytes);
  return doc.resolve(doc.catalog.get('Threads')).map((t) => doc.resolve(doc.resolve(t).get('I')));
};

describe('article threads: their own author and dates', () => {
  test('the input holds the thread details', () => {
    const input = threaded();
    for (const v of LEAKS) assert.notDeepEqual(findValue(input, v), [], v);
  });

  test('readMetadata warns about them', () => {
    const w = readMetadata(threaded()).warnings.find((x) => x.type === 'thread-info');
    assert.ok(w, 'thread-info warning');
    assert.equal(w.count, 2);
    assert.equal(w.dropped, true);
    assert.deepEqual(w.names, ['Jana Threadwriter']);
    assert.deepEqual(w.dates.map((d) => d.slice(0, 10)), ['2025-01-02', '2025-02-03']);
    const note = hiddenNotes([w], 'pdf')[0];
    assert.match(note.text, /2 article threads/);
    assert.match(note.text, /Jana Threadwriter/);
    assert.match(note.text, /own author, subject, keywords, app names and dates:/);
    assert.equal(note.dropped, true);
  });

  test('the note names only what the threads hold', () => {
    const pdf = makePdf([
      {
        objects: [
          [1, '<< /Type /Catalog /Pages 2 0 R /Threads [10 0 R] >>'],
          ...pages(['Article page']),
          [10, '<< /Type /Thread /F 11 0 R /I << /Title (Story) /Subject (Draft for the board) >> >>'],
          [11, '<< /Type /Bead /T 10 0 R /N 11 0 R /V 11 0 R /P 3 0 R /R [0 0 612 792] >>'],
        ],
        trailer: '/Root 1 0 R',
      },
    ]);
    const w = readMetadata(pdf).warnings.find((x) => x.type === 'thread-info');
    assert.deepEqual(w.keys, ['Subject']);
    const note = hiddenNotes([w], 'pdf')[0];
    assert.match(note.text, /keeps its own subject\./);
    assert.doesNotMatch(note.text, /own author/);
  });

  test('a save keeps only the titles, and the threads still work', async () => {
    const out = writeMetadata(threaded(), { info: { Author: 'New Name' } });
    assertAbsent(out, LEAKS);
    const infos = threadInfos(out);
    assert.deepEqual(infos.map((i) => i.keys()), [['Title'], ['Title']]);
    assert.deepEqual(infos.map((i) => decodeText(i.get('Title').bytes)), ['Main story', 'Sidebar']);
    const doc = new PDFDocument(out);
    const bead = doc.resolve(doc.resolve(doc.catalog.get('Threads')[0]).get('F'));
    assert.ok(bead instanceof PDFDict && bead.has('R'), 'the first bead stays');
    assert.equal(readMetadata(out).warnings.some((x) => x.type === 'thread-info'), false);
    const read = await pdfjsRead(out);
    assert.equal(read.pages, 1);
    assert.equal(read.text[0], 'Article page');
  });

  test('removeAll takes the titles too', () => {
    const out = writeMetadata(threaded(), { removeAll: true });
    assertAbsent(out, [...LEAKS, 'Main story', 'Sidebar']);
    for (const i of threadInfos(out)) assert.ok(!(i instanceof PDFDict));
  });

  test('a thread with only a title gives no warning', () => {
    const pdf = makePdf([
      {
        objects: [
          [1, '<< /Type /Catalog /Pages 2 0 R /Threads [10 0 R] >>'],
          ...pages(['Article page']),
          [10, '<< /Type /Thread /F 11 0 R /I << /Title (Only a title) >> >>'],
          [11, '<< /Type /Bead /T 10 0 R /N 11 0 R /V 11 0 R /P 3 0 R /R [0 0 612 792] >>'],
        ],
        trailer: '/Root 1 0 R',
      },
    ]);
    assert.deepEqual(readMetadata(pdf).warnings.map((w) => w.type), []);
    assert.notDeepEqual(findValue(writeMetadata(pdf), 'Only a title'), []);
  });
});
