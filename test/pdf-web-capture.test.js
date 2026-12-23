// Acrobat Web Capture: a PDF made from web pages keeps /SpiderInfo in the
// catalog (the version and the capture commands, each with the /URL it
// started from and its settings) and the /IDS and /URLS name trees (the
// content sets, with the address each page came from and when, /TS). A
// capture of a local folder names its path. The copy kept all of it and no
// note said so. It now goes with the other app private data (as /PieceInfo)
// and a note names the addresses; keepPieceInfo keeps it.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict } from '../src/objects.js';
import { hiddenNotes } from '../src/ui-formats.js';
import { makePdf, pages, findValue, pdfjs, pdfjsRead } from './helpers.js';

const START = 'https://example.com/news/';
const PAGE = 'https://example.com/news/index.html';
const LOCAL = 'file:///C:/Users/jdoe/Site/index.html';
const LINK = 'https://example.test/more.html';
const STAMP = 'D:20240503101112Z';

const captured = () => {
  const ps = pages(['Captured page']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [40 0 R 41 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /SpiderInfo << /V 1.0 /C [20 0 R 21 0 R] >> /Names << /Dests 35 0 R /IDS 30 0 R /URLS 31 0 R >> >>'],
      ...ps,
      [20, `<< /URL (${START}) /L 2 /F 2 /CT (text/html) /H (Accept-Language: de) /S << /G << /CB 1 >> >> >>`],
      [21, `<< /URL (${LOCAL}) /L 1 >>`],
      [30, '<< /Names [<0123456789ABCDEF0123456789ABCDEF> 32 0 R] >>'],
      [31, `<< /Names [(${PAGE}) 32 0 R] >>`],
      [32, `<< /Type /SpiderContentSet /S /SPS /ID <0123456789ABCDEF0123456789ABCDEF> /O [3 0 R] /SI 33 0 R /CT (text/html) /TS (${STAMP}) >>`],
      [33, `<< /AU (${PAGE}) /TS (${STAMP}) /C 20 0 R >>`],
      [35, '<< /Names [(top) [3 0 R /Fit]] >>'],
      [40, `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (${LINK}) >> >>`],
      [41, '<< /Type /Annot /Subtype /Link /Rect [20 0 30 10] /Dest (top) >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);
};

const latin1 = (b) => Buffer.from(b).toString('latin1');

async function links(bytes) {
  const doc = await pdfjs.getDocument({ data: new Uint8Array(bytes), isEvalSupported: false, verbosity: 0 }).promise;
  try {
    const page = await doc.getPage(1);
    const annots = await page.getAnnotations();
    return { urls: annots.map((a) => a.url).filter(Boolean), top: await doc.getDestination('top') };
  } finally {
    await doc.loadingTask.destroy();
  }
}

describe('Acrobat Web Capture data (/SpiderInfo, /IDS, /URLS)', () => {
  test('the input holds the addresses and the capture time', () => {
    const input = captured();
    for (const v of [START, PAGE, LOCAL, 'Accept-Language', STAMP]) assert.notDeepEqual(findValue(input, v), [], v);
  });

  test('readMetadata reports it, with the addresses and dates', () => {
    const w = readMetadata(captured()).warnings.find((x) => x.type === 'web-capture');
    assert.ok(w, 'web-capture warning');
    assert.equal(w.dropped, true);
    assert.equal(w.count, 3);
    assert.deepEqual(w.urls, [START, LOCAL, PAGE]);
    assert.deepEqual(w.dates, ['2024-05-03T10:11:12Z']);
    const [note] = hiddenNotes([w], 'pdf');
    assert.match(note.text, /Web Capture/);
    assert.match(note.text, /3 web addresses/);
    assert.ok(note.text.includes(START));
    assert.match(note.text, /dated 2024-05-03/);
    assert.equal(note.dropped, true);
  });

  test('remove everything leaves it out and keeps the page, links and named destinations', async () => {
    const out = writeMetadata(captured(), { removeAll: true });
    for (const v of [START, PAGE, LOCAL, 'jdoe', 'Accept-Language', 'SpiderContentSet', STAMP, 'SpiderInfo']) assert.deepEqual(findValue(out, v), [], v);
    const doc = new PDFDocument(out);
    assert.equal(doc.catalog.has('SpiderInfo'), false);
    const names = doc.resolve(doc.catalog.get('Names'));
    assert.ok(names instanceof PDFDict);
    assert.deepEqual(names.keys(), ['Dests']);
    assert.deepEqual(readMetadata(out).warnings.map((w) => w.type), []);
    const read = await pdfjsRead(out);
    assert.equal(read.pages, 1);
    assert.equal(read.text[0], 'Captured page');
    const l = await links(out);
    assert.deepEqual(l.urls, [LINK]);
    assert.equal(l.top[1].name, 'Fit');
  });

  test('a catalog with nothing else in /Names loses /Names', () => {
    const pdf = makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /SpiderInfo << /V 1.0 >> /Names << /URLS 31 0 R >> >>'],
        ...pages(['x']),
        [31, `<< /Names [(${PAGE}) << /Type /SpiderContentSet /S /SPS /O [3 0 R] >>] >>`],
      ],
      trailer: '/Root 1 0 R',
    }]);
    const w = readMetadata(pdf).warnings.find((x) => x.type === 'web-capture');
    assert.deepEqual(w.urls, [PAGE]);
    const doc = new PDFDocument(writeMetadata(pdf, { removeAll: true }));
    assert.deepEqual(doc.catalog.keys(), ['Type', 'Pages']);
  });

  test('a second clean changes nothing', () => {
    const once = writeMetadata(captured(), { removeAll: true });
    const twice = writeMetadata(once, { removeAll: true });
    const body = (b) => latin1(b).replace(/\/ID \[<[0-9A-F]+> ?<[0-9A-F]+>\]/, '');
    assert.equal(body(twice), body(once));
  });

  test('an ordinary save drops it too; keepPieceInfo keeps it', () => {
    const out = writeMetadata(captured(), { info: { Title: 'x' } });
    for (const v of [START, PAGE, LOCAL, STAMP]) assert.deepEqual(findValue(out, v), [], v);
    const kept = writeMetadata(captured(), { keepPieceInfo: true, info: { Title: 'x' } });
    for (const v of [START, PAGE, LOCAL, STAMP]) assert.notDeepEqual(findValue(kept, v), [], v);
    const doc = new PDFDocument(kept);
    assert.ok(doc.resolve(doc.catalog.get('SpiderInfo')) instanceof PDFDict);
    assert.deepEqual(doc.resolve(doc.catalog.get('Names')).keys(), ['Dests', 'IDS', 'URLS']);
    assert.ok(readMetadata(kept).warnings.some((w) => w.type === 'web-capture'));
  });
});
