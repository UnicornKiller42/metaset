// Real PDFs that ship with macOS and Xcode (system files only). Each one is
// rewritten with new metadata and with everything removed, and pdf.js must
// still open it with the same page count and the same text on the first
// pages. Files that are missing on this machine are skipped.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { assertAbsent, openPdf } from './helpers.js';

const CANDIDATES = [
  '/System/Library/ProductDocuments/ProductGuides/ENERGY STAR.pdf',
  '/System/Library/Frameworks/FinanceKit.framework/Versions/A/Resources/tileFallback.pdf',
  '/System/Library/Frameworks/MapKit.framework/Versions/A/Resources/minus.pdf',
  '/System/Library/Audio/MIDI Devices/Generic/Images/USBInterface.pdf',
  '/System/Library/CoreServices/OSDUIHelper.app/Contents/Resources/AirportOutRange.pdf',
  '/Library/Developer/DeviceKit/FramebufferMasks/1D05B7BF-7313-48A6-B2DF-964AAE76A0DC.pdf',
  '/Library/Developer/DeviceKit/Chrome/phone14.devicechrome/Contents/Resources/Vol BTN Dn.pdf',
  '/Library/Developer/CoreSimulator/Volumes/iOS_22B81/Xcode and Apple SDKs Agreement.pdf',
  '/Library/Developer/CommandLineTools/Library/Developer/Acknowledgments.pdf',
];

const TEXT_PAGES = 3;

async function summary(bytes) {
  const doc = await openPdf(bytes);
  try {
    const text = [];
    for (let i = 1; i <= Math.min(doc.numPages, TEXT_PAGES); i++) {
      const page = await doc.getPage(i);
      text.push((await page.getTextContent()).items.map((it) => it.str).join(''));
    }
    const { info } = await doc.getMetadata();
    return { pages: doc.numPages, text, info };
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

const found = CANDIDATES.filter((f) => existsSync(f));

test('at least one system PDF is available', { skip: found.length ? false : 'no system PDFs found on this machine' }, () => {
  assert.ok(found.length > 0);
});

for (const file of CANDIDATES) {
  const short = file.split('/').slice(-2).join('/');
  test(`real PDF: ${short}`, { skip: existsSync(file) ? false : 'not on this machine' }, async () => {
    const input = new Uint8Array(readFileSync(file));
    const meta = readMetadata(input);
    assert.equal(meta.encrypted, false);
    const before = await summary(input);
    if (meta.pageCount != null) assert.equal(meta.pageCount, before.pages);

    const out = writeMetadata(input, {
      info: { Author: 'metaset test', Producer: 'metaset producer', Creator: 'metaset creator', ModDate: '2024-01-01T00:00:00Z' },
    });
    const after = await summary(out);
    assert.equal(after.pages, before.pages);
    assert.deepEqual(after.text, before.text);
    assert.equal(after.info.Author, 'metaset test');
    const back = readMetadata(out);
    assert.equal(back.repaired, false);
    assert.equal(back.revisions, 1);
    // The replaced values are gone from every byte.
    const replaced = ['Producer', 'Creator', 'Author'].map((k) => meta.raw[k]).filter((v) => v && v.length >= 6);
    assertAbsent(out, replaced);

    const bare = writeMetadata(input, { removeAll: true });
    const empty = await summary(bare);
    assert.equal(empty.pages, before.pages);
    assert.deepEqual(empty.text, before.text);
    assert.deepEqual(readMetadata(bare).info, {});
    assert.equal(readMetadata(bare).xmp, null);
  });
}
