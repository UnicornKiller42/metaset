// A file metaset won't unpack in full, because a part or a stream inside it
// unpacks to more than it holds in memory, is too large for it, not damaged:
// the line says so and why, instead of "It may be damaged".

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { openFile, openErrorText } from '../src/ui-formats.js';
import { ZipLimitError } from '../src/zip.js';
import { PDFLimitError } from '../src/document.js';
import { WorkLimitError } from '../src/objects.js';

const LETTER = new Uint8Array(readFileSync(new URL('../examples/jane-doe-cover-letter.docx', import.meta.url)));

// The letter with word/document.xml declaring that it unpacks to 300 MB.
function hugeDocument() {
  const b = LETTER.slice();
  const v = new DataView(b.buffer);
  const name = new TextEncoder().encode('word/document.xml');
  for (let o = 0; o + 46 < b.length; o++) {
    if (v.getUint32(o, true) !== 0x02014b50) continue;
    const n = v.getUint16(o + 28, true);
    if (n === name.length && name.every((c, i) => b[o + 46 + i] === c)) {
      v.setUint32(o + 24, 300 * 1024 * 1024, true);
      return b;
    }
  }
  throw new Error('word/document.xml not found');
}

describe('a file too large to unpack', () => {
  test('an Office part past the limit says the file is too large, with the reason', async () => {
    const bytes = hugeDocument();
    let line;
    await openFile('letter.docx', bytes).catch((err) => { line = openErrorText(err, bytes.length); });
    assert.ok(line, 'the file should not open');
    assert.doesNotMatch(line, /damaged/);
    assert.match(line, /too large/);
    assert.match(line, /word\/document\.xml unpacks to 300 MB, more than the 256 MB/);
  });

  test('a PDF stream past the limit says so too', () => {
    const line = openErrorText(new PDFLimitError('A compressed stream in this PDF unpacks to more than 1 GB, more than metaset will hold in memory.'), 5000);
    assert.doesNotMatch(line, /damaged/);
    assert.match(line, /too large/);
    assert.match(line, /unpacks to more than 1 GB/);
  });

  test('all parts together past the limit', () => {
    const line = openErrorText(new ZipLimitError('The parts metaset reads from this file unpack to more than 512 MB together, more than it will hold in memory.'), 5000);
    assert.match(line, /too large/);
    assert.match(line, /more than 512 MB together/);
  });

  test('a PDF that took too much work to read is still called damaged', () => {
    assert.match(openErrorText(new WorkLimitError(), 5000), /damaged/);
  });
});
