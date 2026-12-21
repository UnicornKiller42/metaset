// A password-protected Office file is an OLE compound file, and the line
// for it says to remove the password. That line was shown for any error
// with "ole" anywhere in it, so a damaged Word file whose embedded object
// (word/embeddings/oleObject1.bin) had a broken header was called
// password-protected. Only the OLE file error gets that line now.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, openErrorText } from '../src/ui-formats.js';

const LETTER = new Uint8Array(readFileSync(new URL('../examples/jane-doe-cover-letter.docx', import.meta.url)));
const DAMAGED = "metaset couldn't read this file. It may be damaged, or not the kind of file its name says.";

async function messageFor(name, bytes) {
  try {
    await openFile(name, bytes);
  } catch (err) {
    return openErrorText(err, bytes.length);
  }
  return null;
}

// The sample letter with an embedded object added, its local header broken.
function brokenObject(part) {
  const items = readZip(LETTER).entries.map((e) => ({ name: e.name, data: e.read() }));
  items.push({ name: part, data: new Uint8Array(64), method: 0 });
  const out = writeZip(items);
  const at = Buffer.from(out).indexOf(part) - 30;
  assert.deepEqual([out[at], out[at + 1]], [0x50, 0x4b]);
  out[at] = 0;
  return out;
}

const cfb = () => {
  const b = new Uint8Array(4096);
  b.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  return b;
};

describe('the password-protected line', () => {
  test('a damaged part named oleObject is not called password-protected', async () => {
    for (const [name, part] of [['letter.docx', 'word/embeddings/oleObject1.bin'], ['deck.pptx', 'ppt/embeddings/oleObject2.bin'], ['letter.docx', 'customXml/roles.xml']]) {
      const text = await messageFor(name, brokenObject(part));
      assert.equal(text, DAMAGED, part);
    }
  });

  test('a password-protected file still gets it, as .docx, .xlsx or .odt', async () => {
    for (const name of ['secret.docx', 'secret.xlsx', 'secret.odt']) {
      assert.match(await messageFor(name, cfb()), /^This Office file is password-protected or very old/, name);
    }
  });
});
