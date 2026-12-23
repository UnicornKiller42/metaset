// A link to a local file whose name is not plain ASCII. A URI is a byte
// string: Word and other apps write a name like Prüfung.docx in UTF-8 or
// in the system's code page, without a byte order mark. "Remove
// everything" shortened such a link to the file name but wrote it back as
// a UTF-16 text string, so the link's bytes became FE FF 00 50 00 72 ...,
// a URI no viewer can follow. The file name now keeps its own bytes; a
// string that was UTF-16 stays UTF-16.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages, pdfjs } from './helpers.js';

function linkedPdf() {
  const ps = pages(['Links']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R 11 0 R 12 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      // UTF-8 bytes, as in a raw file: URI
      [10, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (file:///C:/Users/jdoe/Docs/Pr\xc3\xbcfung.docx#Teil) >> >>'],
      // Windows-1252 bytes in a Launch action's Windows parameters
      [11, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /Win << /F (C:\\\\Users\\\\jdoe\\\\Ma\xdfe.txt) /P ("C:\\\\Users\\\\jdoe\\\\\xc4nderung.txt") >> >> >>'],
      // a file specification whose /UF is UTF-16, as it should be
      [12, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /GoToR /D [0 /Fit] /F << /Type /Filespec /F (/D/Work/jdoe/Gr\xfc\xdfe.pdf) /UF <FEFF0044003A005C0057006F0072006B005C006A0064006F0065005C004700720075006500DF0065002E007000640066> >> >> >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const latin1 = (b) => Buffer.from(b).toString('latin1');

// The links on the page as pdf.js resolves them against a web address.
async function linkUrls(bytes) {
  const doc = await pdfjs.getDocument({ data: new Uint8Array(bytes), docBaseUrl: 'https://example.com/docs/', isEvalSupported: false, verbosity: 0 }).promise;
  try {
    const page = await doc.getPage(1);
    return (await page.getAnnotations()).map((a) => a.url);
  } finally {
    await doc.loadingTask.destroy();
  }
}

test('"Remove everything" keeps the bytes of a shortened file name', () => {
  const text = latin1(writeMetadata(linkedPdf(), { removeAll: true }));
  assert.doesNotMatch(text, /jdoe|Users|Docs|Work/);
  assert.ok(text.includes('/URI (Pr\xc3\xbcfung.docx#Teil)'), 'URI as UTF-8 bytes');
  assert.ok(text.includes('(Ma\xdfe.txt)'), 'Win /F in its own code page');
  assert.ok(text.includes('("\xc4nderung.txt")'), 'Win /P in its own code page');
  assert.ok(text.includes('(Gr\xfc\xdfe.pdf)'), 'file specification /F');
  // /UF was UTF-16 and stays so: "Grueße.pdf"
  assert.ok(text.includes('<FEFF004700720075006500DF0065002E007000640066>'), '/UF as UTF-16');
});

test('a viewer still finds the link', async () => {
  const [url] = await linkUrls(writeMetadata(linkedPdf(), { removeAll: true }));
  assert.equal(url, 'https://example.com/docs/Pr%C3%BCfung.docx#Teil');
});

test('the copy names no folder, and a second clean leaves the links as they are', () => {
  const once = writeMetadata(linkedPdf(), { removeAll: true });
  assert.equal(readMetadata(once).warnings.find((w) => w.type === 'local-file-links'), undefined);
  const twice = writeMetadata(once, { removeAll: true });
  const links = (b) => latin1(b).match(/\/(?:URI|F|P|UF) (?:\([^)]*\)|<[^>]*>)/g);
  assert.deepEqual(links(twice), links(once));
});
