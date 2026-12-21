// Files people open by mistake: empty, cut off, not what their name says.
// Each gets one plain line, and a cut-off PDF gets no copy.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readMetadata } from '../src/pdf.js';
import { openFile, openErrorText, saveName, CutOffError, OfficeComingSoon } from '../src/ui-formats.js';
import { writeZip } from '../src/zip.js';
import { makePdf, pages } from './helpers.js';

const CV = new Uint8Array(readFileSync(new URL('../examples/jane-doe-cv.pdf', import.meta.url)));
const LETTER = new Uint8Array(readFileSync(new URL('../examples/jane-doe-cover-letter.docx', import.meta.url)));

async function messageFor(name, bytes) {
  try {
    await openFile(name, bytes);
  } catch (err) {
    return openErrorText(err, bytes.length);
  }
  return null;
}

describe('a PDF cut off before its end', () => {
  test('a cut inside an image or a page is refused, not copied without it', async () => {
    for (const n of [200, CV.length >> 1, CV.length - 1200]) {
      const cut = CV.subarray(0, n);
      assert.equal(readMetadata(cut).cutOff, true, `cut at ${n}`);
      await assert.rejects(openFile('cv.pdf', cut), CutOffError);
      assert.match(await messageFor('cv.pdf', cut), /cut off before its end/);
    }
  });

  test('a cut that loses only the trailer still opens: every object is there', async () => {
    const cut = CV.subarray(0, CV.length - 40);
    assert.equal(readMetadata(cut).cutOff, false);
    assert.equal((await openFile('cv.pdf', cut)).kind, 'pdf');
  });

  test('the whole file is not cut off', () => {
    assert.equal(readMetadata(CV).cutOff, false);
  });

  // Some complete files point at an object they never had (a freed outline,
  // an /IDTree at offset 0). With padding after %%EOF the table is rebuilt
  // and no %%EOF is in the last 1 KB, but the file still has its end.
  test('a complete file with padding after %%EOF and a dangling reference still opens', async () => {
    const pdf = makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Outlines 40 0 R >>'], ...pages(['Hello'])], trailer: '/Root 1 0 R' }]);
    const padded = new Uint8Array(pdf.length + 4096);
    padded.set(pdf);
    const meta = readMetadata(padded);
    assert.equal(meta.repaired, true);
    assert.equal(meta.cutOff, false);
    assert.equal((await openFile('padded.pdf', padded)).kind, 'pdf');
    // The same file cut inside its last object is still refused.
    const font = Buffer.from(pdf).lastIndexOf('/BaseFont');
    assert.equal(readMetadata(pdf.subarray(0, font)).cutOff, true);
  });
});

describe('the line shown when a file does not open', () => {
  const developerText = /\(|header|ZIP|archive|central directory|catalog|Error/;

  test('an empty file says so, whatever its name', async () => {
    for (const name of ['a.pdf', 'a.docx', 'a.txt']) {
      const text = await messageFor(name, new Uint8Array(0));
      assert.match(text, /empty \(0 bytes\)/, name);
    }
  });

  test('damaged or mislabelled files get a plain line with no parser text', async () => {
    const html = new TextEncoder().encode('<!doctype html><html><body>Sign in</body></html>');
    for (const [name, bytes] of [['page.pdf', html], ['letter.pdf', LETTER], ['half.docx', LETTER.subarray(0, LETTER.length >> 1)]]) {
      const text = await messageFor(name, bytes);
      assert.equal(text, "metaset couldn't read this file. It may be damaged, or not the kind of file its name says.", name);
      assert.doesNotMatch(text, developerText, name);
    }
  });

  test('a password-protected docx and an unknown type keep their own lines', async () => {
    const cfb = new Uint8Array(4096);
    cfb.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    assert.match(await messageFor('secret.docx', cfb), /password-protected/);
    assert.match(await messageFor('photo.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47])), /This file isn't one of those/);
  });
});

describe('the name the clean copy is offered under', () => {
  test('a PDF named .docx is offered as .pdf', async () => {
    const doc = await openFile('cv.docx', CV);
    assert.equal(doc.kind, 'pdf');
    assert.equal(saveName('cv.docx', doc.kind), 'cv.pdf');
  });

  test('a name that already fits its kind is kept', () => {
    assert.equal(saveName('cv.pdf', 'pdf'), 'cv.pdf');
    assert.equal(saveName('CV.PDF', 'pdf'), 'CV.PDF');
    assert.equal(saveName('letter.docm', 'docx'), 'letter.docm');
    assert.equal(saveName('deck.ppsx', 'pptx'), 'deck.ppsx');
  });

  test('a wrong document ending is swapped, any other ending is kept', () => {
    assert.equal(saveName('budget.docx', 'xlsx'), 'budget.xlsx');
    assert.equal(saveName('scan', 'pdf'), 'scan.pdf');
    assert.equal(saveName('cv.part', 'pdf'), 'cv.part.pdf');
    assert.equal(saveName('v1.2 report.doc', 'pdf'), 'v1.2 report.pdf');
  });

  test('trailing dots and spaces go, and a bare ending gets a name', () => {
    assert.equal(saveName('cv.', 'pdf'), 'cv.pdf');
    assert.equal(saveName('cv.pdf ', 'pdf'), 'cv.pdf');
    assert.equal(saveName('cv.docx. ', 'pdf'), 'cv.pdf');
    assert.equal(saveName('.docx', 'docx'), 'document.docx');
    assert.equal(saveName('.docx', 'pdf'), 'document.pdf');
    assert.equal(saveName('...', 'pdf'), 'document.pdf');
  });
});

describe('a macro-enabled PowerPoint show (.ppsm)', () => {
  const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const ppsm = () => writeZip([
    { name: '[Content_Types].xml', data: `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml"/></Types>` },
    { name: '_rels/.rels', data: `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>` },
    { name: 'ppt/presentation.xml', data: `${DECL}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>` },
  ]);

  test('opens as a PowerPoint file and keeps its ending', async () => {
    const doc = await openFile('show.ppsm', ppsm());
    assert.equal(doc.kind, 'pptx');
    assert.equal(saveName('show.ppsm', doc.kind), 'show.ppsm');
    assert.equal(saveName('show.ppsm', 'pdf'), 'show.pdf');
  });
});

describe('the part that reads Office and OpenDocument files does not load', () => {
  test('the line says so instead of calling those files unsupported', () => {
    const line = openErrorText(new OfficeComingSoon(), 1000);
    assert.doesNotMatch(line, /coming soon|works with PDF files/i);
    assert.match(line, /couldn't load/);
    assert.match(line, /Reload the page/);
  });
});
