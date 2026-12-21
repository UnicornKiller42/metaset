// XMP packets on fonts (the font, its descriptor or its font file) and on
// annotation appearance streams: every save leaves them out, as it does the
// packets on placed drawings and pages, and the report counts them in the
// same note.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages, stream } from './helpers.js';

const XMP = `<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>Font Person</rdf:li></rdf:Seq></dc:creator></rdf:Description>
</rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

// A page with two fonts whose font file and descriptor carry a packet, a
// third font without one, and a stamp whose appearance carries a packet and
// uses one of the fonts again.
function fontPdf({ fonts = true, stamp = true } = {}) {
  const fontRes = fonts ? '/Font << /F1 60 0 R /F2 62 0 R /F3 64 0 R >>' : '/Font << /F3 64 0 R >>';
  const ps = pages(['Fonts']).map(([n, b]) => (n === 3
    ? [n, b.replace('/Type /Page', stamp ? '/Type /Page /Annots [70 0 R]' : '/Type /Page').replace(/\/Font << [^>]* >>/, fontRes)]
    : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      [60, '<< /Type /Font /Subtype /TrueType /BaseFont /Demo /FontDescriptor 61 0 R >>'],
      [61, '<< /Type /FontDescriptor /FontName /Demo /Flags 32 /FontFile2 66 0 R >>'],
      [62, '<< /Type /Font /Subtype /Type0 /BaseFont /DemoCID /DescendantFonts [63 0 R] >>'],
      [63, '<< /Type /Font /Subtype /CIDFontType2 /BaseFont /DemoCID /FontDescriptor << /Type /FontDescriptor /FontName /DemoCID /Metadata 67 0 R >> >>'],
      [64, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'],
      [66, stream('/Length1 4 /Metadata 67 0 R', 'font')],
      [67, stream('/Type /Metadata /Subtype /XML', XMP)],
      [70, '<< /Type /Annot /Subtype /Stamp /Rect [0 0 10 10] /AP << /N 71 0 R >> >>'],
      [71, stream('/Type /XObject /Subtype /Form /BBox [0 0 10 10] /Metadata 67 0 R /Resources << /Font << /F1 60 0 R >> >>', 'BT /F1 5 Tf (x) Tj ET')],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'drawing-xmp');

describe('XMP on fonts and annotation appearances', () => {
  test('is reported, each font and annotation once', () => {
    const w = find(fontPdf());
    assert.ok(w, 'a drawing-xmp warning');
    assert.equal(w.count, 3);
    assert.equal(w.fonts, 2);
    assert.equal(w.annotations, 1);
    assert.equal(w.drawings, 0);
    assert.equal(w.pages, 0);
    assert.equal(w.dropped, true);
    assert.equal(w.message, "2 fonts and 1 annotation's appearance have their own XMP metadata; metaset leaves it out of the new copy.");
    assert.equal(find(fontPdf({ stamp: false })).message, '2 fonts have their own XMP metadata; metaset leaves it out of the new copy.');
    // The stamp's appearance uses a font with a packet too: it counts.
    assert.equal(find(fontPdf({ fonts: false })).message, "1 font and 1 annotation's appearance have their own XMP metadata; metaset leaves it out of the new copy.");
  });

  test('is left out of the new copy, and the read-back no longer reports it', () => {
    const out = writeMetadata(fontPdf(), {});
    assert.equal(Buffer.from(out).includes('Font Person'), false);
    assert.equal(find(out), undefined);
  });

  test('the UI names it, and the new copy no longer has it', async () => {
    const doc = await openFile('fonts.pdf', fontPdf());
    const note = doc.hidden.find((n) => n.type === 'drawing-xmp');
    assert.match(note.text, /^2 fonts and an annotation's appearance in this PDF carry their own XMP metadata, which can name/);
    assert.equal(note.dropped, true);
    const after = doc.reread(doc.write({}));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['XMP metadata on pages, drawings, fonts and annotations']);
  });
});
