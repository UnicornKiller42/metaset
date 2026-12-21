// XMP packets on placed drawings (form XObjects) and on pages: a PDF or
// Illustrator file placed in InDesign keeps its own packet, with its author.
// The save leaves them out, and the report says so, as it does for images.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';
import { makePdf, pages, stream } from './helpers.js';

const XMP = `<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>Placed Person</rdf:li></rdf:Seq></dc:creator></rdf:Description>
</rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

// One page with its own packet and a placed drawing with its own; the
// drawing holds a second drawing with a packet too.
function placedPdf({ page = true } = {}) {
  const ps = pages(['Placed']).map(([n, b]) => (n === 3
    ? [n, b.replace('/Type /Page', page ? '/Type /Page /Metadata 52 0 R' : '/Type /Page').replace('/Resources <<', '/Resources << /XObject << /Fm1 50 0 R >>')]
    : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      [50, stream('/Type /XObject /Subtype /Form /BBox [0 0 10 10] /Metadata 51 0 R /Resources << /XObject << /Fm2 53 0 R >> >>', '/Fm2 Do')],
      [51, stream('/Type /Metadata /Subtype /XML', XMP)],
      [52, stream('/Type /Metadata /Subtype /XML', XMP)],
      [53, stream('/Type /XObject /Subtype /Form /BBox [0 0 10 10] /Metadata 51 0 R', '0 0 m 10 10 l S')],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'drawing-xmp');

describe('XMP on pages and placed drawings', () => {
  test('is reported, counted once per drawing and page', () => {
    const w = find(placedPdf());
    assert.ok(w, 'a drawing-xmp warning');
    assert.equal(w.count, 3);
    assert.equal(w.drawings, 2);
    assert.equal(w.pages, 1);
    assert.equal(w.dropped, true);
    assert.equal(w.message, '2 placed drawings and 1 page have their own XMP metadata; metaset leaves it out of the new copy.');
  });

  test('is left out of the new copy, and the read-back no longer reports it', () => {
    const out = writeMetadata(placedPdf(), {});
    assert.equal(Buffer.from(out).includes('Placed Person'), false);
    assert.equal(find(out), undefined);
  });

  test('the UI names it, and the new copy no longer has it', async () => {
    const doc = await openFile('layout.pdf', placedPdf({ page: false }));
    const note = doc.hidden.find((n) => n.type === 'drawing-xmp');
    assert.match(note.text, /^2 placed drawings in this PDF carry their own XMP metadata/);
    assert.equal(note.dropped, true);
    const after = doc.reread(doc.write({}));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['XMP metadata on pages, drawings, fonts and annotations']);
  });
});
