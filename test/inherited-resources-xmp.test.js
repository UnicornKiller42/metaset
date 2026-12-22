// A page can leave out /Resources and take them from the page tree above it
// (the Pages node), as some writers do for every page. The images and
// placed drawings named there are the page's own: their XMP packets are
// reported as those of a page with its own resources are.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, stream } from './helpers.js';

const XMP = '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>Image Maker</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta>';

// Resources on the page itself, or on the Pages node above it.
function imagePdf(onPage) {
  const res = '/Resources << /XObject << /Im1 6 0 R /Fm1 8 0 R >> >>';
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      [2, `<< /Type /Pages /Kids [3 0 R] /Count 1 ${onPage ? '' : res} >>`],
      [3, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R ${onPage ? res : ''} >>`],
      [4, stream('', 'q 10 0 0 10 0 0 cm /Im1 Do Q /Fm1 Do')],
      [6, stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Metadata 7 0 R', '\x80')],
      [7, stream('/Type /Metadata /Subtype /XML', XMP)],
      [8, stream('/Type /XObject /Subtype /Form /BBox [0 0 10 10] /Metadata 7 0 R', '0 0 m 10 10 l S')],
    ],
    trailer: '/Root 1 0 R',
  }]);
}

const types = (pdf) => readMetadata(pdf).warnings.map((w) => w.type).filter((t) => t === 'image-xmp' || t === 'drawing-xmp').sort();

test('XMP on images and drawings in inherited resources is reported', () => {
  assert.deepEqual(types(imagePdf(true)), ['drawing-xmp', 'image-xmp']);
  assert.deepEqual(types(imagePdf(false)), ['drawing-xmp', 'image-xmp']);
});

test('and the saved copy no longer has it', () => {
  const out = writeMetadata(imagePdf(false), {});
  assert.deepEqual(types(out), []);
  assert.ok(!Buffer.from(out).toString('latin1').includes('Image Maker'));
});
