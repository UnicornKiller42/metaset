// The revision number (meta:editing-cycles) and a time spent editing typed
// as minutes (meta:editing-duration) were written through JavaScript's
// Number, so a long whole number lost its last digits, and one of 22 digits
// or more was written in exponent form, as 1.2345678901234568e+23 or
// PT1.2345678901234568e+23M, which is neither an xsd:nonNegativeInteger nor
// an xsd:duration. The digits are now written as typed, without leading zeros.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const META = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta><meta:editing-cycles>3</meta:editing-cycles><meta:editing-duration>PT5M</meta:editing-duration></office:meta></office:document-meta>`;
const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'meta.xml', data: META },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
]);
const metaOf = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'meta.xml').read());

test('a long revision number is written digit for digit', () => {
  for (const [typed, written] of [['123456789012345678901234', '123456789012345678901234'], ['12345678901234567', '12345678901234567'], [' 0042 ', '42'], ['000', '0']]) {
    const m = metaOf(writeOdfMetadata(odt(), { revision: typed }));
    assert.ok(m.includes(`<meta:editing-cycles>${written}</meta:editing-cycles>`), m);
  }
});

test('a long number of minutes is written digit for digit', () => {
  for (const [typed, written] of [['123456789012345678901234', 'PT123456789012345678901234M'], ['0090', 'PT90M'], ['0', 'PT0M']]) {
    const m = metaOf(writeOdfMetadata(odt(), { editingDuration: typed }));
    assert.ok(m.includes(`<meta:editing-duration>${written}</meta:editing-duration>`), m);
  }
});
