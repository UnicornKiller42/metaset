// A custom field in meta.xml keeps its type (meta:value-type) while a new
// value fits it, and becomes text otherwise. The check took anything
// JavaScript reads as a number as a float (0x1F, 0b101, 0o17) and anything
// it reads as a date as a date ("2024-03-05 10:00", with a space and no
// seconds), so the copy held a float or date LibreOffice can't read. A value
// now keeps the type only in the form the type is written in.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"';
const field = (name, type, v) => `<meta:user-defined meta:name="${name}" meta:value-type="${type}">${v}</meta:user-defined>`;
const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="${MIME}"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>`, method: 8 },
  { name: 'meta.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta>${field('Budget', 'float', '1200')}${field('Due', 'date', '2024-01-01T00:00:00')}</office:meta></office:document-meta>`, method: 8 },
]);
const typeAfter = (changes) => {
  const out = writeOdfMetadata(odt(), changes);
  const meta = new TextDecoder().decode(readZip(out).entries.find((e) => e.name === 'meta.xml').read());
  return Object.fromEntries([...meta.matchAll(/meta:name="(\w+)" meta:value-type="(\w+)">([^<]*)</g)].map((m) => [m[1], `${m[2]} ${m[3]}`]));
};

test('a number in hex, binary or octal makes a float field text', () => {
  for (const v of ['0x1F', '0b101', '0o17']) assert.equal(typeAfter({ 'custom: Budget': v }).Budget, `string ${v}`);
});

test('numbers as a float is written keep the type', () => {
  for (const v of ['1500', '-2.5', '.5', '1e3', '+7']) assert.equal(typeAfter({ 'custom: Budget': v }).Budget, `float ${v}`);
});

test('a date with a space or without seconds makes a date field text', () => {
  for (const v of ['2024-03-05 10:00', '2024-03-05T10:00']) assert.equal(typeAfter({ 'custom: Due': v }).Due, `string ${v}`);
});

test('dates as a date is written keep the type', () => {
  for (const v of ['2024-03-05', '2024-03-05T10:00:00', '2024-03-05T10:00:00.5Z', '2024-03-05T10:00:00+01:00']) {
    assert.equal(typeAfter({ 'custom: Due': v }).Due, `date ${v}`);
  }
});
