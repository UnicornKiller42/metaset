// Patch 48 let embedded objects sit at any depth, so any meta.xml, content.xml
// or styles.xml two or more folders down counted as one. A Basic module named
// Meta (Basic/Standard/Meta.xml) was then named as an embedded object, and
// Remove everything replaced the macro with an empty meta.xml. Macros,
// dialogs, the UI configuration, pictures and thumbnails are not objects, at
// any depth; objects inside objects still are.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const module = (name) => `<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">\n<script:module xmlns:script="http://openoffice.org/2000/script" script:name="${name}" script:language="StarBasic">Sub Main\n  MsgBox &quot;hi&quot;\nEnd Sub\n</script:module>`;
const meta = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS}><office:meta><meta:initial-creator>Nested First</meta:initial-creator></office:meta></office:document-meta>`;
const OTHER = {
  'Basic/Standard/Meta.xml': module('Meta'),
  'Basic/Standard/Styles.xml': module('Styles'),
  'Dialogs/Standard/content.xml': '<dlg:window xmlns:dlg="http://openoffice.org/2000/dialog"/>',
  'Configurations2/accelerator/meta.xml': '<x/>',
  'Pictures/Object 1/meta.xml': 'not xml',
};
const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  ...Object.entries(OTHER).map(([name, data]) => ({ name, data })),
  { name: 'Object 1/Object 1/meta.xml', data: meta },
]);
const textOf = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

test('macros, dialogs, configuration and pictures are not named as objects', () => {
  const w = readOdfMetadata(odt()).warnings.find((x) => x.type === 'odf-objects');
  assert.deepEqual(w.parts, ['Object 1/Object 1/']);
});

test('Remove everything keeps them byte for byte', () => {
  const out = writeOdfMetadata(odt(), {}, { removeAll: true });
  for (const [name, data] of Object.entries(OTHER)) assert.equal(textOf(out, name), data, name);
  assert.ok(!textOf(out, 'Object 1/Object 1/meta.xml').includes('Nested'));
});
