// OpenDocument: the document fields that show who wrote, saved or printed
// the file (text:initial-creator, text:creator, text:printed-by) keep the
// name in content.xml after "Remove everything" takes it out of meta.xml.
// They are noted with the author and sender fields. The files are built
// here; nothing is downloaded.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';
import { openFile } from '../src/ui-formats.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';
const META = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><meta:initial-creator>Wren Writer</meta:initial-creator><dc:creator>Sid Saver</dc:creator><meta:printed-by>Pia Printer</meta:printed-by></office:meta></office:document-meta>`;
const body = (inner) => `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:body><office:text>${inner}</office:text></office:body></office:document-content>`;
const FIELDS = '<text:p>By <text:initial-creator>Wren Writer</text:initial-creator>, saved by <text:creator text:fixed="false">Sid Saver</text:creator>, printed by <text:printed-by>Pia Printer</text:printed-by>.</text:p>';
const NOTES = '<text:p>x<office:annotation><dc:creator>Cy Commenter</dc:creator></office:annotation></text:p>'
  + '<text:tracked-changes><text:changed-region><text:insertion><office:change-info><dc:creator>Tia Tracker</dc:creator><dc:date>2024-01-01T00:00:00</dc:date></office:change-info></text:insertion></text:changed-region></text:tracked-changes>';

function odt(content) {
  return writeZip([
    { name: 'mimetype', data: 'application/vnd.oasis.opendocument.text', method: 0 },
    { name: 'content.xml', data: content },
    { name: 'meta.xml', data: META },
    { name: 'META-INF/manifest.xml', data: '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>' },
  ]);
}
const td = new TextDecoder();
const text = (bytes, name) => td.decode(readZip(bytes).entries.find((e) => e.name === name).read());
const warning = (bytes, type) => readOdfMetadata(bytes).warnings.find((w) => w.type === type);

describe('document fields that show a person', () => {
  test('are noted with the names they show', () => {
    const w = warning(odt(body(FIELDS)), 'odf-author-fields');
    assert.equal(w.count, 3);
    assert.deepEqual(w.names, ['Wren Writer', 'Sid Saver', 'Pia Printer']);
    assert.deepEqual(w.parts, ['content.xml']);
  });

  test('stay in the text after remove everything, while meta.xml loses them', () => {
    const out = writeOdfMetadata(odt(body(FIELDS)), {}, { removeAll: true });
    assert.doesNotMatch(text(out, 'meta.xml'), /Wren Writer|Sid Saver|Pia Printer/);
    assert.match(text(out, 'content.xml'), /Wren Writer.*Sid Saver.*Pia Printer/);
    assert.equal(warning(out, 'odf-author-fields').count, 3);
  });

  test('the names on comments and tracked changes are not counted as fields', () => {
    assert.equal(warning(odt(body(NOTES)), 'odf-author-fields'), undefined);
    const other = body(NOTES).replace(/xmlns:dc=/, 'xmlns:purl=').replace(/dc:creator/g, 'purl:creator');
    assert.equal(warning(odt(other), 'odf-author-fields'), undefined);
    const w = warning(odt(body(FIELDS + NOTES)), 'odf-author-fields');
    assert.equal(w.count, 3);
    assert.ok(!w.names.includes('Cy Commenter') && !w.names.includes('Tia Tracker'));
  });

  test('the page names them and says metaset keeps them', async () => {
    const doc = await openFile('a.odt', odt(body(FIELDS)));
    const n = doc.hidden.find((x) => x.type === 'odf-author-fields');
    assert.match(n.text, /3 fields in the text show the author, who saved or printed the file last, or the sender/);
    assert.match(n.text, /Wren Writer/);
    assert.match(n.text, /keeps/);
  });
});
