// OpenDocument files link to files on the author's computer or network in
// content.xml and styles.xml: hyperlinks (text:a), linked pictures
// (draw:image), sections (text:section-source) and linked sheets and cell
// ranges (table:table-source, table:cell-range-source). metaset never
// reported these full paths nor shortened them, while Office links get both.
// Now they get the same "local-file-links" note, and "Remove everything"
// shortens them to the file name; links inside the package and web links
// stay byte for byte, as does every other save.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
  + 'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const content = (body) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body>${body}</office:body></office:document-content>`;
const styles = (inner) => `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${NS} office:version="1.3"><office:master-styles>${inner}</office:master-styles></office:document-styles>`;
const pkg = (mime, c, s = styles('')) => writeZip([
  { name: 'mimetype', data: mime, method: 0 },
  { name: 'content.xml', data: c },
  { name: 'styles.xml', data: s },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/>\n</manifest:manifest>` },
]);
const ODT = 'application/vnd.oasis.opendocument.text';
const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

const ODT_BODY = '<office:text>'
  + '<text:p><text:a xlink:type="simple" xlink:href="file:///D:/Projekte/jdoe/Budget%202026.ods#Sheet2">budget</text:a></text:p>'
  + '<text:p><text:a xlink:type="simple" xlink:href="https://example.com/report">web</text:a></text:p>'
  + '<text:p><text:a xlink:type="simple" xlink:href="../shared/notes.odt">relative</text:a></text:p>'
  + '<draw:frame><draw:image xlink:href="Pictures/100000000000.png" xlink:type="simple"/></draw:frame>'
  + '<draw:frame><draw:image xlink:href="/home/jdoe/Pictures/logo#1.png" xlink:type="simple"/></draw:frame>'
  + '<text:section text:name="S1"><text:section-source xlink:href="\\\\fileserver\\team\\jdoe\\chapter.odt" text:section-name="Intro"/></text:section>'
  + '</office:text>';
const ODT_STYLES = styles('<style:master-page style:name="Standard"><style:header><text:p><text:a xlink:href="C:\\Users\\jdoe\\Desktop\\logo.odt">h</text:a></text:p></style:header></style:master-page>');

test('odt: local links in content.xml and styles.xml are reported like Office links', () => {
  const w = note(pkg(ODT, content(ODT_BODY), ODT_STYLES));
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 4);
  assert.equal(w.pictures, 1);
  assert.deepEqual(w.parts, ['content.xml', 'styles.xml']);
  assert.deepEqual(w.targets, ['/home/jdoe/Pictures/logo#1.png', 'C:\\Users\\jdoe\\Desktop\\logo.odt', 'D:/Projekte/jdoe/Budget 2026.ods#Sheet2', '\\\\fileserver\\team\\jdoe\\chapter.odt']);
  assert.match(w.message, /^3 links point to files and 1 picture keeps the path of the file it was inserted from on the computer this was made on \(.*\); "Remove everything" shortens them to the file name\.$/);
});

test('odt: Remove everything shortens them to the file name; package and web links stay', () => {
  const input = pkg(ODT, content(ODT_BODY), ODT_STYLES);
  const out = writeOdfMetadata(input, {}, { removeAll: true });
  const c = part(out, 'content.xml');
  const s = part(out, 'styles.xml');
  assert.ok(!c.includes('jdoe') && !s.includes('jdoe'), c + s);
  assert.match(c, /xlink:href="Budget%202026\.ods#Sheet2"/);
  assert.match(c, /xlink:href="logo#1\.png"/);
  assert.match(c, /<text:section-source xlink:href="chapter\.odt" text:section-name="Intro"\/>/);
  assert.match(s, /xlink:href="logo\.odt"/);
  assert.equal(c, content(ODT_BODY)
    .replace('file:///D:/Projekte/jdoe/Budget%202026.ods#Sheet2', 'Budget%202026.ods#Sheet2')
    .replace('/home/jdoe/Pictures/logo#1.png', 'logo#1.png')
    .replace('\\\\fileserver\\team\\jdoe\\chapter.odt', 'chapter.odt'));
  assert.ok(c.includes('xlink:href="https://example.com/report"') && c.includes('xlink:href="../shared/notes.odt"') && c.includes('xlink:href="Pictures/100000000000.png"'));
  assert.equal(note(out), undefined);
});

test('ods: linked sheets and cell ranges are reported and shortened', () => {
  const body = '<office:spreadsheet><table:table table:name="Data">'
    + '<table:table-source xlink:type="simple" xlink:href="file:///home/jdoe/finance/q3.ods" table:table-name="Q3" table:mode="copy-all"/>'
    + '<table:table-row><table:table-cell><table:cell-range-source table:name="R1" xlink:href="file://fileserver/share/jdoe/q4.xlsx" table:filter-name="Calc MS Excel 2007 XML" table:last-column-spanned="3" table:last-row-spanned="5"/></table:table-cell></table:table-row>'
    + '<table:table-row><table:table-cell><text:p><text:a xlink:href="./Sheet2.ods">here</text:a><text:a xlink:href="http://example.org/x">web</text:a></text:p></table:table-cell></table:table-row>'
    + '</table:table></office:spreadsheet>';
  const input = pkg(ODS, content(body));
  const w = note(input);
  assert.equal(w?.count, 2);
  assert.deepEqual(w.targets, ['/home/jdoe/finance/q3.ods', '\\\\fileserver/share/jdoe/q4.xlsx']);
  const c = part(writeOdfMetadata(input, {}, { removeAll: true }), 'content.xml');
  assert.ok(!c.includes('jdoe'), c);
  assert.match(c, /<table:table-source xlink:type="simple" xlink:href="q3\.ods" table:table-name="Q3"/);
  assert.match(c, /table:name="R1" xlink:href="q4\.xlsx"/);
  assert.ok(c.includes('xlink:href="./Sheet2.ods"') && c.includes('xlink:href="http://example.org/x"'));
});

test('other saves keep local links byte for byte; files without them are not reported', () => {
  const input = pkg(ODT, content(ODT_BODY), ODT_STYLES);
  const out = writeOdfMetadata(input, { title: 'x' });
  assert.equal(part(out, 'content.xml'), content(ODT_BODY));
  assert.equal(part(out, 'styles.xml'), ODT_STYLES);
  const plain = pkg(ODT, content('<office:text><text:p><text:a xlink:href="https://example.com/a">a</text:a><draw:image xlink:href="Pictures/a.png"/></text:p></office:text>'));
  assert.equal(note(plain), undefined);
  const kept = writeOdfMetadata(plain, {}, { removeAll: true });
  assert.equal(part(kept, 'content.xml'), part(plain, 'content.xml'));
});
