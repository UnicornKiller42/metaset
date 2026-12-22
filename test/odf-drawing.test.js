// OpenDocument drawings (.odg, application/vnd.oasis.opendocument.graphics)
// open as drawings, not as text documents: their meta.xml, the printer in
// settings.xml, links to local files (draw:image, draw:a, style pictures),
// embedded objects and the thumbnail are shown and cleaned as in .odt, .ods
// and .odp files, and the copy is saved as .odg, its mimetype entry first
// and stored. The files are built here from a few strings.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata } from '../src/odf.js';
import { detectKind, openFile, saveName, hiddenNotes, openErrorText, UnsupportedError } from '../src/ui-formats.js';
import { checkGone } from '../src/verify.js';
import * as m from '../src/ui-model.js';

const GRAPHICS = 'application/vnd.oasis.opendocument.graphics';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" '
  + 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
  + 'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const META = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta>`
  + '<meta:generator>LibreOffice/7.6.4.1$Linux_X86_64 LibreOffice_project/e19e193f88cd6c0525a17fb7a176ed8e6a3e2aa1</meta:generator>'
  + '<meta:initial-creator>Jane Q Doe</meta:initial-creator><dc:creator>Jim Roe</dc:creator><dc:title>Floor plan</dc:title>'
  + '<meta:creation-date>2024-05-03T10:20:30</meta:creation-date><meta:document-statistic meta:object-count="3"/></office:meta></office:document-meta>';
const CONTENT = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:drawing><draw:page draw:name="page1">`
  + '<draw:frame><draw:image xlink:href="file:///C:/Users/jdoe/Pictures/sofa.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>'
  + '<draw:a xlink:type="simple" xlink:href="file:///home/jqdoe/Plans/kitchen.odg"><draw:custom-shape/></draw:a>'
  + '<draw:frame><draw:object xlink:href="./Object 1" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>'
  + '<office:annotation><dc:creator>Carla Commenter</dc:creator><text:p>Wider door</text:p></office:annotation>'
  + '</draw:page></office:drawing></office:body></office:document-content>';
const STYLES = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${NS} office:version="1.3"><office:styles>`
  + '<draw:fill-image draw:name="Tiles" xlink:href="/Users/qmarlowe/Desktop/tiles.jpg" xlink:type="simple"/></office:styles></office:document-styles>';
const SETTINGS = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings">`
  + '<config:config-item config:name="PrinterName" config:type="string">PLOTTER-ARCH-2</config:config-item>'
  + '<config:config-item config:name="PrinterSetup" config:type="base64Binary">UExPVFRFUi1BUkNILTI=</config:config-item>'
  + '<config:config-item config:name="PrintReversed" config:type="boolean">false</config:config-item></config:config-item-set></office:settings></office:document-settings>';
const OBJECT_META = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta><meta:initial-creator>Olga Object</meta:initial-creator></office:meta></office:document-meta>`;
const MANIFEST = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${GRAPHICS}"/>
 <manifest:file-entry manifest:full-path="Thumbnails/thumbnail.png" manifest:media-type="image/png"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="Object 1/" manifest:media-type="application/vnd.oasis.opendocument.chart"/>
 <manifest:file-entry manifest:full-path="Object 1/meta.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

// A drawing. mimetype: false leaves the mimetype entry out.
const odg = ({ mimetype = true } = {}) => writeZip([
  ...(mimetype ? [{ name: 'mimetype', data: GRAPHICS, method: 0 }] : []),
  { name: 'content.xml', data: CONTENT },
  { name: 'styles.xml', data: STYLES },
  { name: 'meta.xml', data: META },
  { name: 'settings.xml', data: SETTINGS },
  { name: 'Object 1/meta.xml', data: OBJECT_META },
  { name: 'Thumbnails/thumbnail.png', data: PNG, method: 0 },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);

const td = new TextDecoder();
const entries = (bytes) => readZip(bytes).entries;
const text = (bytes, name) => td.decode(entries(bytes).find((e) => e.name === name).read());
const has = (bytes, name) => entries(bytes).some((e) => e.name === name);
const ascii = (bytes, a, b) => String.fromCharCode(...bytes.subarray(a, b));

describe('an OpenDocument drawing (.odg)', () => {
  test('opens as a drawing, by its mimetype whatever its name', async () => {
    assert.equal(readOdfMetadata(odg()).kind, 'odg');
    assert.equal(detectKind('Plan.odg', odg()), 'odf');
    for (const name of ['Plan.odg', 'Plan.ODG', 'Plan.zip', 'Plan.odt']) assert.equal((await openFile(name, odg())).kind, 'odg', name);
  });

  test('without a mimetype entry, the .odg ending says it is a drawing', async () => {
    assert.equal(detectKind('Plan.odg', odg({ mimetype: false })), 'odf');
    assert.equal((await openFile('Plan.odg', odg({ mimetype: false }))).kind, 'odg');
  });

  test('its meta.xml is shown with the OpenDocument fields', async () => {
    const doc = await openFile('Plan.odg', odg());
    assert.equal(doc.values.creator, 'Jane Q Doe');
    assert.equal(doc.values.lastModifiedBy, 'Jim Roe');
    assert.equal(doc.values.title, 'Floor plan');
    assert.deepEqual(m.fieldsFor('odg'), m.fieldsFor('odt'));
    assert.deepEqual(m.fieldList('odg', doc.values).map((f) => f.key), m.fieldList('odt', doc.values).map((f) => f.key));
  });

  test('the printer, local links, embedded objects and thumbnail are reported', () => {
    const w = Object.fromEntries(readOdfMetadata(odg()).warnings.map((x) => [x.type, x]));
    assert.deepEqual(w.printer.printers, ['PLOTTER-ARCH-2']);
    assert.equal(w['local-file-links'].count, 3);
    assert.equal(w['local-file-links'].pictures, 2);
    assert.deepEqual(w['local-file-links'].targets, ['/Users/qmarlowe/Desktop/tiles.jpg', '/home/jqdoe/Plans/kitchen.odg', 'C:/Users/jdoe/Pictures/sofa.png']);
    assert.deepEqual(w['odf-objects'].names, ['Olga Object']);
    assert.deepEqual(w.thumbnail.parts, ['Thumbnails/thumbnail.png']);
    assert.deepEqual(w['comment-authors'].names, ['Carla Commenter']);
  });

  test('its notes read as for the other OpenDocument files', () => {
    const warnings = readOdfMetadata(odg()).warnings;
    assert.deepEqual(hiddenNotes(warnings, 'odg'), hiddenNotes(warnings, 'odt'));
  });

  test('the copy is saved as .odg, with the mimetype entry first and stored', async () => {
    assert.equal(saveName('Plan.odg', 'odg'), 'Plan.odg');
    assert.equal(saveName('Plan.ODG', 'odg'), 'Plan.ODG');
    assert.equal(saveName('Plan.otg', 'odg'), 'Plan.otg');
    assert.equal(saveName('Plan.zip', 'odg'), 'Plan.zip.odg');
    assert.equal(saveName('Plan.odt', 'odg'), 'Plan.odg');
    assert.equal(saveName('Plan.odg', 'odt'), 'Plan.odt');
    const doc = await openFile('Plan.odg', odg());
    const out = doc.write({ info: { creator: 'A. Person' }, fixes: { thumbnail: { on: true } } });
    const first = entries(out)[0];
    assert.equal(first.name, 'mimetype');
    assert.equal(first.method, 0);
    assert.equal(ascii(out, 30, 38), 'mimetype');
    assert.equal(ascii(out, 38, 38 + GRAPHICS.length), GRAPHICS);
    assert.equal(detectKind('Plan.odg', out), 'odf');
    assert.doesNotMatch(text(out, 'settings.xml'), /PLOTTER-ARCH-2/);
    assert.equal(has(out, 'Thumbnails/thumbnail.png'), false);
    assert.doesNotMatch(text(out, 'META-INF/manifest.xml'), /Thumbnails/);
  });

  test('"Remove everything" shortens the links and leaves out the object\'s metadata', async () => {
    const doc = await openFile('Plan.odg', odg());
    const out = doc.write({ info: {}, removeAll: true });
    const content = text(out, 'content.xml');
    assert.match(content, /<draw:image xlink:href="sofa\.png"/);
    assert.match(content, /xlink:href="kitchen\.odg"/);
    assert.match(content, /xlink:href="\.\/Object 1"/);
    assert.match(text(out, 'styles.xml'), /xlink:href="tiles\.jpg"/);
    assert.doesNotMatch(text(out, 'Object 1/meta.xml'), /Olga Object/);
    assert.match(content, /<dc:creator>Author<\/dc:creator>/);
  });

  test('the read-back check reads the copy as a drawing and finds the old values gone', async () => {
    const doc = await openFile('Plan.odg', odg());
    const out = doc.write({ info: { creator: 'A. Person', lastModifiedBy: null, title: null } });
    const after = doc.reread(out);
    assert.equal(after.values.creator, 'A. Person');
    assert.equal(after.values.lastModifiedBy, undefined);
    const items = m.oldValuesToCheck(m.fieldList('odg', doc.values), doc.raw, after.values, doc.extra, doc.older);
    const terms = [...new Set(items.flatMap((i) => i.terms))];
    assert.ok(terms.includes('Jane Q Doe') && terms.includes('Jim Roe') && terms.includes('Floor plan'), terms.join(' | '));
    for (const r of checkGone(out, terms)) assert.deepEqual(r.found, [], r.value);
  });

  test('the page names the kind and the file chooser takes .odg', () => {
    const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
    assert.match(app, /odg: 'OpenDocument drawing'/);
    const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
    const accept = html.match(/id="file-input"[\s\S]*?accept="([^"]*)"/)[1].split(',');
    assert.ok(accept.includes('.odg'));
    assert.ok(accept.includes(GRAPHICS));
  });

  test('the README says drawings are supported', () => {
    const readme = readFileSync(new URL('../README.md', import.meta.url), 'utf8');
    assert.match(readme, /\*\*OpenDocument\.\*\* In \.odt, \.ods, \.odp and \.odg files/);
    assert.doesNotMatch(readme, /not drawings/);
  });

  test('a flat drawing (.fodg) is still refused, now with a way out', async () => {
    const flat = new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8"?>\n<office:document ${NS} office:version="1.3" office:mimetype="${GRAPHICS}"><office:body/></office:document>`);
    const err = await openFile('Plan.fodg', flat).then(() => null, (e) => e);
    assert.ok(err instanceof UnsupportedError);
    const line = openErrorText(err, flat.length);
    assert.match(line, /flat OpenDocument drawing \(\.fodg\)/);
    assert.match(line, /save it as \.odg/);
    assert.doesNotMatch(line, /not drawings/);
  });

  test('the error for other files names .odg', () => {
    assert.match(openErrorText(new UnsupportedError('unknown'), 10), /OpenDocument \(\.odt, \.ods, \.odp, \.odg\)/);
  });
});
