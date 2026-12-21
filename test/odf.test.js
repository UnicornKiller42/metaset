// OpenDocument (.odt, .ods, .odp): meta.xml, the printer in settings.xml,
// the thumbnail, pictures, and the names on comments and tracked changes.
// The files are built here from a few strings; nothing is downloaded.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readZip, writeZip, crc32 } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';
import { detectKind, openFile, saveName, hiddenNotes, hiddenGone, openErrorText, UnsupportedError } from '../src/ui-formats.js';
import { checkGone } from '../src/verify.js';
import * as m from '../src/ui-model.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xlink="http://www.w3.org/1999/xlink"';
const TEXT_NS = 'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';

const META = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-meta ${NS} office:version="1.3"><office:meta><meta:creation-date>2024-05-03T10:20:30.123456789</meta:creation-date><dc:date>2024-06-01T08:00:00</dc:date><meta:editing-duration>PT1H2M3S</meta:editing-duration><meta:editing-cycles>7</meta:editing-cycles><meta:generator>LibreOffice/7.6.4.1$MacOSX_AARCH64 LibreOffice_project/e19e193f88cd6c0525a17fb7a176ed8e6a3e2aa1</meta:generator><meta:initial-creator>Jane Q Doe</meta:initial-creator><dc:creator>Jim Roe</dc:creator><meta:print-date>2024-05-20T09:00:00</meta:print-date><meta:printed-by>Pat Printer</meta:printed-by><dc:title>Offer letter</dc:title><dc:subject>Hiring</dc:subject><dc:description>Draft for Acme</dc:description><meta:keyword>offer</meta:keyword><meta:keyword>acme</meta:keyword><dc:language>en-GB</dc:language><meta:template xlink:type="simple" xlink:actuate="onRequest" xlink:title="Acme Letterhead" xlink:href="file:///home/jqdoe/Templates/acme.ott" meta:date="2023-01-01T00:00:00"/><meta:user-defined meta:name="Client" meta:value-type="string">Globex Corp</meta:user-defined><meta:user-defined meta:name="Budget" meta:value-type="float">1200</meta:user-defined><meta:document-statistic meta:page-count="1" meta:word-count="12"/></office:meta></office:document-meta>`;

const CONTENT = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content ${NS} ${TEXT_NS} office:version="1.3"><office:body><office:text><text:tracked-changes><text:changed-region xml:id="ct1" text:id="ct1"><text:insertion><office:change-info><dc:creator>Tracy Tracker</dc:creator><dc:date>2024-05-04T11:00:00</dc:date></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p>Dear Sam,<office:annotation office:name="__Annotation__1"><dc:creator>Carla Commenter</dc:creator><dc:date>2024-05-05T12:00:00</dc:date><meta:creator-initials>CC</meta:creator-initials><text:p>Check the salary</text:p></office:annotation>we are glad<office:annotation-end office:name="__Annotation__1"/>.</text:p></office:text></office:body></office:document-content>`;

const SETTINGS = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="PrinterName" config:type="string">FINANCE-PRN-07</config:config-item><config:config-item config:name="PrinterSetup" config:type="base64Binary">RklOQU5DRS1QUk4tMDdqZG9l</config:config-item><config:config-item config:name="PrintReversed" config:type="boolean">false</config:config-item></config:config-item-set></office:settings></office:document-settings>`;

const STYLES = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles ${NS} office:version="1.3"><office:styles/></office:document-styles>`;

const manifest = (mime, extra = '') => `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${mime}"/>
 <manifest:file-entry manifest:full-path="Thumbnails/thumbnail.png" manifest:media-type="image/png"/>
 <manifest:file-entry manifest:full-path="Pictures/photo.png" manifest:media-type="image/png"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>
${extra}</manifest:manifest>`;

// A tiny PNG, with a tEXt chunk naming its author when `text` is given.
function png(text) {
  const chunk = (type, data) => {
    const body = new Uint8Array([...Buffer.from(type, 'latin1'), ...data]);
    const out = new Uint8Array(12 + data.length);
    new DataView(out.buffer).setUint32(0, data.length);
    out.set(body, 4);
    new DataView(out.buffer).setUint32(8 + data.length, crc32(body));
    return out;
  };
  const ihdr = new Uint8Array(13);
  new DataView(ihdr.buffer).setUint32(0, 1);
  new DataView(ihdr.buffer).setUint32(4, 1);
  ihdr.set([8, 0, 0, 0, 0], 8);
  const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr)];
  if (text) parts.push(chunk('tEXt', Buffer.from(`Author\0${text}`, 'latin1')));
  parts.push(chunk('IDAT', new Uint8Array([0x78, 0x9c, 0x63, 0x60, 0x00, 0x00, 0x00, 0x02, 0x00, 0x01])), chunk('IEND', new Uint8Array(0)));
  return new Uint8Array(Buffer.concat(parts));
}

const MIME = { odt: 'application/vnd.oasis.opendocument.text', ods: 'application/vnd.oasis.opendocument.spreadsheet', odp: 'application/vnd.oasis.opendocument.presentation' };

// An ODF package. opts: kind, meta (null: none), content, mimetypeLast,
// signed, encrypted.
function odf({ kind = 'odt', meta = META, content = CONTENT, mimetypeLast = false, signed = false, encrypted = false } = {}) {
  const mime = MIME[kind];
  const enc = encrypted ? ' <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"><manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="AAAA"/></manifest:file-entry>\n' : '';
  let man = manifest(mime, enc);
  if (encrypted) man = man.replace(' <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>\n', '');
  if (meta == null) man = man.replace(' <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>\n', '');
  const items = [
    { name: 'mimetype', data: mime, method: 0 },
    { name: 'content.xml', data: encrypted ? new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]) : content },
    { name: 'styles.xml', data: STYLES },
    ...(meta == null ? [] : [{ name: 'meta.xml', data: meta }]),
    { name: 'settings.xml', data: SETTINGS },
    { name: 'Pictures/photo.png', data: png('Jane Q Doe'), method: 0 },
    { name: 'Thumbnails/thumbnail.png', data: png(), method: 0 },
    { name: 'META-INF/manifest.xml', data: man },
    ...(signed ? [{ name: 'META-INF/documentsignatures.xml', data: '<document-signatures><X509IssuerName>CN=Jane Q Doe</X509IssuerName></document-signatures>' }] : []),
  ];
  if (mimetypeLast) items.push(items.shift());
  return writeZip(items);
}

const td = new TextDecoder();
const entries = (bytes) => readZip(bytes).entries;
const text = (bytes, name) => td.decode(entries(bytes).find((e) => e.name === name).read());
const has = (bytes, name) => entries(bytes).some((e) => e.name === name);
const allText = (bytes) => entries(bytes).map((e) => td.decode(e.read())).join('\n');
const types = (meta) => meta.warnings.map((w) => w.type);

describe('reading an OpenDocument file', () => {
  test('meta.xml fields come out under the Office keys', () => {
    const r = readOdfMetadata(odf());
    assert.equal(r.kind, 'odt');
    assert.deepEqual(r.values, {
      created: '2024-05-03T10:20:30.123456789',
      modified: '2024-06-01T08:00:00',
      editingDuration: 'PT1H2M3S',
      revision: '7',
      Application: 'LibreOffice/7.6.4.1$MacOSX_AARCH64 LibreOffice_project/e19e193f88cd6c0525a17fb7a176ed8e6a3e2aa1',
      creator: 'Jane Q Doe',
      lastModifiedBy: 'Jim Roe',
      lastPrinted: '2024-05-20T09:00:00',
      printedBy: 'Pat Printer',
      title: 'Offer letter',
      subject: 'Hiring',
      description: 'Draft for Acme',
      keywords: 'offer, acme',
      Template: 'file:///home/jqdoe/Templates/acme.ott',
      'custom: Client': 'Globex Corp',
      'custom: Budget': '1200',
    });
    assert.ok(r.extra.some(([, v]) => v === 'Acme Letterhead'));
    assert.ok(r.extra.some(([, v]) => v === 'offer') && r.extra.some(([, v]) => v === 'acme'));
  });

  test('the kind comes from the mimetype', () => {
    assert.equal(readOdfMetadata(odf({ kind: 'ods' })).kind, 'ods');
    assert.equal(readOdfMetadata(odf({ kind: 'odp' })).kind, 'odp');
  });

  test('names, printer, thumbnail and picture data are reported', () => {
    const r = readOdfMetadata(odf());
    const w = (t) => r.warnings.find((x) => x.type === t);
    assert.deepEqual(w('comment-authors').names, ['Carla Commenter']);
    assert.deepEqual(w('tracked-change-authors').names, ['Tracy Tracker']);
    assert.deepEqual(w('tracked-change-authors').parts, ['content.xml']);
    assert.deepEqual(w('printer').printers, ['FINANCE-PRN-07']);
    assert.deepEqual(w('thumbnail').parts, ['Thumbnails/thumbnail.png']);
    assert.deepEqual(w('image-camera-data').parts, ['Pictures/photo.png']);
  });

  test('a signed and a password-protected file each get a note', () => {
    assert.ok(types(readOdfMetadata(odf({ signed: true }))).includes('odf-signature'));
    const enc = readOdfMetadata(odf({ encrypted: true }));
    assert.ok(types(enc).includes('odf-encrypted'));
    assert.ok(!types(enc).includes('comment-authors'));
    assert.equal(enc.values.creator, 'Jane Q Doe');
  });

  test('a damaged meta.xml is an unreadable part, not a failure', () => {
    const r = readOdfMetadata(odf({ meta: '<office:document-meta><office:meta><dc:title>x</office:meta>' }));
    const w = r.warnings.find((x) => x.type === 'unreadable-part');
    assert.deepEqual(w.parts, ['meta.xml']);
    assert.equal(w.props, 'core');
    assert.deepEqual(r.values, {});
  });

  test('a zip that is no OpenDocument file is refused', () => {
    const zip = writeZip([{ name: 'readme.txt', data: 'hi' }]);
    assert.throws(() => readOdfMetadata(zip), /OpenDocument/);
  });
});

describe('writing an OpenDocument file', () => {
  test('changed fields are written, the rest of meta.xml stays', () => {
    const out = writeOdfMetadata(odf(), { lastModifiedBy: 'Sam Smith', created: '2024-01-02T03:04:05+02:00', 'custom: Client': null, keywords: 'a, b', title: null });
    const r = readOdfMetadata(out);
    assert.equal(r.values.lastModifiedBy, 'Sam Smith');
    // LibreOffice writes the clock time without a zone.
    assert.equal(r.values.created, '2024-01-02T03:04:05');
    assert.equal(r.values.keywords, 'a, b');
    assert.equal(r.values.title, undefined);
    assert.equal(r.values['custom: Client'], undefined);
    assert.equal(r.values.creator, 'Jane Q Doe');
    assert.equal(r.values['custom: Budget'], '1200');
    const meta = text(out, 'meta.xml');
    assert.ok(!meta.includes('Jim Roe') && !meta.includes('Globex') && !meta.includes('Offer letter'));
    assert.match(meta, /^<\?xml version="1.0" encoding="UTF-8"\?>/);
  });

  test('mimetype stays the first entry, stored, and other parts are copied byte for byte', () => {
    const src = odf();
    const out = writeOdfMetadata(src, { title: 'New' });
    const e = entries(out);
    assert.equal(e[0].name, 'mimetype');
    assert.equal(e[0].method, 0);
    assert.equal(td.decode(out.subarray(30, 38)), 'mimetype');
    assert.equal(td.decode(out.subarray(38, 38 + MIME.odt.length)), MIME.odt);
    const before = new Map(entries(src).map((x) => [x.name, src.subarray(x.localOffset, x.rawEnd)]));
    for (const x of e) {
      if (['meta.xml', 'settings.xml', 'Pictures/photo.png'].includes(x.name)) continue;
      assert.deepEqual(out.subarray(x.localOffset, x.rawEnd), before.get(x.name), x.name);
    }
  });

  test('a mimetype entry that is not first or is compressed is written first and stored', () => {
    const src = odf({ mimetypeLast: true });
    assert.notEqual(entries(src)[0].name, 'mimetype');
    const out = writeOdfMetadata(src, {});
    assert.equal(entries(out)[0].name, 'mimetype');
    assert.equal(entries(out)[0].method, 0);
    assert.equal(entries(out).filter((x) => x.name === 'mimetype').length, 1);
  });

  test('every save leaves the printer out and keeps the rest of the print setup', () => {
    const out = writeOdfMetadata(odf(), {});
    const s = text(out, 'settings.xml');
    assert.ok(!s.includes('FINANCE-PRN-07') && !s.includes('PrinterSetup') && !s.includes('RklOQU5DRS1QUk4tMDdqZG9l'));
    assert.match(s, /PrintReversed/);
    assert.ok(!readOdfMetadata(out).warnings.some((w) => w.type === 'printer'));
  });

  test('every save leaves camera data out of pictures', () => {
    const out = writeOdfMetadata(odf(), {});
    assert.ok(!td.decode(entries(out).find((e) => e.name === 'Pictures/photo.png').read()).includes('Jane Q Doe'));
    assert.ok(!readOdfMetadata(out).warnings.some((w) => w.type === 'image-camera-data'));
  });

  test('a save keeps comment and tracked-change names unless asked', () => {
    const out = writeOdfMetadata(odf(), { title: 'x' });
    assert.match(text(out, 'content.xml'), /Carla Commenter/);
    const named = writeOdfMetadata(odf(), {}, { commentAuthors: 'Sam', trackedChangeAuthors: 'Sam' });
    const c = text(named, 'content.xml');
    assert.ok(!c.includes('Carla Commenter') && !c.includes('Tracy Tracker') && !c.includes('>CC<'));
    assert.match(c, /Check the salary/);
  });

  test('remove everything empties meta.xml and puts "Author" on comments and tracked changes', () => {
    const src = odf({ signed: true });
    const out = writeOdfMetadata(src, {}, { removeAll: true });
    const r = readOdfMetadata(out);
    assert.deepEqual(r.values, {});
    const meta = text(out, 'meta.xml');
    assert.match(meta, /document-statistic/);
    const c = text(out, 'content.xml');
    assert.match(c, /<dc:creator>Author<\/dc:creator><dc:date>2024-05-05T12:00:00<\/dc:date><text:p>Check the salary/);
    assert.match(c, /<dc:creator>Author<\/dc:creator><dc:date>2024-05-04T11:00:00/);
    assert.ok(!has(out, 'META-INF/documentsignatures.xml'));
    // The thumbnail is a fix of its own, as in Office files.
    assert.ok(has(out, 'Thumbnails/thumbnail.png'));
    const all = allText(out);
    for (const old of ['Jane Q Doe', 'Jim Roe', 'Pat Printer', 'Carla Commenter', 'Tracy Tracker', 'Globex', 'acme.ott', 'Acme Letterhead', 'LibreOffice/7.6', 'FINANCE-PRN-07']) {
      assert.ok(!all.includes(old), old);
    }
    const found = checkGone(out, ['Jane Q Doe', 'Jim Roe', 'Carla Commenter', 'FINANCE-PRN-07']).filter((x) => x.found.length);
    assert.deepEqual(found, []);
  });

  test('remove everything still sets what the form gives', () => {
    const out = writeOdfMetadata(odf(), { title: 'Kept title' }, { removeAll: true });
    assert.deepEqual(readOdfMetadata(out).values, { title: 'Kept title' });
  });

  test('the thumbnail goes with its manifest entry when asked', () => {
    const out = writeOdfMetadata(odf(), {}, { removeThumbnail: true });
    assert.ok(!has(out, 'Thumbnails/thumbnail.png'));
    assert.ok(!text(out, 'META-INF/manifest.xml').includes('Thumbnails'));
    assert.match(text(out, 'META-INF/manifest.xml'), /full-path="content.xml"/);
  });

  test('a file without meta.xml gets one, listed in the manifest', () => {
    const src = odf({ meta: null });
    assert.deepEqual(readOdfMetadata(src).values, {});
    const out = writeOdfMetadata(src, { title: 'Hello', creator: 'Me' });
    assert.deepEqual(readOdfMetadata(out).values, { title: 'Hello', creator: 'Me' });
    assert.match(text(out, 'META-INF/manifest.xml'), /full-path="meta.xml"/);
    // No change: no meta.xml made up.
    assert.ok(!has(writeOdfMetadata(src, {}), 'meta.xml'));
  });

  test('a damaged meta.xml is copied unless something changes, then written anew', () => {
    const bad = '<office:document-meta><office:meta><dc:creator>Old Name</office:meta>';
    const kept = writeOdfMetadata(odf({ meta: bad }), {});
    assert.equal(text(kept, 'meta.xml'), bad);
    const fresh = writeOdfMetadata(odf({ meta: bad }), { title: 'T' });
    assert.ok(!text(fresh, 'meta.xml').includes('Old Name'));
    assert.deepEqual(readOdfMetadata(fresh).values, { title: 'T' });
  });

  test('values that are not what the field holds are refused', () => {
    assert.throws(() => writeOdfMetadata(odf(), { created: 'yesterday' }), /date/);
    assert.throws(() => writeOdfMetadata(odf(), { revision: 'many' }), /number/);
    assert.throws(() => writeOdfMetadata(odf(), { editingDuration: 'an hour' }), /duration/);
    // Minutes, as Office stores them, become a duration.
    assert.equal(readOdfMetadata(writeOdfMetadata(odf(), { editingDuration: '90' })).values.editingDuration, 'PT90M');
  });

  test('a custom field that no longer fits its type becomes text', () => {
    const out = writeOdfMetadata(odf(), { 'custom: Budget': 'about a thousand', 'custom: New': 'x' });
    const meta = text(out, 'meta.xml');
    assert.match(meta, /meta:name="Budget" meta:value-type="string">about a thousand</);
    assert.match(meta, /meta:name="New" meta:value-type="string">x</);
  });

  test('a password-protected file keeps its encrypted parts as they are', () => {
    const src = odf({ encrypted: true });
    const out = writeOdfMetadata(src, {}, { removeAll: true });
    assert.deepEqual([...entries(out).find((e) => e.name === 'content.xml').read()], [1, 2, 3, 4, 5, 6, 7, 8]);
    assert.deepEqual(readOdfMetadata(out).values, {});
  });

  test('spreadsheets and presentations: comments in any prefix', () => {
    const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} xmlns:officeooo="http://openoffice.org/2009/office"><office:body><office:presentation><officeooo:annotation><dc:creator>Pres Person</dc:creator><dc:date>2024-01-01T00:00:00</dc:date></officeooo:annotation></office:presentation></office:body></office:document-content>`;
    const src = odf({ kind: 'odp', content });
    assert.deepEqual(readOdfMetadata(src).warnings.find((w) => w.type === 'comment-authors').names, ['Pres Person']);
    assert.ok(!text(writeOdfMetadata(src, {}, { removeAll: true }), 'content.xml').includes('Pres Person'));
  });
});

describe('the page and OpenDocument files', () => {
  test('detectKind finds ODF by its bytes and by its name', () => {
    assert.equal(detectKind('letter.odt', odf()), 'odf');
    assert.equal(detectKind('letter.zip', odf()), 'odf');
    assert.equal(detectKind('sheet.ods', new Uint8Array([0x50, 0x4b, 3, 4, 0])), 'odf');
    assert.throws(() => detectKind('notes.zip', writeZip([{ name: 'a', data: 'b' }])), UnsupportedError);
  });

  test('openFile shows the fields, notes and fixes, and saves a copy', async () => {
    const doc = await openFile('Offer.odt', odf());
    assert.equal(doc.kind, 'odt');
    assert.equal(doc.values.creator, 'Jane Q Doe');
    const fields = m.fieldList(doc.kind, doc.values);
    assert.ok(fields.some((f) => f.key === 'printedBy' && f.label === 'Last printed by'));
    assert.ok(!fields.some((f) => f.key === 'Company'));
    const comment = doc.hidden.find((n) => n.type === 'comment-authors');
    assert.ok(comment.fix && /Remove everything/.test(comment.text));
    assert.ok(doc.hidden.find((n) => n.type === 'tracked-change-authors').fix);
    assert.equal(doc.hidden.find((n) => n.type === 'thumbnail').fix.id, 'thumbnail');
    assert.ok(doc.hidden.some((n) => n.type === 'printer'));
    for (const n of doc.hidden) assert.doesNotMatch(n.text, /\bsafe/i);

    const out = doc.write({ info: {}, removeAll: true, fixes: { thumbnail: { on: true } } });
    const after = doc.reread(out);
    assert.deepEqual(after.values, {});
    const gone = hiddenGone(doc.hidden, after.hidden);
    assert.ok(gone.includes('name of the printer') && gone.includes('picture of the first page'));
    assert.ok(!has(out, 'Thumbnails/thumbnail.png'));
  });

  test('a ticked name fix renames the comments on other saves', async () => {
    const doc = await openFile('Offer.odt', odf());
    const out = doc.write({ info: { title: 'T' }, fixes: { 'comment-authors': { on: true, name: 'Sam' } } });
    const c = text(out, 'content.xml');
    assert.match(c, /<dc:creator>Sam<\/dc:creator>/);
    assert.match(c, /Tracy Tracker/);
  });

  test('the copy keeps an OpenDocument ending', () => {
    assert.equal(saveName('letter.odt', 'odt'), 'letter.odt');
    assert.equal(saveName('letter.zip', 'odt'), 'letter.zip.odt');
    assert.equal(saveName('sheet.docx', 'ods'), 'sheet.ods');
    assert.equal(saveName('deck.odp', 'odp'), 'deck.odp');
  });

  test('a template or master document keeps its own ending', async () => {
    const mime = 'application/vnd.oasis.opendocument.text-template';
    const tpl = writeZip([{ name: 'mimetype', data: mime, method: 0 }, { name: 'meta.xml', data: META }, { name: 'META-INF/manifest.xml', data: manifest(mime) }]);
    const doc = await openFile('Letterhead.ott', tpl);
    assert.equal(doc.kind, 'odt');
    assert.equal(saveName('Letterhead.ott', doc.kind), 'Letterhead.ott');
    assert.equal(saveName('Budget.OTS', 'ods'), 'Budget.OTS');
    assert.equal(saveName('Deck.otp', 'odp'), 'Deck.otp');
    assert.equal(saveName('Book.odm', 'odt'), 'Book.odm');
    assert.equal(saveName('Budget.ott', 'ods'), 'Budget.ods');
    assert.equal(saveName('Letter.ott', 'pdf'), 'Letter.pdf');
    assert.equal(detectKind('Letterhead.ott', new Uint8Array([0x50, 0x4b, 3, 4, 0])), 'odf');
  });

  test('a flat XML OpenDocument file is refused with a way out', async () => {
    const flat = (mime) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8"?>\n<office:document ${NS} office:version="1.3" office:mimetype="${mime}"><office:meta><dc:creator>Jim Roe</dc:creator></office:meta><office:body/></office:document>`);
    for (const [name, bytes] of [['Offer.fodt', flat(MIME.odt)], ['Budget.FODS', flat(MIME.ods)], ['Deck.fodp', flat(MIME.odp)], ['export.xml', flat(MIME.odt)]]) {
      const err = await openFile(name, bytes).then(() => null, (e) => e);
      assert.ok(err instanceof UnsupportedError, name);
      const line = openErrorText(err, bytes.length);
      assert.match(line, /flat/, name);
      assert.match(line, /\.odt, \.ods or \.odp/, name);
      assert.doesNotMatch(line, /isn't one of those/, name);
    }
    const err = await openFile('notes.xml', new TextEncoder().encode('<?xml version="1.0"?><notes/>')).then(() => null, (e) => e);
    assert.match(openErrorText(err, 30), /isn't one of those/);
  });

  test('a flat XML drawing is refused without advice to save it as .odt, .ods or .odp', async () => {
    const draw = new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8"?>\n<office:document ${NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.graphics"><office:meta><dc:creator>Jim Roe</dc:creator></office:meta><office:body/></office:document>`);
    for (const name of ['Floor plan.fodg', 'PLAN.FODG', 'drawing.xml']) {
      const err = await openFile(name, draw).then(() => null, (e) => e);
      assert.ok(err instanceof UnsupportedError, name);
      const line = openErrorText(err, draw.length);
      assert.match(line, /flat OpenDocument drawing \(\.fodg\)/, name);
      assert.match(line, /not drawings \(\.odg\)/, name);
      assert.match(line, /export it as PDF/, name);
      assert.doesNotMatch(line, /\.odt|\.ods|\.odp/, name);
      assert.doesNotMatch(line, /\bsafe/i, name);
    }
    // A .fodg name alone is enough, as for the other flat files.
    const err = await openFile('Sketch.fodg', new TextEncoder().encode('<?xml version="1.0"?><x/>')).then(() => null, (e) => e);
    assert.match(openErrorText(err, 25), /drawing \(\.fodg\)/);
  });

  test('the error for other files names OpenDocument', () => {
    assert.match(openErrorText(new UnsupportedError('unknown'), 10), /OpenDocument \(\.odt, \.ods, \.odp\)/);
  });

  test('the notes for signed and password-protected files', () => {
    const notes = hiddenNotes([{ type: 'odf-signature' }, { type: 'odf-encrypted', parts: ['content.xml'] }], 'odt');
    assert.equal(notes.length, 2);
    for (const n of notes) assert.doesNotMatch(n.text, /\bsafe/i);
  });

  test('the file picker and the service worker know ODF', () => {
    const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
    for (const s of ['.odt', '.ods', '.odp', MIME.odt, MIME.ods, MIME.odp]) assert.ok(html.includes(s), s);
    const sw = readFileSync(new URL('../sw.js', import.meta.url), 'utf8');
    assert.match(sw, /'src\/odf\.js'/);
  });

  test('the verdict line reads ODF values', () => {
    const line = m.verdictLine('odt', { creator: 'Jane', Application: 'LibreOffice/7.6.4.1$MacOSX_AARCH64', created: '2024-05-03T10:20:30' });
    assert.match(line, /names Jane/);
    assert.match(line, /LibreOffice on a Mac/);
  });
});
