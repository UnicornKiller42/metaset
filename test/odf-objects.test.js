// OpenDocument: objects embedded as `Object N/` (a chart, a formula, another
// document) with their own meta.xml, cleaned with "Remove everything"; and
// notes for what stays: author fields in the text, macros and a mail merge
// data source. The files are built here; nothing is downloaded.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"';
const meta = (inner) => `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta>${inner}</office:meta></office:document-meta>`;
const OUTER_META = meta('<meta:initial-creator>Outer Owner</meta:initial-creator>');
const OBJECT_META = meta('<meta:generator>LibreOffice/7.6</meta:generator><meta:initial-creator>Chart Maker</meta:initial-creator><dc:creator>Chart Editor</dc:creator><meta:document-statistic meta:object-count="0"/>');
const OBJECT_CONTENT = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:body><office:text><text:p>x<office:annotation><dc:creator>Inner Commenter</dc:creator><dc:date>2024-01-01T00:00:00</dc:date></office:annotation></text:p><text:tracked-changes><text:changed-region><text:deletion><office:change-info><dc:creator>Inner Tracker</dc:creator></office:change-info></text:deletion></text:changed-region></text:tracked-changes></office:text></office:body></office:document-content>`;
const CONTENT = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:body><office:text><text:p>From <text:author-name text:fixed="false">Ann Author</text:author-name> (<text:author-initials>AA</text:author-initials>), <text:sender-email>ann@example.org</text:sender-email> <text:sender-firstname/></text:p></office:text></office:body></office:document-content>`;
const SETTINGS = `<?xml version="1.0" encoding="UTF-8"?><office:document-settings ${NS}><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="CurrentDatabaseDataSource" config:type="string">Customers 2024</config:config-item><config:config-item config:name="CurrentDatabaseCommand" config:type="string">Sheet1</config:config-item></config:config-item-set></office:settings></office:document-settings>`;

function odf({ objectMeta = OBJECT_META, objectContent = OBJECT_CONTENT, content = CONTENT, settings = SETTINGS, macros = true } = {}) {
  return writeZip([
    { name: 'mimetype', data: 'application/vnd.oasis.opendocument.text', method: 0 },
    { name: 'content.xml', data: content },
    { name: 'meta.xml', data: OUTER_META },
    { name: 'settings.xml', data: settings },
    ...(objectMeta ? [{ name: 'Object 1/meta.xml', data: objectMeta }] : []),
    { name: 'Object 1/content.xml', data: objectContent },
    ...(macros ? [{ name: 'Basic/Standard/Module1.xml', data: '<script:module>REM by Mac Ro</script:module>' }, { name: 'Basic/script-lc.xml', data: '<library:libraries/>' }] : []),
    { name: 'META-INF/manifest.xml', data: '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>' },
  ]);
}

const td = new TextDecoder();
const text = (bytes, name) => td.decode(readZip(bytes).entries.find((e) => e.name === name).read());
const warning = (bytes, type) => readOdfMetadata(bytes).warnings.find((w) => w.type === type);

describe('objects embedded in an OpenDocument file', () => {
  test('a note names the people in them', () => {
    const w = warning(odf(), 'odf-objects');
    assert.equal(w.count, 1);
    assert.deepEqual(w.parts, ['Object 1/']);
    assert.deepEqual(w.names, ['Chart Maker', 'Chart Editor', 'Inner Commenter', 'Inner Tracker']);
    // Their names are not counted as the file's own comments.
    assert.equal(warning(odf(), 'comment-authors'), undefined);
  });

  test('an object with no metadata and no names gets no note', () => {
    const bare = odf({ objectMeta: meta('<meta:document-statistic meta:object-count="0"/>'), objectContent: '<office:document-content/>' });
    assert.equal(warning(bare, 'odf-objects'), undefined);
  });

  test('ordinary saves copy them byte for byte', () => {
    const src = odf();
    const out = writeOdfMetadata(src, { title: 'T' }, { commentAuthors: 'Sam' });
    const raw = (b, name) => {
      const e = readZip(b).entries.find((x) => x.name === name);
      return b.subarray(e.localOffset, e.rawEnd);
    };
    for (const name of ['Object 1/meta.xml', 'Object 1/content.xml']) assert.deepEqual(raw(out, name), raw(src, name), name);
  });

  test('remove everything cleans their meta.xml and puts "Author" on their names', () => {
    const out = writeOdfMetadata(odf(), {}, { removeAll: true });
    const m = text(out, 'Object 1/meta.xml');
    assert.ok(!/Chart Maker|Chart Editor|LibreOffice/.test(m));
    assert.match(m, /document-statistic/);
    const c = text(out, 'Object 1/content.xml');
    assert.ok(!/Inner Commenter|Inner Tracker/.test(c));
    assert.equal((c.match(/<dc:creator>Author<\/dc:creator>/g) ?? []).length, 2);
    assert.equal(warning(out, 'odf-objects'), undefined);
  });

  test('a damaged object meta.xml is written anew with remove everything', () => {
    const out = writeOdfMetadata(odf({ objectMeta: '<office:document-meta><dc:creator>Broken Name</office:document-meta>' }), {}, { removeAll: true });
    assert.ok(!text(out, 'Object 1/meta.xml').includes('Broken Name'));
  });

  test('the page shows the note and lists it as gone after remove everything', async () => {
    const doc = await openFile('a.odt', odf());
    const n = doc.hidden.find((x) => x.type === 'odf-objects');
    assert.match(n.text, /Chart Maker/);
    assert.match(n.text, /Remove everything/);
    const after = doc.reread(doc.write({ info: {}, removeAll: true }));
    assert.ok(hiddenGone(doc.hidden, after.hidden).includes('metadata of embedded objects'));
  });
});

describe('notes for what an OpenDocument copy keeps', () => {
  test('author and sender fields in the text', () => {
    const w = warning(odf(), 'odf-author-fields');
    assert.equal(w.count, 4);
    assert.deepEqual(w.names, ['Ann Author', 'AA', 'ann@example.org']);
    const out = writeOdfMetadata(odf(), {}, { removeAll: true });
    assert.match(text(out, 'content.xml'), /Ann Author/);
  });

  test('macros', () => {
    const w = warning(odf(), 'odf-macros');
    assert.deepEqual(w.parts, ['Basic/Standard/Module1.xml', 'Basic/script-lc.xml']);
    assert.equal(warning(odf({ macros: false }), 'odf-macros'), undefined);
    const out = writeOdfMetadata(odf(), {}, { removeAll: true });
    assert.match(text(out, 'Basic/Standard/Module1.xml'), /Mac Ro/);
  });

  test('a mail merge data source', () => {
    const w = warning(odf(), 'odf-mail-merge');
    assert.deepEqual(w.sources, ['Customers 2024']);
    const out = writeOdfMetadata(odf(), {}, { removeAll: true });
    assert.match(text(out, 'settings.xml'), /Customers 2024/);
    const empty = SETTINGS.replace('Customers 2024', '').replace('Sheet1', '');
    assert.equal(warning(odf({ settings: empty }), 'odf-mail-merge'), undefined);
  });

  test('the page says each of them stays', async () => {
    const doc = await openFile('a.odt', odf());
    for (const type of ['odf-author-fields', 'odf-macros', 'odf-mail-merge']) {
      const n = doc.hidden.find((x) => x.type === type);
      assert.ok(n, type);
      assert.match(n.text, /keeps/, type);
      assert.doesNotMatch(n.text, /\bsafe/i);
    }
    assert.match(doc.hidden.find((x) => x.type === 'odf-author-fields').text, /Ann Author/);
    assert.match(doc.hidden.find((x) => x.type === 'odf-mail-merge').text, /Customers 2024/);
  });
});
