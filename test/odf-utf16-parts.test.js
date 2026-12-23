// OpenDocument lets a part be written in UTF-16, with a byte order mark and
// encoding="UTF-16" in its declaration. Renaming the people on comments and
// tracked changes, shortening links, leaving out the printer and taking a
// left-out part's entry from the manifest wrote such a part back as UTF-8
// under the same declaration, which an XML reader rejects; a UTF-8 part lost
// its byte order mark. A changed part now keeps the encoding it had, as in
// Office files.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';
import { decodeXmlBytes } from '../src/office.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"';
const DECL = '<?xml version="1.0" encoding="UTF-16"?>\n';
const CONTENT = `${DECL}<office:document-content ${NS} office:version="1.3"><office:body><office:text>`
  + '<text:tracked-changes><text:changed-region text:id="ct1"><text:insertion><office:change-info><dc:creator>Tracy Tracker</dc:creator><dc:date>2024-05-04T11:00:00</dc:date></office:change-info></text:insertion></text:changed-region></text:tracked-changes>'
  + '<text:p>Grüße<office:annotation><dc:creator>Carla Commenter</dc:creator><dc:date>2024-05-05T12:00:00</dc:date><meta:creator-initials>CC</meta:creator-initials><text:p>Prüfen</text:p></office:annotation>'
  + '<text:a xlink:type="simple" xlink:href="file:///C:/Users/jdoe/Documents/Q4.ods">Q4</text:a></text:p></office:text></office:body></office:document-content>';
const SETTINGS = `${DECL}<office:document-settings ${NS} office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings">`
  + '<config:config-item config:name="PrinterName" config:type="string">FINANCE-PRN-07</config:config-item><config:config-item config:name="PrintReversed" config:type="boolean">false</config:config-item>'
  + '</config:config-item-set></office:settings></office:document-settings>';
const MANIFEST = `${DECL}<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>
 <manifest:file-entry manifest:full-path="Thumbnails/thumbnail.png" manifest:media-type="image/png"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

const utf16 = (s, le) => {
  const out = new Uint8Array(2 + s.length * 2);
  out.set(le ? [0xff, 0xfe] : [0xfe, 0xff]);
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    out[2 + 2 * i + (le ? 0 : 1)] = c & 0xff;
    out[2 + 2 * i + (le ? 1 : 0)] = c >> 8;
  }
  return out;
};
const odt = (le) => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: utf16(CONTENT, le) },
  { name: 'settings.xml', data: utf16(SETTINGS, le) },
  { name: 'Thumbnails/thumbnail.png', data: new Uint8Array([0x89, 0x50, 0x4e, 0x47]), method: 0 },
  { name: 'META-INF/manifest.xml', data: utf16(MANIFEST, le) },
]);
const bytesOf = (bytes, name) => readZip(bytes).entries.find((e) => e.name === name).read();

for (const [label, le] of [['UTF-16LE', true], ['UTF-16BE', false]]) {
  test(`a ${label} part stays ${label} when names change`, () => {
    const out = writeOdfMetadata(odt(le), {}, { commentAuthors: 'Reviewer', trackedChangeAuthors: 'Editor' });
    const b = bytesOf(out, 'content.xml');
    assert.deepEqual([...b.subarray(0, 2)], le ? [0xff, 0xfe] : [0xfe, 0xff]);
    const t = decodeXmlBytes(b);
    assert.ok(t.startsWith(DECL), t.slice(0, 60));
    assert.match(t, /<dc:creator>Reviewer<\/dc:creator>/);
    assert.match(t, /<dc:creator>Editor<\/dc:creator>/);
    assert.match(t, /Grüße/);
  });

  test(`a ${label} part keeps its encoding when links shorten after a rename`, () => {
    const out = writeOdfMetadata(odt(le), {}, { removeAll: true, removeThumbnail: true });
    for (const name of ['content.xml', 'settings.xml', 'META-INF/manifest.xml']) assert.deepEqual([...bytesOf(out, name).subarray(0, 2)], le ? [0xff, 0xfe] : [0xfe, 0xff], name);
    const t = decodeXmlBytes(bytesOf(out, 'content.xml'));
    assert.ok(t.startsWith(DECL), t.slice(0, 60));
    assert.match(t, /xlink:href="Q4\.ods"/);
    assert.ok(!/Carla|Tracy|jdoe/.test(t), t);
    assert.match(t, /Prüfen/);
    const s = decodeXmlBytes(bytesOf(out, 'settings.xml'));
    assert.ok(s.startsWith(DECL) && !s.includes('FINANCE-PRN-07') && s.includes('PrintReversed'), s);
    const m = decodeXmlBytes(bytesOf(out, 'META-INF/manifest.xml'));
    assert.ok(m.startsWith(DECL) && !m.includes('Thumbnails') && m.includes('settings.xml'), m);
    const r = readOdfMetadata(out);
    assert.ok(!r.warnings.some((w) => ['printer', 'local-file-links'].includes(w.type)));
    assert.deepEqual(r.warnings.find((w) => w.type === 'comment-authors').names, ['Author']);
  });
}

test('a part with a UTF-8 byte order mark keeps it', () => {
  const content = CONTENT.replace('encoding="UTF-16"', 'encoding="UTF-8"');
  const input = writeZip([
    { name: 'mimetype', data: MIME, method: 0 },
    { name: 'content.xml', data: new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode(content)]) },
  ]);
  const b = bytesOf(writeOdfMetadata(input, {}, { commentAuthors: 'Reviewer' }), 'content.xml');
  assert.deepEqual([...b.subarray(0, 3)], [0xef, 0xbb, 0xbf]);
  assert.match(decodeXmlBytes(b), /<dc:creator>Reviewer<\/dc:creator>/);
});
