// An XMP array item can carry qualifiers (a role, a language). RDF/XML writes
// such an item as rdf:li rdf:parseType="Resource", or as an rdf:Description
// inside the rdf:li; either way its text is in rdf:value, and the qualifiers
// beside it are not part of that text.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp, readMetadata, writeMetadata } from '../src/pdf.js';
import { readFileSync } from 'node:fs';
import { makePdf, pages, stream, assertAbsent } from './helpers.js';

const FORMS = {
  'rdf:parseType="Resource"': (value, lang = '') =>
    `<rdf:li${lang} rdf:parseType="Resource">\n <rdf:value>${value}</rdf:value>\n <ns:role>editor</ns:role>\n</rdf:li>`,
  'an rdf:Description': (value, lang = '') =>
    `<rdf:li${lang}><rdf:Description>\n <rdf:value>${value}</rdf:value>\n <ns:role>editor</ns:role>\n</rdf:Description></rdf:li>`,
};

const packet = (item) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/" xmlns:ns="http://example.com/ns/">
<dc:title><rdf:Alt><rdf:li xml:lang="de">Qualtitel Deutsch</rdf:li>${item('Qualtitle Main', ' xml:lang="x-default"')}</rdf:Alt></dc:title>
<dc:creator><rdf:Seq>${item('Quinn Marlowe')}<rdf:li>Plain Second</rdf:li></rdf:Seq></dc:creator>
<xmpMM:History><rdf:Seq>${item('/Users/qmarlowe/Desktop/qualified.indd')}</rdf:Seq></xmpMM:History>
</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

const pdf = (xmp) => makePdf([{
  objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['qualified']), [12, stream('/Type /Metadata /Subtype /XML', xmp)]],
  trailer: '/Root 1 0 R',
}], { version: '2.0' });

for (const [name, item] of Object.entries(FORMS)) {
  describe(`a qualified item written with ${name}`, () => {
    test('gives the rdf:value text, without its qualifiers', () => {
      const f = parseXmp(packet(item));
      assert.equal(f['dc:title'], 'Qualtitle Main');
      assert.deepEqual(f['dc:creator'], ['Quinn Marlowe', 'Plain Second']);
      assert.deepEqual(f['xmpMM:History'], ['/Users/qmarlowe/Desktop/qualified.indd']);
    });

    test('is read as the file\'s value and removed on save', () => {
      const bytes = pdf(packet(item));
      const m = readMetadata(bytes);
      assert.equal(m.info.Title, 'Qualtitle Main');
      assert.equal(m.info.Author, 'Quinn Marlowe; Plain Second');
      const out = writeMetadata(bytes, { info: { Title: null, Author: null } });
      assertAbsent(out, ['Qualtitle Main', 'Quinn Marlowe', 'Plain Second', '/Users/qmarlowe/Desktop/qualified.indd']);
      assertAbsent(writeMetadata(bytes, { removeAll: true }), ['Qualtitle Main', 'Quinn Marlowe', '/Users/qmarlowe/Desktop/qualified.indd']);
    });
  });
}

test('the x-default language can sit on the rdf:value of a qualified item', () => {
  const f = parseXmp(packet(() => '').replace(/<dc:title>[\s\S]*?<\/dc:title>/,
    '<dc:title><rdf:Alt><rdf:li xml:lang="de">Qualtitel Deutsch</rdf:li><rdf:li rdf:parseType="Resource"><rdf:value xml:lang="x-default">Qualtitle Main</rdf:value><ns:role>r</ns:role></rdf:li></rdf:Alt></dc:title>'));
  assert.equal(f['dc:title'], 'Qualtitle Main');
});

test('a plain item with a language attribute is unchanged', () => {
  const f = parseXmp(packet(() => '<rdf:li>Plain Only</rdf:li>'));
  assert.equal(f['dc:title'], 'Qualtitel Deutsch');
  const g = parseXmp(packet((v, lang) => `<rdf:li${lang}>${v}</rdf:li>`));
  assert.equal(g['dc:title'], 'Qualtitle Main');
});

test('under a new cache version', () => {
  const sw = readFileSync(new URL('../sw.js', import.meta.url), 'utf8');
  assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 186);
});
