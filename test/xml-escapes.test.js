// The read-back check must find an old value that a part metaset left alone
// still holds in the XML-escaped form its writer used: LibreOffice writes
// &apos;, ExifTool &#39;, Go's encoding/xml (excelize) &#34; and &#39;.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { textForms, findValue, checkGone } from '../src/verify.js';

const u8 = (s) => new Uint8Array(Buffer.from(s, 'utf8'));

// A minimal stored zip: [name, text] entries.
function makeZip(entries) {
  const locals = [];
  const centrals = [];
  let off = 0;
  for (const [name, text] of entries) {
    const data = Buffer.from(text, 'utf8');
    const n = Buffer.from(name);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4);
    lh.writeUInt32LE(data.length, 18); lh.writeUInt32LE(data.length, 22); lh.writeUInt16LE(n.length, 26);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 6);
    ch.writeUInt32LE(data.length, 20); ch.writeUInt32LE(data.length, 24); ch.writeUInt16LE(n.length, 28); ch.writeUInt32LE(off, 42);
    locals.push(lh, n, data);
    centrals.push(ch, n);
    off += 30 + n.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(entries.length, 8); eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(off, 16);
  return new Uint8Array(Buffer.concat([...locals, cd, eocd]));
}

test('an apostrophe left as &apos; in a part metaset did not touch is found', () => {
  // core.xml was cleaned; the comments part, written by LibreOffice, still names the author.
  const zip = makeZip([
    ['docProps/core.xml', '<cp:coreProperties><dc:creator></dc:creator></cp:coreProperties>'],
    ['word/comments.xml', '<w:comments><w:comment w:id="0" w:author="O&apos;Brien &amp; Co" w:initials="OB"/></w:comments>'],
  ]);
  const [r] = checkGone(zip, ["O'Brien & Co"]);
  assert.deepEqual(r.found, ['O&apos;Brien &amp; Co']);
});

test('numeric references, as ExifTool and Go write them, are found', () => {
  assert.deepEqual(findValue(u8('<rdf:li>O&#39;Brien</rdf:li>'), "O'Brien"), ['O&#39;Brien']);
  assert.deepEqual(findValue(u8('<rdf:li>Say &#34;hi&#34;</rdf:li>'), 'Say "hi"'), ['Say &#34;hi&#34;']);
  // & escaped, but " and > left as they are, as Word writes element text.
  assert.deepEqual(findValue(u8('<dc:title>"A" &amp; B > C</dc:title>'), '"A" & B > C'), ['"A" &amp; B > C']);
});

test('no escaped forms for a value without XML specials, and none that match by chance', () => {
  assert.deepEqual(textForms('Plain').filter((f) => f.includes('&')), []);
  assert.deepEqual(findValue(u8("<x a='O'/><y>Brien</y>"), "O'Brien"), []);
  assert.deepEqual(findValue(u8('O&amp;apos;Brien'), "O'Brien"), []);
});

test('a one- or two-character value gets no escaped forms', () => {
  assert.deepEqual(findValue(u8('<a b="&apos;"/>'), "'"), []);
  assert.deepEqual(findValue(u8('<a>x&amp;y</a>'), '&'), []);
});
