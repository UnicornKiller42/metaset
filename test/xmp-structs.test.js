// XMP structs: xmpMM:DerivedFrom, the Ingredients that Illustrator and
// InDesign list for placed files, and History events. Their fields can hold
// the path of a file on the author's computer, so the read-back check lists
// each field's value on its own, not the fields run together or left out.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { parseXmp, readMetadata, writeMetadata } from '../src/pdf.js';
import { oldValuesToCheck, longLists, fieldList, MAX_LIST_VALUES } from '../src/ui-model.js';
import { checkGone } from '../src/verify.js';
import { makePdf, pages, stream } from './helpers.js';

const PACKET = `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/" xmlns:stRef="http://ns.adobe.com/xap/1.0/sType/ResourceRef#" xmlns:stEvt="http://ns.adobe.com/xap/1.0/sType/ResourceEvent#">
<dc:creator><rdf:Seq><rdf:li>Struct Person</rdf:li></rdf:Seq></dc:creator>
<xmpMM:DerivedFrom rdf:parseType="Resource"><stRef:instanceID>xmp.iid:5a1f</stRef:instanceID><stRef:filePath>/Users/qmarlowe/Desktop/draft.ai</stRef:filePath></xmpMM:DerivedFrom>
<xmpMM:Ingredients><rdf:Bag><rdf:li rdf:parseType="Resource"><stRef:linkForm>ReferenceStream</stRef:linkForm><stRef:filePath>/Users/qmarlowe/Pictures/photo.jpg</stRef:filePath><stRef:documentID>xmp.did:9b2e</stRef:documentID></rdf:li></rdf:Bag></xmpMM:Ingredients>
<xmpMM:History><rdf:Seq><rdf:li stEvt:action="saved" stEvt:softwareAgent="Adobe Illustrator 28.0 (Macintosh)" stEvt:changed="/"/></rdf:Seq></xmpMM:History>
</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

describe('XMP structs', () => {
  test('each field of a struct is its own value; fixed words are left out', () => {
    const f = parseXmp(PACKET);
    assert.deepEqual(f['dc:creator'], ['Struct Person']);
    assert.deepEqual(f['xmpMM:DerivedFrom'], ['xmp.iid:5a1f', '/Users/qmarlowe/Desktop/draft.ai']);
    assert.deepEqual(f['xmpMM:Ingredients'], ['/Users/qmarlowe/Pictures/photo.jpg', 'xmp.did:9b2e']);
    assert.deepEqual(f['xmpMM:History'], ['Adobe Illustrator 28.0 (Macintosh)']);
  });

  test('a struct written as attributes of an empty element', () => {
    const f = parseXmp(PACKET.replace(/<xmpMM:DerivedFrom[\s\S]*?<\/xmpMM:DerivedFrom>/, '<xmpMM:DerivedFrom stRef:filePath="/Users/qmarlowe/old.indd"/>'));
    assert.deepEqual(f['xmpMM:DerivedFrom'], ['/Users/qmarlowe/old.indd']);
  });

  test('the read-back check looks for the file paths, and the new copy has none', () => {
    const bytes = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['hello']), [12, stream('/Type /Metadata /Subtype /XML', PACKET)], [10, '<< /Author (Struct Person) >>']],
      trailer: '/Root 1 0 R /Info 10 0 R',
    }]);
    const meta = readMetadata(bytes);
    const items = oldValuesToCheck(fieldList('pdf'), meta.raw, {}, Object.entries(meta.xmpFields), meta.older);
    const shown = items.map((i) => i.shown);
    for (const p of ['/Users/qmarlowe/Desktop/draft.ai', '/Users/qmarlowe/Pictures/photo.jpg']) assert.ok(shown.includes(p), p);
    assert.ok(!shown.some((s) => /ReferenceStream|^saved$/.test(s)));
    const out = writeMetadata(bytes, { info: { Author: 'Someone Else' } });
    assert.deepEqual(checkGone(out, items.flatMap((i) => i.terms)).filter((r) => r.found.length), []);
  });

  test('a long History is checked for its first values, and the rest is counted', () => {
    const events = Array.from({ length: 400 }, (_, i) => `<rdf:li stEvt:action="saved" stEvt:instanceID="xmp.iid:${String(i).padStart(4, '0')}" stEvt:softwareAgent="Adobe InDesign 19.0 (Macintosh)"/>`).join('');
    const f = parseXmp(PACKET.replace(/<xmpMM:History>[\s\S]*?<\/xmpMM:History>/, `<xmpMM:History><rdf:Seq>${events}</rdf:Seq></xmpMM:History>`));
    assert.equal(f['xmpMM:History'].length, 800);
    const items = oldValuesToCheck(fieldList('pdf'), {}, {}, Object.entries(f));
    const history = items.filter((i) => i.label === 'xmpMM:History');
    assert.equal(history.length, MAX_LIST_VALUES);
    // 401 unique values (one agent, 400 IDs), the first MAX_LIST_VALUES checked.
    assert.deepEqual(longLists(Object.entries(f)), [{ label: 'xmpMM:History', count: 401 - MAX_LIST_VALUES }]);
    assert.ok(items.some((i) => i.label === 'xmpMM:Ingredients'));
    assert.deepEqual(longLists(Object.entries(parseXmp(PACKET))), []);
  });
});
