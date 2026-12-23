// Only an rdf:Description right under rdf:RDF holds the file's fields. One
// nested in a property (inside an rdf:li item, or a struct such as
// xmpMM:DerivedFrom) is that property's value: its people, paths and tools
// are shown and removed with that property, not as fields of their own.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { parseXmp, readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile, olderNote } from '../src/ui-formats.js';
import { oldValuesToCheck, fieldList } from '../src/ui-model.js';
import { checkGone } from '../src/verify.js';
import { makePdf, pages, stream, assertAbsent } from './helpers.js';

const RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const DECLS = ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/"'
  + ' xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/" xmlns:stRef="http://ns.adobe.com/xap/1.0/sType/ResourceRef#"'
  + ' xmlns:stEvt="http://ns.adobe.com/xap/1.0/sType/ResourceEvent#" xmlns:ns="http://example.com/ns/"';
const wrap = (body, r = 'rdf') =>
  `<x:xmpmeta xmlns:x="adobe:ns:meta/"><${r}:RDF xmlns:${r}="${RDF}"><${r}:Description ${r}:about=""${DECLS}>${body}</${r}:Description></${r}:RDF></x:xmpmeta>`;

const NESTED = '<dc:creator><rdf:Seq><rdf:li><rdf:Description><rdf:value>Jane Doe</rdf:value><ns:role>author</ns:role></rdf:Description></rdf:li></rdf:Seq></dc:creator>'
  + '<xmpMM:DerivedFrom><rdf:Description stRef:documentID="xmp.did:nested-1"><stRef:filePath>/Users/qmarlowe/Desktop/nested-source.indd</stRef:filePath></rdf:Description></xmpMM:DerivedFrom>'
  + '<xmpMM:History><rdf:Seq><rdf:li><rdf:Description stEvt:action="saved" stEvt:softwareAgent="Nested Agent 19.0"><stEvt:instanceID>xmp.iid:nested-2</stEvt:instanceID></rdf:Description></rdf:li></rdf:Seq></xmpMM:History>'
  // A placed file's whole packet: its own creator, tool and title.
  + '<xmpMM:Pantry><rdf:Bag><rdf:li><rdf:Description xmp:CreatorTool="Pantry Tool 28" pdf:Producer="Pantry Producer 5">'
  + '<dc:creator><rdf:Seq><rdf:li>Quinn Marlowe</rdf:li></rdf:Seq></dc:creator>'
  + '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Pantry Title</rdf:li></rdf:Alt></dc:title>'
  + '<ns:path><rdf:Description><ns:where>C:/Users/quinn.marlowe/placed/logo.ai</ns:where></rdf:Description></ns:path>'
  + '</rdf:Description></rdf:li></rdf:Bag></xmpMM:Pantry>';

const PEOPLE_AND_PATHS = ['Jane Doe', '/Users/qmarlowe/Desktop/nested-source.indd', 'xmp.did:nested-1', 'Nested Agent 19.0', 'xmp.iid:nested-2',
  'Pantry Tool 28', 'Pantry Producer 5', 'Quinn Marlowe', 'Pantry Title', 'C:/Users/quinn.marlowe/placed/logo.ai'];

const pdf = (xmp) => makePdf([{
  objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['nested']), [12, stream('/Type /Metadata /Subtype /XML', xmp)]],
  trailer: '/Root 1 0 R',
}], { version: '2.0' });

test('a nested rdf:Description adds no top-level fields', () => {
  const f = parseXmp(wrap(NESTED));
  assert.deepEqual(Object.keys(f).sort(), ['dc:creator', 'xmpMM:DerivedFrom', 'xmpMM:History', 'xmpMM:Pantry']);
  assert.deepEqual(f['dc:creator'], ['Jane Doe']);
  assert.ok(!('rdf:value' in f));
  assert.ok(!('http://example.com/ns/role' in f));
});

test('the item example from the report gives no rdf:value or role rows', () => {
  const f = parseXmp(wrap('<ns:people><rdf:Bag><rdf:li><rdf:Description><rdf:value>Jane</rdf:value><ns:role>author</ns:role></rdf:Description></rdf:li></rdf:Bag></ns:people>'));
  assert.deepEqual(f, { 'http://example.com/ns/people': ['Jane'] });
});

test('every person, path and tool in a nested struct is still read with its property', () => {
  const f = parseXmp(wrap(NESTED));
  assert.deepEqual(f['xmpMM:DerivedFrom'], ['xmp.did:nested-1', '/Users/qmarlowe/Desktop/nested-source.indd']);
  assert.deepEqual(f['xmpMM:History'], ['Nested Agent 19.0', 'xmp.iid:nested-2']);
  assert.deepEqual(f['xmpMM:Pantry'], ['Pantry Tool 28', 'Pantry Producer 5', 'Quinn Marlowe', 'Pantry Title', 'C:/Users/quinn.marlowe/placed/logo.ai']);
  const all = Object.values(f).flat();
  for (const v of PEOPLE_AND_PATHS) assert.ok(all.includes(v), v);
});

test('rdf:RDF and rdf:Description are matched by namespace, under any prefix', () => {
  const f = parseXmp(wrap(NESTED.replace(/rdf:/g, 'r:'), 'r').replace('<r:RDF xmlns:r', '<r:RDF xmlns:rdf="http://example.com/not-rdf/" xmlns:r'));
  assert.deepEqual(Object.keys(f).sort(), ['dc:creator', 'xmpMM:DerivedFrom', 'xmpMM:History', 'xmpMM:Pantry']);
  assert.deepEqual(f['xmpMM:DerivedFrom'], ['xmp.did:nested-1', '/Users/qmarlowe/Desktop/nested-source.indd']);
  // An RDF element in another namespace is not the RDF wrapper, but a
  // description inside no other one is still the file's.
  const other = `<x:xmpmeta xmlns:x="adobe:ns:meta/" xmlns:o="http://example.com/other/"><o:RDF><rdf:Description xmlns:rdf="${RDF}" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:source>Other Source</dc:source></rdf:Description></o:RDF></x:xmpmeta>`;
  assert.deepEqual(parseXmp(other), { 'dc:source': 'Other Source' });
});

test('a packet without rdf:RDF still shows its fields, and not its nested ones', () => {
  const bare = `<x:xmpmeta xmlns:x="adobe:ns:meta/" xmlns:rdf="${RDF}"><rdf:Description rdf:about=""${DECLS} xmp:CreatorTool="Bare Tool">${NESTED}</rdf:Description></x:xmpmeta>`;
  const f = parseXmp(bare);
  assert.deepEqual(Object.keys(f).sort(), ['dc:creator', 'xmp:CreatorTool', 'xmpMM:DerivedFrom', 'xmpMM:History', 'xmpMM:Pantry']);
  const m = readMetadata(pdf(bare));
  assert.equal(m.info.Author, 'Jane Doe');
  assert.equal(m.info.Creator, 'Bare Tool');
});

test('a property straight under rdf:RDF adds no top-level fields', () => {
  const stray = '<xmpMM:Pantry><rdf:Bag><rdf:li><rdf:Description xmp:CreatorTool="Stray Tool 3"><dc:creator><rdf:Seq><rdf:li>Quinn Marlowe</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:li></rdf:Bag></xmpMM:Pantry>';
  const own = `<rdf:Description rdf:about=""${DECLS}><dc:creator><rdf:Seq><rdf:li>Jane Doe</rdf:li></rdf:Seq></dc:creator></rdf:Description>`;
  const f = parseXmp(`<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="${RDF}"${DECLS}>${stray}${own}</rdf:RDF></x:xmpmeta>`);
  assert.deepEqual(f, { 'dc:creator': ['Jane Doe'] });
});

test('a placed file\'s creator and tool are not taken as the file\'s own', () => {
  const m = readMetadata(pdf(wrap(NESTED)));
  // dc:creator of the file itself is Jane Doe; the Pantry's Quinn Marlowe is not.
  assert.equal(m.info.Author, 'Jane Doe');
  for (const key of ['Creator', 'Producer', 'Title', 'CreationDate']) assert.ok(!(key in m.info), key);
});

test('every nested person, path and tool is checked for and removed on save', async () => {
  const bytes = pdf(wrap(NESTED));
  for (const out of [writeMetadata(bytes, { info: { Author: null } }), writeMetadata(bytes, { removeAll: true })]) assertAbsent(out, PEOPLE_AND_PATHS);
  const doc = await openFile('a.pdf', bytes);
  const out = await doc.write({ info: { Author: null } });
  const items = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older);
  const terms = items.flatMap((i) => i.terms);
  for (const v of PEOPLE_AND_PATHS) assert.ok(terms.includes(v), v);
  assert.deepEqual(checkGone(out, terms).filter((r) => r.found.length), []);
});

// An earlier revision's packet with the same structs, and a current one
// that holds only a title.
const OLDER = '<xmpMM:Pantry><rdf:Bag><rdf:li><rdf:Description xmp:CreatorTool="Pantry Tool Old" xmpMM:DocumentID="xmp.did:pantry-old">'
  + '<dc:creator><rdf:Seq><rdf:li>Quinn Marlowe</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:li></rdf:Bag></xmpMM:Pantry>'
  + '<xmpMM:DerivedFrom><rdf:Description stRef:documentID="xmp.did:old-source" stRef:instanceID="xmp.iid:old-source">'
  + '<stRef:filePath>C:/Users/jdoe/Desktop/old-source.indd</stRef:filePath></rdf:Description></xmpMM:DerivedFrom>'
  + '<xmpMM:History><rdf:Seq><rdf:li><rdf:Description stEvt:action="saved" stEvt:when="2024-05-01T10:00:00Z" stEvt:softwareAgent="Old Agent 17.0">'
  + '<stEvt:instanceID>xmp.iid:old-event</stEvt:instanceID></rdf:Description></rdf:li></rdf:Seq></xmpMM:History>';
const OLDER_NAMES = ['Pantry Tool Old', 'Quinn Marlowe', 'C:/Users/jdoe/Desktop/old-source.indd', 'Old Agent 17.0'];
const OLDER_IDS = ['xmp.did:pantry-old', 'xmp.did:old-source', 'xmp.iid:old-source', 'xmp.iid:old-event', '2024-05-01T10:00:00Z'];
const updated = (old, now) => makePdf([
  { objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>'], ...pages(['x']), [12, stream('/Type /Metadata /Subtype /XML', old)]], trailer: '/Root 1 0 R' },
  { objects: [[12, stream('/Type /Metadata /Subtype /XML', now)]], trailer: '/Root 1 0 R' },
], { version: '2.0' });
const NOW = '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Now</rdf:li></rdf:Alt></dc:title>';

test('parseXmp can name the field each struct value is in', () => {
  const named = {};
  parseXmp(wrap(OLDER), named);
  assert.deepEqual(named['xmpMM:Pantry'], [['xmp:CreatorTool', 'Pantry Tool Old'], ['xmpMM:DocumentID', 'xmp.did:pantry-old'], ['dc:creator', 'Quinn Marlowe']]);
  assert.deepEqual(named['xmpMM:DerivedFrom'].map(([f]) => f.replace(/^.*#/, '')), ['documentID', 'instanceID', 'filePath']);
});

test('an earlier packet\'s struct people, tools and paths are its old values, and its IDs are not', () => {
  const m = readMetadata(updated(wrap(OLDER), wrap(NOW)));
  assert.deepEqual(m.older.map((o) => [o.key, o.value]), [
    ['xmpMM:Pantry', 'Pantry Tool Old'], ['xmpMM:Pantry', 'Quinn Marlowe'],
    ['xmpMM:DerivedFrom', 'C:/Users/jdoe/Desktop/old-source.indd'], ['xmpMM:History', 'Old Agent 17.0'],
  ]);
  const note = olderNote(m.older);
  assert.match(note, /xmpMM:Pantry “Pantry Tool Old”, xmpMM:Pantry “Quinn Marlowe”, xmpMM:DerivedFrom “C:\/Users\/jdoe\/Desktop\/old-source\.indd” and 1 more\./);
  for (const id of OLDER_IDS) assert.ok(!note.includes(id), id);
});

test('the check after a save looks for the earlier packet\'s struct values, and finds none', async () => {
  const doc = await openFile('a.pdf', updated(wrap(OLDER), wrap(NOW)));
  const out = await doc.write({ info: { Title: 'Now' } });
  const items = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older);
  const older = items.filter((i) => i.older).flatMap((i) => i.terms);
  for (const v of OLDER_NAMES) assert.ok(older.includes(v), v);
  for (const id of OLDER_IDS) assert.ok(!older.includes(id), id);
  assert.deepEqual(checkGone(out, items.flatMap((i) => i.terms)).filter((r) => r.found.length), []);
});

test('a struct value the current packet still holds is not an earlier one', () => {
  const m = readMetadata(updated(wrap(OLDER), wrap(NOW + OLDER.replace('Old Agent 17.0', 'New Agent 18.0'))));
  assert.deepEqual(m.older.map((o) => [o.key, o.value]), [['xmpMM:History', 'Old Agent 17.0']]);
});

test('an earlier packet\'s Ingredients paths are its old values too', () => {
  const ing = '<xmpMM:Ingredients><rdf:Bag><rdf:li><rdf:Description stRef:documentID="xmp.did:ing-old" stRef:filePath="/Users/qmarlowe/placed/old-photo.psd"/></rdf:li></rdf:Bag></xmpMM:Ingredients>';
  const m = readMetadata(updated(wrap(ing), wrap(NOW)));
  assert.deepEqual(m.older.map((o) => [o.key, o.value]), [['xmpMM:Ingredients', '/Users/qmarlowe/placed/old-photo.psd']]);
  assert.deepEqual(readMetadata(updated(wrap(ing), wrap(NOW + ing))).older, []);
});

test('an earlier packet\'s paths written as plain text are its old values too, and its plain IDs are not', () => {
  const plain = '<xmpMM:History><rdf:Seq><rdf:li>C:/Users/jdoe/Desktop/plain-history.indd</rdf:li><rdf:li>xmp.iid:plain-event</rdf:li></rdf:Seq></xmpMM:History>'
    + '<xmpMM:DerivedFrom rdf:resource="file:///C:/Users/jdoe/Desktop/plain-source.indd"/>';
  const named = {};
  const f = parseXmp(wrap(plain), named);
  assert.deepEqual(f['xmpMM:History'], ['C:/Users/jdoe/Desktop/plain-history.indd', 'xmp.iid:plain-event']);
  assert.equal(f['xmpMM:DerivedFrom'], 'file:///C:/Users/jdoe/Desktop/plain-source.indd');
  assert.deepEqual(named['xmpMM:DerivedFrom'], [['xmpMM:DerivedFrom', 'file:///C:/Users/jdoe/Desktop/plain-source.indd']]);
  const m = readMetadata(updated(wrap(plain), wrap(NOW)));
  assert.deepEqual(m.older.map((o) => [o.key, o.value]), [
    ['xmpMM:DerivedFrom', 'file:///C:/Users/jdoe/Desktop/plain-source.indd'], ['xmpMM:History', 'C:/Users/jdoe/Desktop/plain-history.indd'],
  ]);
  assert.deepEqual(readMetadata(updated(wrap(plain), wrap(NOW + plain))).older, []);
});

// An Illustrator or InDesign list of placed files: each item's linkForm and
// a reference to the file, with its path, as a nested struct.
const MANIFEST = '<xmpMM:Manifest xmlns:stMfs="http://ns.adobe.com/xap/1.0/sType/ManifestItem#"><rdf:Bag>'
  + '<rdf:li rdf:parseType="Resource"><stMfs:linkForm>EmbedByReference</stMfs:linkForm><stMfs:reference rdf:parseType="Resource">'
  + '<stRef:filePath>C:/Users/jdoe/Desktop/logo.ai</stRef:filePath><stRef:documentID>xmp.did:manifest-1</stRef:documentID>'
  + '<stRef:instanceID>xmp.iid:manifest-1</stRef:instanceID></stMfs:reference></rdf:li>'
  + '<rdf:li><rdf:Description stMfs:linkForm="ReferenceStream"><stMfs:reference>'
  + '<rdf:Description stRef:filePath="file:///D:/Work/jdoe/logo.ai" stRef:documentID="xmp.did:manifest-2"/></stMfs:reference></rdf:Description></rdf:li>'
  + '</rdf:Bag></xmpMM:Manifest>';
const MANIFEST_PATHS = ['C:/Users/jdoe/Desktop/logo.ai', 'file:///D:/Work/jdoe/logo.ai'];

test('a Manifest\'s placed-file paths show with it, and are checked for and removed on save', async () => {
  const f = parseXmp(wrap(MANIFEST));
  for (const v of MANIFEST_PATHS) assert.ok(f['xmpMM:Manifest'].includes(v), v);
  const bytes = pdf(wrap(MANIFEST));
  assertAbsent(writeMetadata(bytes, { removeAll: true }), MANIFEST_PATHS);
  const doc = await openFile('a.pdf', bytes);
  const out = await doc.write({ removeAll: true });
  const terms = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older).flatMap((i) => i.terms);
  for (const v of MANIFEST_PATHS) assert.ok(terms.includes(v), v);
  assert.deepEqual(checkGone(out, terms).filter((r) => r.found.length), []);
});

test('an earlier packet\'s Manifest paths are its old values too, and its IDs and link forms are not', async () => {
  const m = readMetadata(updated(wrap(MANIFEST), wrap(NOW)));
  assert.deepEqual(m.older.map((o) => [o.key, o.value]), MANIFEST_PATHS.map((p) => ['xmpMM:Manifest', p]));
  assert.match(olderNote(m.older), /xmpMM:Manifest “C:\/Users\/jdoe\/Desktop\/logo\.ai”/);
  assert.deepEqual(readMetadata(updated(wrap(MANIFEST), wrap(NOW + MANIFEST))).older, []);
  const doc = await openFile('a.pdf', updated(wrap(MANIFEST), wrap(NOW)));
  const out = await doc.write({ info: { Title: 'Now' } });
  const items = oldValuesToCheck(fieldList('pdf'), doc.raw, doc.reread(out).values, doc.extra, doc.older);
  const older = items.filter((i) => i.older).flatMap((i) => i.terms);
  for (const v of MANIFEST_PATHS) assert.ok(older.includes(v), v);
  for (const v of ['xmp.did:manifest-1', 'xmp.iid:manifest-1', 'xmp.did:manifest-2', 'EmbedByReference', 'ReferenceStream']) assert.ok(!older.includes(v), v);
  assert.deepEqual(checkGone(out, items.flatMap((i) => i.terms)).filter((r) => r.found.length), []);
});

test('under a new cache version', () => {
  const sw = readFileSync(new URL('../sw.js', import.meta.url), 'utf8');
  assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 207);
});
