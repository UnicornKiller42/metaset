// Office Open XML metadata: read and write docProps in DOCX, XLSX and PPTX.
// The guarantees: the new values read back, the old docProps values are in
// no byte of the output (compressed parts included), every other part is
// copied byte for byte, and unzip, Python and (on macOS) textutil still
// open the result.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, rmSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readOfficeMetadata, writeOfficeMetadata, packageTexts, OfficeError, toW3cdtf } from '../src/office.js';
import { readZip } from '../src/zip.js';

const dec = new TextDecoder();

// ---------------------------------------------------------------- fixture builder (independent of src/zip.js)

function crc32(buf) {
  let c = ~0;
  for (const b of buf) {
    c ^= b;
    for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
  }
  return ~c >>> 0;
}

// parts: [[name, text, { descriptor, stored }]]
function zip(parts) {
  const chunks = [];
  const central = [];
  let offset = 0;
  for (const [n, text, opt = {}] of parts) {
    const data = Buffer.from(text, 'utf8');
    const name = Buffer.from(n, 'utf8');
    const method = opt.stored ? 0 : 8;
    const body = method ? deflateRawSync(data) : data;
    const crc = crc32(data);
    const flags = (opt.descriptor ? 8 : 0) | 0x800;
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(flags, 6);
    lh.writeUInt16LE(method, 8);
    lh.writeUInt16LE(0x21, 12);
    if (!opt.descriptor) {
      lh.writeUInt32LE(crc, 14);
      lh.writeUInt32LE(body.length, 18);
      lh.writeUInt32LE(data.length, 22);
    }
    lh.writeUInt16LE(name.length, 26);
    const rec = [lh, name, body];
    if (opt.descriptor) {
      const d = Buffer.alloc(16);
      d.writeUInt32LE(0x08074b50, 0);
      d.writeUInt32LE(crc, 4);
      d.writeUInt32LE(body.length, 8);
      d.writeUInt32LE(data.length, 12);
      rec.push(d);
    }
    const r = Buffer.concat(rec);
    chunks.push(r);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(flags, 8);
    cd.writeUInt16LE(method, 10);
    cd.writeUInt16LE(0x21, 14);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(body.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(name.length, 28);
    cd.writeUInt32LE(offset, 42);
    central.push(Buffer.concat([cd, name]));
    offset += r.length;
  }
  const cdBuf = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(parts.length, 8);
  eocd.writeUInt16LE(parts.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...chunks, cdBuf, eocd]));
}

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const CT_CORE = 'application/vnd.openxmlformats-package.core-properties+xml';
const CT_APP = 'application/vnd.openxmlformats-officedocument.extended-properties+xml';
const CT_CUSTOM = 'application/vnd.openxmlformats-officedocument.custom-properties+xml';
const REL_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const REL_CORE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
const REL_APP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';
const REL_CUSTOM = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties';

const MAIN = {
  docx: ['word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
  xlsx: ['xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
  pptx: ['ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'],
};

const OLD = {
  creator: 'Olga Oldauthor',
  lastModifiedBy: 'Lars Lastsaver',
  title: 'Old secret title',
  subject: 'Old subject line',
  keywords: 'oldkeyword1, oldkeyword2',
  description: 'Old description text',
  category: 'Oldcategory',
  revision: '17',
  created: '2019-03-04T05:06:07Z',
  modified: '2019-08-09T10:11:12Z',
  lastPrinted: '2019-05-05T05:05:05Z',
  company: 'Oldcompany Holding AG',
  manager: 'Manfred Oldmanager',
  template: 'OldTemplate.dotm',
};

const coreXml = (o = OLD) =>
  DECL +
  '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
  `<dc:title>${o.title}</dc:title><dc:subject>${o.subject}</dc:subject><dc:creator>${o.creator}</dc:creator>` +
  `<cp:keywords>${o.keywords}</cp:keywords><dc:description>${o.description}</dc:description>` +
  `<cp:lastModifiedBy>${o.lastModifiedBy}</cp:lastModifiedBy><cp:revision>${o.revision}</cp:revision>` +
  `<cp:lastPrinted>${o.lastPrinted}</cp:lastPrinted>` +
  `<dcterms:created xsi:type="dcterms:W3CDTF">${o.created}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${o.modified}</dcterms:modified>` +
  `<cp:category>${o.category}</cp:category><dc:language>de-DE</dc:language></cp:coreProperties>`;

const appXml = (kind, o = OLD) =>
  DECL +
  '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
  `<Template>${o.template}</Template><TotalTime>731</TotalTime><Pages>1</Pages><Words>3</Words>` +
  `<Application>${kind === 'xlsx' ? 'Microsoft Excel' : kind === 'pptx' ? 'Microsoft Office PowerPoint' : 'Microsoft Office Word'}</Application><DocSecurity>0</DocSecurity>` +
  '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Title</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>' +
  // Word keeps its copy of the title under the Title pair, as Word writes it.
  `<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>${kind === 'docx' ? o.title : 'Sheet1'}</vt:lpstr></vt:vector></TitlesOfParts>` +
  `<Manager>${o.manager}</Manager><Company>${o.company}</Company><AppVersion>16.0000</AppVersion></Properties>`;

const customXml = () =>
  DECL +
  '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
  '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ClientName"><vt:lpwstr>Oldclient Customer GmbH</vt:lpwstr></property>' +
  '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="MSIP_Label_Owner"><vt:lpwstr>oldowner@example.com</vt:lpwstr></property>' +
  '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="Reviewed"><vt:bool>true</vt:bool></property>' +
  '</Properties>';

const BODY = {
  docx: DECL + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello metaset body text</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
  xlsx: DECL + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
  pptx: DECL + '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>',
};

// A minimal package of the given kind.
// opts: { core, app, custom, docProps = true, extra: [[name, text, contentType?]], ctFirst = true, descriptor }
function pkg(kind, opts = {}) {
  const docProps = opts.docProps ?? true;
  const [main, mainCt] = MAIN[kind];
  const overrides = [[`/${main}`, mainCt]];
  const rels = [['rId1', REL_DOC, main]];
  const parts = [];
  if (docProps) {
    overrides.push(['/docProps/core.xml', CT_CORE], ['/docProps/app.xml', CT_APP]);
    rels.push(['rId2', REL_CORE, 'docProps/core.xml'], ['rId3', REL_APP, 'docProps/app.xml']);
  }
  if (opts.custom) {
    overrides.push(['/docProps/custom.xml', CT_CUSTOM]);
    rels.push(['rId4', REL_CUSTOM, 'docProps/custom.xml']);
  }
  for (const [name, , ct] of opts.extra ?? []) if (ct) overrides.push([`/${name}`, ct]);
  const ct =
    DECL +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    overrides.map(([p, t]) => `<Override PartName="${p}" ContentType="${t}"/>`).join('') +
    '</Types>';
  const relsXml =
    DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    rels.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('') +
    '</Relationships>';
  const d = { descriptor: !!opts.descriptor };
  parts.push(['_rels/.rels', relsXml, d], [main, BODY[kind], d]);
  if (docProps) parts.push(['docProps/core.xml', opts.core ?? coreXml(), d], ['docProps/app.xml', opts.app ?? appXml(kind), { stored: true }]);
  if (opts.custom) parts.push(['docProps/custom.xml', opts.custom, d]);
  for (const [name, text] of opts.extra ?? []) parts.push([name, text, d]);
  // Word puts [Content_Types].xml first; put it last here to check reordering.
  if (opts.ctFirst === false) parts.push(['[Content_Types].xml', ct, d]);
  else parts.unshift(['[Content_Types].xml', ct, d]);
  return zip(parts);
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const COMMENTS_DOCX = () =>
  pkg('docx', {
    extra: [
      ['word/comments.xml', `${DECL}<w:comments ${W}><w:comment w:id="0" w:author="Cora Commenter" w:date="2020-01-01T00:00:00Z" w:initials="CC"><w:p><w:r><w:t>Fix this</w:t></w:r></w:p></w:comment></w:comments>`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'],
      ['word/footnotes.xml', `${DECL}<w:footnotes ${W}><w:footnote w:id="1"><w:p><w:del w:id="9" w:author="Felix Footnoter" w:date="2020-01-01T00:00:00Z"><w:r><w:delText>x</w:delText></w:r></w:del></w:p></w:footnote></w:footnotes>`],
      ['word/settings.xml', `${DECL}<w:settings ${W}><w:rsids><w:rsidRoot w:val="00A1B2C3"/></w:rsids></w:settings>`],
      ['word/people.xml', `${DECL}<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Cora Commenter"><w15:presenceInfo w15:providerId="AD" w15:userId="S::cora@example.com::1234"/></w15:person></w15:people>`],
      ['word/document2.xml', `${DECL}<w:document ${W}><w:body><w:p><w:ins w:id="1" w:author="Tracy Tracker" w:date="2020-01-01T00:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins><w:r><w:rPr><w:rPrChange w:id="2" w:author="Rita Reformatter"><w:rPr/></w:rPrChange></w:rPr></w:r></w:p></w:body></w:document>`],
    ],
  });

const FIXTURES = {
  docx: () => pkg('docx'),
  xlsx: () => pkg('xlsx', { descriptor: true }),
  pptx: () => pkg('pptx', { ctFirst: false }),
  comments: COMMENTS_DOCX,
  custom: () => pkg('docx', { custom: customXml() }),
  unicode: () => pkg('docx', { core: coreXml({ ...OLD, creator: 'Jürgen Müller', lastModifiedBy: 'J&#252;rgen M&#252;ller (Büro)' }) }),
};

// ---------------------------------------------------------------- checks

const have = (cmd) => {
  try {
    execFileSync('/bin/sh', ['-c', `command -v ${cmd}`], { stdio: 'pipe' });
    return true;
  } catch {
    return false;
  }
};
const HAVE_UNZIP = have('unzip');
const HAVE_PYTHON = have('python3');
const HAVE_TEXTUTIL = existsSync('/usr/bin/textutil');

function withTemp(bytes, ext, fn) {
  const dir = mkdtempSync(join(tmpdir(), 'metaset-office-'));
  const file = join(dir, `out.${ext}`);
  try {
    writeFileSync(file, bytes);
    return fn(file);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

function assertValidZip(bytes) {
  withTemp(bytes, 'zip', (file) => {
    if (HAVE_UNZIP) assert.match(execFileSync('unzip', ['-t', file], { encoding: 'utf8' }), /No errors detected/);
    if (HAVE_PYTHON) {
      execFileSync('python3', ['-I', '-c', 'import sys, zipfile\nz = zipfile.ZipFile(sys.argv[1])\nbad = z.testzip()\nsys.exit("bad entry: %s" % bad if bad else 0)', file], { stdio: 'pipe' });
    }
  });
}

// The value is nowhere: not in the raw bytes, not in any inflated part,
// in UTF-8, XML-escaped or Latin-1 form.
function assertAbsent(bytes, value) {
  const forms = new Set([
    Buffer.from(value, 'utf8'),
    Buffer.from(value, 'latin1'),
    Buffer.from(value.replace(/[^\x00-\x7f]/g, (c) => `&#${c.codePointAt(0)};`), 'utf8'),
    Buffer.from(value.replace(/[^\x00-\x7f]/g, (c) => `&#x${c.codePointAt(0).toString(16).toUpperCase()};`), 'utf8'),
  ]);
  const raw = Buffer.from(bytes);
  for (const f of forms) assert.ok(!raw.includes(f), `"${value}" survives in the raw bytes`);
  for (const { name, text } of packageTexts(bytes)) {
    for (const f of forms) assert.ok(!Buffer.from(text, 'utf8').includes(f), `"${value}" survives in ${name}`);
  }
}

const rawRecords = (bytes) => {
  const map = new Map();
  for (const e of readZip(bytes).entries) map.set(e.name, Buffer.from(bytes.subarray(e.localOffset, e.rawEnd)));
  return map;
};

function assertUntouchedIdentical(before, after, changed) {
  const a = rawRecords(before);
  const b = rawRecords(after);
  for (const [name, rec] of a) {
    if (changed.includes(name)) continue;
    assert.ok(b.has(name), `${name} is missing from the output`);
    assert.ok(rec.equals(b.get(name)), `${name} is not byte-identical`);
  }
}

const NEW = {
  core: {
    creator: 'Grace Newauthor',
    lastModifiedBy: 'Grace Newauthor',
    title: 'Bewerbung Projektleitung',
    subject: null,
    keywords: '',
    description: null,
    category: null,
    revision: '2',
    created: '2024-02-03T10:11:12+01:00',
    modified: new Date(Date.UTC(2024, 1, 4, 8, 9, 0)),
    lastPrinted: null,
  },
  app: { Company: null, Manager: '', Template: 'Normal.dotm', TotalTime: '4', Application: 'Microsoft Office Word', AppVersion: '16.0000' },
};

const OLD_VALUES = ['Olga Oldauthor', 'Lars Lastsaver', 'Old secret title', 'Old subject line', 'oldkeyword1', 'Old description text', 'Oldcategory', 'Oldcompany Holding AG', 'Manfred Oldmanager', 'OldTemplate.dotm', '2019-03-04', '2019-08-09', '2019-05-05', '>17<', '>731<'];

// ---------------------------------------------------------------- tests

describe('readOfficeMetadata', () => {
  for (const kind of ['docx', 'xlsx', 'pptx']) {
    test(`${kind}: kind, core, app`, () => {
      const m = readOfficeMetadata(FIXTURES[kind]());
      assert.equal(m.kind, kind);
      assert.equal(m.hasCore, true);
      assert.equal(m.hasApp, true);
      assert.equal(m.core.creator, OLD.creator);
      assert.equal(m.core.lastModifiedBy, OLD.lastModifiedBy);
      assert.equal(m.core.title, OLD.title);
      assert.equal(m.core.revision, '17');
      assert.equal(m.core.created, '2019-03-04T05:06:07Z');
      assert.equal(m.core.modified, '2019-08-09T10:11:12Z');
      assert.equal(m.core.lastPrinted, '2019-05-05T05:05:05Z');
      assert.equal(m.core.contentStatus, null);
      assert.equal(m.core.language, 'de-DE');
      assert.equal(m.app.Company, OLD.company);
      assert.equal(m.app.Manager, OLD.manager);
      assert.equal(m.app.TotalTime, '731');
      assert.equal(m.app.AppVersion, '16.0000');
      assert.ok(!('HeadingPairs' in m.app));
      assert.deepEqual(m.custom, {});
      assert.deepEqual(m.warnings, []);
    });
  }

  test('custom.xml properties', () => {
    const m = readOfficeMetadata(FIXTURES.custom());
    assert.equal(m.hasCustom, true);
    assert.deepEqual(m.custom, { ClientName: 'Oldclient Customer GmbH', MSIP_Label_Owner: 'oldowner@example.com', Reviewed: 'true' });
  });

  test('non-ASCII author, raw UTF-8 and character references', () => {
    const m = readOfficeMetadata(FIXTURES.unicode());
    assert.equal(m.core.creator, 'Jürgen Müller');
    assert.equal(m.core.lastModifiedBy, 'Jürgen Müller (Büro)');
  });

  test('missing docProps', () => {
    const m = readOfficeMetadata(pkg('docx', { docProps: false }));
    assert.equal(m.hasCore, false);
    assert.equal(m.hasApp, false);
    assert.equal(m.core.creator, null);
    assert.deepEqual(m.app, {});
  });

  test('warns about comment authors, tracked changes and people.xml', () => {
    const m = readOfficeMetadata(FIXTURES.comments());
    const by = (type) => m.warnings.filter((w) => w.type === type);
    assert.deepEqual(by('comment-authors')[0].names, ['Cora Commenter']);
    assert.deepEqual(by('comment-authors')[0].parts, ['word/comments.xml']);
    const tracked = by('tracked-change-authors')[0];
    assert.deepEqual(tracked.names.sort(), ['Felix Footnoter', 'Rita Reformatter', 'Tracy Tracker']);
    assert.deepEqual(tracked.parts.sort(), ['word/document2.xml', 'word/footnotes.xml']);
    assert.deepEqual(by('people')[0].names, ['Cora Commenter']);
    assert.ok(!m.warnings.some((w) => /settings/.test(w.parts.join())), 'rsids are not reported');
  });

  test('warns about xlsx comment authors and persons, pptx comment authors', () => {
    const x = readOfficeMetadata(
      pkg('xlsx', {
        extra: [
          ['xl/comments1.xml', `${DECL}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Xavier Excel</author></authors><commentList/></comments>`],
          ['xl/persons/person.xml', `${DECL}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Petra Person" id="{1}" userId="petra@example.com" providerId="AD"/></personList>`],
        ],
      }),
    );
    assert.deepEqual(x.warnings.find((w) => w.type === 'comment-authors').names, ['Xavier Excel']);
    assert.deepEqual(x.warnings.find((w) => w.type === 'people').names, ['Petra Person']);
    const p = readOfficeMetadata(
      pkg('pptx', {
        extra: [['ppt/commentAuthors.xml', `${DECL}<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="1" name="Paula Pointer" initials="PP" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`]],
      }),
    );
    assert.deepEqual(p.warnings.find((w) => w.type === 'comment-authors').names, ['Paula Pointer']);
  });

  test('rejects OLE files and non-zips', () => {
    const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
    assert.throws(() => readOfficeMetadata(ole), OfficeError);
    assert.throws(() => readOfficeMetadata(new TextEncoder().encode('%PDF-1.7')), OfficeError);
    assert.throws(() => readOfficeMetadata(zip([['a.txt', 'x']])), /Content_Types/);
  });
});

describe('writeOfficeMetadata', () => {
  for (const kind of ['docx', 'xlsx', 'pptx', 'unicode', 'custom']) {
    test(`${kind}: round trip, old values gone, other parts byte-identical, valid zip`, () => {
      const before = FIXTURES[kind]();
      const out = writeOfficeMetadata(before, NEW);
      const m = readOfficeMetadata(out);
      assert.equal(m.core.creator, 'Grace Newauthor');
      assert.equal(m.core.lastModifiedBy, 'Grace Newauthor');
      assert.equal(m.core.title, 'Bewerbung Projektleitung');
      assert.equal(m.core.revision, '2');
      assert.equal(m.core.created, '2024-02-03T09:11:12Z');
      assert.equal(m.core.modified, '2024-02-04T08:09:00Z');
      for (const k of ['subject', 'keywords', 'description', 'category', 'lastPrinted']) assert.equal(m.core[k], null, k);
      assert.equal(m.core.language, 'de-DE', 'unchanged fields are kept');
      assert.equal(m.app.Company, undefined);
      assert.equal(m.app.Manager, undefined);
      assert.equal(m.app.Template, 'Normal.dotm');
      assert.equal(m.app.TotalTime, '4');
      assert.equal(m.app.DocSecurity, '0');
      assert.equal(m.app.Pages, '1');
      for (const v of OLD_VALUES) assertAbsent(out, v);
      if (kind === 'unicode') assertAbsent(out, 'Jürgen');
      assertUntouchedIdentical(before, out, ['docProps/core.xml', 'docProps/app.xml']);
      assert.equal(readZip(out).entries[0].name, '[Content_Types].xml');
      assert.deepEqual(readZip(out).entries.map((e) => e.name).sort(), readZip(before).entries.map((e) => e.name).sort());
      if (kind === 'custom') assert.equal(m.custom.ClientName, 'Oldclient Customer GmbH', 'custom kept when not changed');
      assertValidZip(out);
    });
  }

  test('core.xml is W3CDTF with xsi:type, UTC, and the vector parts of app.xml survive', () => {
    const out = writeOfficeMetadata(FIXTURES.docx(), NEW);
    const texts = Object.fromEntries(packageTexts(out).map((p) => [p.name, p.text]));
    const core = texts['docProps/core.xml'];
    assert.match(core, /<dcterms:created xsi:type="dcterms:W3CDTF">2024-02-03T09:11:12Z<\/dcterms:created>/);
    assert.match(core, /<dcterms:modified xsi:type="dcterms:W3CDTF">2024-02-04T08:09:00Z<\/dcterms:modified>/);
    assert.match(core, /^<\?xml version="1.0" encoding="UTF-8" standalone="yes"\?>/);
    assert.match(texts['docProps/app.xml'], /<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Bewerbung Projektleitung<\/vt:lpstr><\/vt:vector><\/TitlesOfParts>/);
  });

  test('missing keys keep, untouched parts of the package are not rewritten', () => {
    const before = FIXTURES.docx();
    const out = writeOfficeMetadata(before, { core: { creator: 'Only Creator' } });
    const m = readOfficeMetadata(out);
    assert.equal(m.core.creator, 'Only Creator');
    assert.equal(m.core.lastModifiedBy, OLD.lastModifiedBy);
    assert.equal(m.core.created, '2019-03-04T05:06:07Z');
    assert.equal(m.app.Company, OLD.company);
    assertAbsent(out, 'Olga Oldauthor');
    assertUntouchedIdentical(before, out, ['docProps/core.xml']);
  });

  test('missing docProps: core.xml and app.xml are created with rels and content types', () => {
    const before = pkg('docx', { docProps: false });
    const out = writeOfficeMetadata(before, { core: { creator: 'New Person', created: '2024-01-01T00:00:00Z' }, app: { Application: 'Microsoft Office Word', AppVersion: '16.0000' } });
    const m = readOfficeMetadata(out);
    assert.equal(m.hasCore, true);
    assert.equal(m.hasApp, true);
    assert.equal(m.core.creator, 'New Person');
    assert.equal(m.app.Application, 'Microsoft Office Word');
    const texts = Object.fromEntries(packageTexts(out).map((p) => [p.name, p.text]));
    assert.match(texts['[Content_Types].xml'], /<Override PartName="\/docProps\/core.xml" ContentType="application\/vnd.openxmlformats-package.core-properties\+xml"\/>/);
    assert.match(texts['[Content_Types].xml'], /<Override PartName="\/docProps\/app.xml" ContentType="application\/vnd.openxmlformats-officedocument.extended-properties\+xml"\/>/);
    assert.match(texts['_rels/.rels'], /Type="http:\/\/schemas.openxmlformats.org\/package\/2006\/relationships\/metadata\/core-properties" Target="docProps\/core.xml"/);
    assert.match(texts['_rels/.rels'], /Type="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships\/extended-properties" Target="docProps\/app.xml"/);
    assert.equal((texts['_rels/.rels'].match(/Id="rId1"/g) || []).length, 1, 'relationship ids stay unique');
    assert.equal(readZip(out).entries[0].name, '[Content_Types].xml');
    assertUntouchedIdentical(before, out, ['[Content_Types].xml', '_rels/.rels']);
    assertValidZip(out);
    if (HAVE_TEXTUTIL) {
      withTemp(out, 'docx', (file) => assert.match(execFileSync('/usr/bin/textutil', ['-convert', 'txt', '-stdout', file], { encoding: 'utf8' }), /Hello metaset body text/));
    }
  });

  test('missing docProps and nothing to write: package unchanged apart from the container', () => {
    const before = pkg('docx', { docProps: false });
    const out = writeOfficeMetadata(before, { core: { creator: null } });
    assert.equal(readOfficeMetadata(out).hasCore, false);
    assertUntouchedIdentical(before, out, []);
  });

  test('custom: set, add, remove, keep type', () => {
    const before = FIXTURES.custom();
    const out = writeOfficeMetadata(before, { custom: { ClientName: 'Newclient', MSIP_Label_Owner: null, Reviewed: 'false', Added: 'Ä value' } });
    const m = readOfficeMetadata(out);
    assert.deepEqual(m.custom, { ClientName: 'Newclient', Reviewed: 'false', Added: 'Ä value' });
    const text = packageTexts(out).find((p) => p.name === 'docProps/custom.xml').text;
    assert.match(text, /name="Reviewed"><vt:bool>false<\/vt:bool>/);
    assert.match(text, /pid="5" name="Added"><vt:lpwstr>Ä value<\/vt:lpwstr>/);
    assertAbsent(out, 'Oldclient Customer');
    assertAbsent(out, 'oldowner@example.com');
    assertUntouchedIdentical(before, out, ['docProps/custom.xml']);
    assertValidZip(out);
  });

  test('a date on a day the month does not have is noted and kept as written', () => {
    for (const created of ['2023-02-29T10:00:00Z', '2024-04-31T10:00:00Z', '2024-01-01T24:00:00Z']) {
      const before = pkg('docx', { core: coreXml({ ...OLD, created }) });
      const m = readOfficeMetadata(before);
      assert.equal(m.core.created, created);
      assert.ok(m.warnings.some((w) => w.type === 'bad-date' && w.field === 'created'), created);
      const out = writeOfficeMetadata(before, { core: { title: 'New title' } });
      assert.equal(readOfficeMetadata(out).core.created, created);
    }
    assert.equal(toW3cdtf('2024-02-29T10:00:00Z'), '2024-02-29T10:00:00Z');
    assert.equal(toW3cdtf('2024-02-29T23:30:00-01:00'), '2024-03-01T00:30:00Z');
  });

  test('custom: a value that does not fit the type becomes text', () => {
    const prop = (pid, name, typed) => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${name}">${typed}</property>`;
    const custom = DECL
      + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
      + prop(2, 'Count', '<vt:i4>42</vt:i4>') + prop(3, 'Price', '<vt:r8>1.5</vt:r8>') + prop(4, 'Reviewed', '<vt:bool>true</vt:bool>')
      + prop(5, 'Due', '<vt:filetime>2020-01-01T00:00:00Z</vt:filetime>') + prop(6, 'Kept', '<vt:i4>1</vt:i4>') + prop(7, 'Big', '<vt:i4>1</vt:i4>')
      + '</Properties>';
    const out = writeOfficeMetadata(pkg('docx', { custom }), { custom: { Count: 'about 40', Price: 'n/a', Reviewed: 'yes', Due: 'next week', Kept: ' 7 ', Big: '3000000000' } });
    const text = packageTexts(out).find((p) => p.name === 'docProps/custom.xml').text;
    assert.match(text, /name="Count"><vt:lpwstr>about 40<\/vt:lpwstr>/);
    assert.match(text, /name="Price"><vt:lpwstr>n\/a<\/vt:lpwstr>/);
    assert.match(text, /name="Reviewed"><vt:lpwstr>yes<\/vt:lpwstr>/);
    assert.match(text, /name="Due"><vt:lpwstr>next week<\/vt:lpwstr>/);
    assert.match(text, /name="Kept"><vt:i4> 7 <\/vt:i4>/);
    assert.match(text, /name="Big"><vt:lpwstr>3000000000<\/vt:lpwstr>/);
    assert.deepEqual(readOfficeMetadata(out).custom, { Count: 'about 40', Price: 'n/a', Reviewed: 'yes', Due: 'next week', Kept: ' 7 ', Big: '3000000000' });
  });

  test('custom: removing every property removes the part', () => {
    const out = writeOfficeMetadata(FIXTURES.custom(), { custom: { ClientName: null, MSIP_Label_Owner: '', Reviewed: null } });
    const m = readOfficeMetadata(out);
    assert.equal(m.hasCustom, false);
    assert.ok(!readZip(out).entries.some((e) => e.name === 'docProps/custom.xml'));
    const texts = Object.fromEntries(packageTexts(out).map((p) => [p.name, p.text]));
    assert.doesNotMatch(texts['[Content_Types].xml'], /custom/);
    assert.doesNotMatch(texts['_rels/.rels'], /custom-properties/);
    assertValidZip(out);
  });

  test('custom: created when missing', () => {
    const out = writeOfficeMetadata(FIXTURES.docx(), { custom: { Project: 'metaset' } });
    const m = readOfficeMetadata(out);
    assert.deepEqual(m.custom, { Project: 'metaset' });
    const texts = Object.fromEntries(packageTexts(out).map((p) => [p.name, p.text]));
    assert.match(texts['[Content_Types].xml'], /PartName="\/docProps\/custom.xml" ContentType="application\/vnd.openxmlformats-officedocument.custom-properties\+xml"/);
    assert.match(texts['_rels/.rels'], /custom-properties" Target="docProps\/custom.xml"/);
    assertValidZip(out);
  });

  test('removeAll: core and app personal fields empty, custom.xml gone with its rels and content type', () => {
    const before = FIXTURES.custom();
    const out = writeOfficeMetadata(before, {}, { removeAll: true });
    const m = readOfficeMetadata(out);
    for (const [k, v] of Object.entries(m.core)) assert.equal(v, null, k);
    for (const k of ['Company', 'Manager', 'Template', 'TotalTime', 'Application', 'AppVersion']) assert.equal(m.app[k], undefined, k);
    assert.equal(m.app.Pages, '1', 'statistics are kept');
    assert.equal(m.hasCore, true);
    assert.equal(m.hasCustom, false);
    assert.deepEqual(m.custom, {});
    assert.ok(!readZip(out).entries.some((e) => /custom/.test(e.name)));
    const texts = Object.fromEntries(packageTexts(out).map((p) => [p.name, p.text]));
    assert.doesNotMatch(texts['[Content_Types].xml'], /custom/);
    assert.doesNotMatch(texts['_rels/.rels'], /custom/);
    for (const v of [...OLD_VALUES, 'Oldclient', 'oldowner@example.com', 'de-DE']) assertAbsent(out, v);
    assertUntouchedIdentical(before, out, ['docProps/core.xml', 'docProps/app.xml', 'docProps/custom.xml', '[Content_Types].xml', '_rels/.rels']);
    assertValidZip(out);
  });

  test('removeAll with a preset on top', () => {
    const out = writeOfficeMetadata(FIXTURES.docx(), { core: { creator: 'Preset Person' }, app: { Application: 'Microsoft Office Word', AppVersion: '16.0000' } }, { removeAll: true });
    const m = readOfficeMetadata(out);
    assert.equal(m.core.creator, 'Preset Person');
    assert.equal(m.core.lastModifiedBy, null);
    assert.equal(m.app.Application, 'Microsoft Office Word');
    assert.equal(m.app.Company, undefined);
  });

  test('comments and tracked changes: metadata written, warnings still raised, those parts untouched', () => {
    const before = FIXTURES.comments();
    const out = writeOfficeMetadata(before, NEW);
    const m = readOfficeMetadata(out);
    assert.equal(m.core.creator, 'Grace Newauthor');
    assert.ok(m.warnings.some((w) => w.type === 'comment-authors' && w.names.includes('Cora Commenter')));
    assert.ok(m.warnings.some((w) => w.type === 'tracked-change-authors' && w.names.includes('Tracy Tracker')));
    assertUntouchedIdentical(before, out, ['docProps/core.xml', 'docProps/app.xml']);
    assertValidZip(out);
  });

  test('pptx with [Content_Types].xml last: it moves first, nothing else moves', () => {
    const before = FIXTURES.pptx();
    const out = writeOfficeMetadata(before, NEW);
    const names = readZip(out).entries.map((e) => e.name);
    const orig = readZip(before).entries.map((e) => e.name);
    assert.deepEqual(names, ['[Content_Types].xml', ...orig.filter((n) => n !== '[Content_Types].xml')]);
    assertValidZip(out);
  });

  test('values that need escaping and control characters', () => {
    const out = writeOfficeMetadata(FIXTURES.docx(), { core: { title: 'A & B <c> "d" \u0001end' }, app: { Company: 'X & Y' }, custom: { 'K "q"': 'v<' } });
    const m = readOfficeMetadata(out);
    assert.equal(m.core.title, 'A & B <c> "d" end');
    assert.equal(m.app.Company, 'X & Y');
    assert.deepEqual(m.custom, { 'K "q"': 'v<' });
  });

  test('bad input is refused', () => {
    assert.throws(() => writeOfficeMetadata(FIXTURES.docx(), { core: { created: 'last tuesday' } }), /not a date/);
    assert.throws(() => writeOfficeMetadata(FIXTURES.docx(), { core: { author: 'x' } }), /unknown field/);
    assert.throws(() => writeOfficeMetadata(FIXTURES.docx(), { app: { TitlesOfParts: 'x' } }), /structured/);
  });

  test('textutil opens a written docx', { skip: !HAVE_TEXTUTIL && '/usr/bin/textutil missing' }, () => {
    for (const fixture of ['docx', 'comments', 'unicode']) {
      const out = writeOfficeMetadata(FIXTURES[fixture](), NEW);
      const text = withTemp(out, 'docx', (file) => execFileSync('/usr/bin/textutil', ['-convert', 'txt', '-stdout', file], { encoding: 'utf8' }));
      assert.match(text, /Hello metaset body text/, fixture);
    }
  });
});
