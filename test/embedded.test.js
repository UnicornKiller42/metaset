// Documents inside documents: the spreadsheet behind a Word chart (an
// .xlsx in word/embeddings) keeps its own author, company and dates, and
// links to files on the computer the file was made on (an attached
// template, a chart's data, a hyperlink) name its folders. A save clears
// the embedded documents' metadata (two levels deep); "remove everything"
// also shortens local links to the file name. OLE objects (.bin) are left
// alone and reported.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const ct = (main, extra = '') => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
  + '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
  + '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/>`
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
  + `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>${extra}</Types>`;
const pkgRels = (main) => `${XML}<Relationships xmlns="${PR}">`
  + `<Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/>`
  + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>`
  + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`;
const core = (creator, editor) => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`
  + `<dc:creator>${creator}</dc:creator><cp:lastModifiedBy>${editor}</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2019-03-04T05:06:07Z</dcterms:created></cp:coreProperties>`;
const app = (company, application) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + `<Application>${application}</Application><Company>${company}</Company></Properties>`;
const relsOf = (list) => `${XML}<Relationships xmlns="${PR}">${list.join('')}</Relationships>`;
const rel = (id, type, target, external = false) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));

// Level 3: a document the depth cap leaves alone.
const deepest = () => zip([
  ['[Content_Types].xml', ct('word/document.xml')], ['_rels/.rels', pkgRels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document/>`], ['docProps/core.xml', core('Jane Deepest', 'Jane Deepest')], ['docProps/app.xml', app('Deepest Corp', 'Microsoft Word')],
]);
// Level 2: a Word document inside the spreadsheet.
const deep = () => zip([
  ['[Content_Types].xml', ct('word/document.xml')], ['_rels/.rels', pkgRels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document/>`], ['docProps/core.xml', core('Jane Deep', 'Jane Deep')], ['docProps/app.xml', app('Deep Corp', 'Microsoft Word')],
  ['word/embeddings/Deepest.docx', deepest()],
]);
// Level 1: the chart's spreadsheet, with an external link to a local workbook.
const sheet = () => zip([
  ['[Content_Types].xml', ct('xl/workbook.xml')], ['_rels/.rels', pkgRels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook/>`],
  ['xl/_rels/workbook.xml.rels', relsOf([rel('rId1', 'externalLink', 'externalLinks/externalLink1.xml')])],
  ['xl/externalLinks/externalLink1.xml', `${XML}<externalLink><externalBook r:id="rId1"/></externalLink>`],
  ['xl/externalLinks/_rels/externalLink1.xml.rels', relsOf([rel('rId1', 'externalLinkPath', 'file:///C:\\Users\\jane.doe\\Desktop\\budget%202019.xlsx', true)])],
  ['docProps/core.xml', core('Jane Inner', 'Jane Inner Editor')], ['docProps/app.xml', app('Inner Corp GmbH', 'Microsoft Excel')],
  ['xl/embeddings/Microsoft_Word_Document.docx', deep()],
]);
const OLE = Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(56), Buffer.from('Jane Ole Author', 'latin1')]);

const DOC_RELS = relsOf([
  rel('rId1', 'chart', 'charts/chart1.xml'),
  rel('rId2', 'hyperlink', 'file:///C:/Users/jane.doe/Documents/portfolio.pdf#page=2', true),
  rel('rId3', 'hyperlink', 'https://example.com/jane', true),
  rel('rId4', 'oleObject', 'embeddings/oleObject1.bin'),
  rel('rId5', 'hyperlink', '\\\\fileserver\\home\\jdoe\\references.docx', true),
]);
const SETTINGS_RELS = relsOf([rel('rId1', 'attachedTemplate', 'file:///C:\\Users\\jane.doe\\AppData\\Roaming\\Microsoft\\Templates\\Normal.dotm', true)]);
const cv = () => zip([
  ['[Content_Types].xml', ct('word/document.xml')], ['_rels/.rels', pkgRels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document><w:body><w:p><w:r><w:t>Jane Doe CV</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', DOC_RELS],
  ['word/settings.xml', `${XML}<w:settings/>`],
  ['word/_rels/settings.xml.rels', SETTINGS_RELS],
  ['word/charts/chart1.xml', `${XML}<c:chartSpace><c:externalData r:id="rId1"/></c:chartSpace>`],
  ['word/charts/_rels/chart1.xml.rels', relsOf([rel('rId1', 'package', '../embeddings/Microsoft_Excel_Worksheet.xlsx')])],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', sheet()],
  ['word/embeddings/oleObject1.bin', OLE],
  ['docProps/core.xml', core('Jane Doe', 'Jane Doe')], ['docProps/app.xml', app('Doe Consulting', 'Microsoft Office Word')],
]);

const SHEET = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
const entryOf = (bytes, name) => readZip(bytes).entries.find((e) => e.name === name);
const read = (bytes, name) => Buffer.from(entryOf(bytes, name).read());
const raw = (bytes, name) => {
  const e = entryOf(bytes, name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};
// Every byte of every part, nested packages unpacked too.
function allText(bytes, depth = 0) {
  let out = '';
  for (const e of readZip(bytes).entries) {
    const d = e.read();
    out += Buffer.from(d).toString('latin1');
    if (d[0] === 0x50 && d[1] === 0x4b && depth < 5) out += allText(d, depth + 1);
  }
  return out;
}
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));

describe('embedded documents', () => {
  test('readOfficeMetadata reports them, their people, OLE objects and local links', () => {
    const w = byType(readOfficeMetadata(cv()).warnings);
    const docs = w['embedded-documents'];
    assert.ok(docs);
    assert.deepEqual(docs.parts, [SHEET]);
    assert.equal(docs.count, 1);
    assert.deepEqual(docs.names, ['Jane Inner', 'Jane Inner Editor', 'Jane Deep']);
    assert.equal(docs.dropped, true);
    const files = w['embedded-files'];
    assert.deepEqual(files.parts, [`${SHEET} > xl/embeddings/Microsoft_Word_Document.docx > word/embeddings/Deepest.docx`, 'word/embeddings/oleObject1.bin']);
    assert.equal(files.ole, 1);
    const links = w['local-file-links'];
    assert.equal(links.count, 4);
    assert.deepEqual(links.targets, [
      'C:\\Users\\jane.doe\\AppData\\Roaming\\Microsoft\\Templates\\Normal.dotm',
      'C:/Users/jane.doe/Documents/portfolio.pdf#page=2',
      '\\\\fileserver\\home\\jdoe\\references.docx',
      'C:\\Users\\jane.doe\\Desktop\\budget 2019.xlsx',
    ].sort());
    assert.deepEqual(links.names, []);
    for (const x of [docs, files, links]) assert.doesNotMatch(x.message, /safe/i);
  });

  test('a plain save clears the embedded metadata two levels deep; OLE and links stay', () => {
    const input = cv();
    const out = writeOfficeMetadata(input, { core: { creator: 'Grace Newauthor' } }, {});
    const text = allText(out);
    for (const v of ['Jane Inner', 'Inner Corp', 'Jane Deep<', 'Deep Corp']) assert.ok(!text.includes(v), v);
    assert.ok(text.includes('Jane Deepest'), 'the third level is past the cap');
    assert.ok(text.includes('Jane Ole Author'), 'OLE objects are left alone');
    assert.deepEqual(raw(out, 'word/embeddings/oleObject1.bin'), raw(input, 'word/embeddings/oleObject1.bin'));
    for (const n of ['word/_rels/document.xml.rels', 'word/_rels/settings.xml.rels', 'word/charts/_rels/chart1.xml.rels', 'word/document.xml']) {
      assert.deepEqual(raw(out, n), raw(input, n), `${n} copied as it was`);
    }
    // The spreadsheet still opens, with nothing personal in it.
    const inner = readOfficeMetadata(read(out, SHEET));
    assert.deepEqual(Object.values(inner.core).filter(Boolean), []);
    assert.equal(inner.app.Company, undefined);
    assert.ok(readZip(read(out, SHEET)).entries.some((e) => e.name === 'xl/workbook.xml'));
    const w = byType(readOfficeMetadata(out).warnings);
    assert.equal(w['embedded-documents'], undefined);
    assert.ok(w['local-file-links'], 'a plain save keeps the links');
    assert.equal(w['embedded-files'].ole, 1);
  });

  test('remove everything also shortens local links to the file name; web links stay', () => {
    const input = cv();
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    const text = allText(out);
    for (const v of ['jane.doe', 'jdoe', 'fileserver', 'Templates', 'Desktop']) assert.ok(!text.includes(v), v);
    const docRels = read(out, 'word/_rels/document.xml.rels').toString('utf8');
    assert.equal(docRels, DOC_RELS
      .replace('file:///C:/Users/jane.doe/Documents/portfolio.pdf#page=2', 'portfolio.pdf#page=2')
      .replace('\\\\fileserver\\home\\jdoe\\references.docx', 'references.docx'), 'only the Target values change');
    assert.match(read(out, 'word/_rels/settings.xml.rels').toString('utf8'), /Target="Normal\.dotm" TargetMode="External"/);
    const innerRels = read(read(out, SHEET), 'xl/externalLinks/_rels/externalLink1.xml.rels').toString('utf8');
    assert.match(innerRels, /Target="budget%202019\.xlsx" TargetMode="External"/);
    const w = byType(readOfficeMetadata(out).warnings);
    assert.equal(w['local-file-links'], undefined);
    assert.equal(w['embedded-documents'], undefined);
    // A second save has nothing left to do in these parts.
    const again = writeOfficeMetadata(out, {}, { removeAll: true });
    for (const n of [SHEET, 'word/_rels/document.xml.rels', 'word/_rels/settings.xml.rels']) assert.deepEqual(raw(again, n), raw(out, n), n);
  });

  test('removeThumbnail takes the thumbnail out of embedded documents too', () => {
    const inner = zip([
      ['[Content_Types].xml', ct('xl/workbook.xml', '<Default Extension="jpeg" ContentType="image/jpeg"/>')],
      ['_rels/.rels', relsOf([`<Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>`,
        `<Relationship Id="rId2" Type="${PR}/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/>`])],
      ['xl/workbook.xml', `${XML}<workbook/>`],
      ['docProps/thumbnail.jpeg', 'not a real picture, a first page of Jane Thumb'],
    ]);
    const outer = zip([
      ['[Content_Types].xml', ct('word/document.xml')], ['_rels/.rels', pkgRels('word/document.xml')],
      ['word/document.xml', `${XML}<w:document/>`], ['word/embeddings/Book.xlsx', inner],
    ]);
    const out = writeOfficeMetadata(outer, {}, { removeThumbnail: true });
    const z = readZip(read(out, 'word/embeddings/Book.xlsx'));
    assert.ok(!z.entries.some((e) => /thumbnail/.test(e.name)));
    assert.doesNotMatch(Buffer.from(z.entries.find((e) => e.name === '_rels/.rels').read()).toString('utf8'), /thumbnail/);
    const kept = writeOfficeMetadata(outer, {}, {});
    assert.deepEqual(raw(kept, 'word/embeddings/Book.xlsx'), raw(outer, 'word/embeddings/Book.xlsx'), 'without the option it stays');
  });

  test('local links in a UTF-16 rels part are shortened and the part stays UTF-16', () => {
    for (const [bom, enc] of [[[0xff, 0xfe], 'utf16le'], [[0xfe, 0xff], 'utf16be']]) {
      const text = SETTINGS_RELS.replace('encoding="UTF-8"', 'encoding="UTF-16"');
      const le = Buffer.from(text, 'utf16le');
      const bytes = enc === 'utf16le' ? le : Buffer.from(le).swap16();
      const input = zip([
        ['[Content_Types].xml', ct('word/document.xml')], ['_rels/.rels', pkgRels('word/document.xml')],
        ['word/document.xml', `${XML}<w:document/>`], ['word/settings.xml', `${XML}<w:settings/>`],
        ['word/_rels/settings.xml.rels', Buffer.concat([Buffer.from(bom), bytes])],
      ]);
      assert.equal(byType(readOfficeMetadata(input).warnings)['local-file-links'].count, 1, enc);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      const d = read(out, 'word/_rels/settings.xml.rels');
      assert.deepEqual([...d.subarray(0, 2)], bom, `${enc}: same BOM`);
      const body = enc === 'utf16le' ? d.subarray(2) : Buffer.from(d.subarray(2)).swap16();
      assert.equal(body.toString('utf16le'), text.replace(/Target="[^"]*"/, 'Target="Normal.dotm"'), enc);
      assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined, enc);
    }
  });

  test('keepEmbeddedMeta copies the embedded documents as they are', () => {
    const input = cv();
    const out = writeOfficeMetadata(input, {}, { keepEmbeddedMeta: true });
    assert.deepEqual(raw(out, SHEET), raw(input, SHEET));
  });

  test('the notes in the app', async () => {
    const doc = await openFile('cv.docx', cv());
    const notes = Object.fromEntries(doc.hidden.map((n) => [n.type, n]));
    assert.match(notes['embedded-documents'].text, /^A document embedded in this one \(such as the spreadsheet behind a chart\) keeps its own metadata, which can include an author, a company and dates\. It names Jane Inner, Jane Inner Editor, Jane Deep\. metaset leaves this out of the new copy\.$/);
    assert.equal(notes['embedded-documents'].dropped, true);
    assert.match(notes['embedded-files'].text, /1 of them is an OLE object/);
    assert.match(notes['local-file-links'].text, /^4 links in this document point to files on the computer it was made on/);
    assert.match(notes['local-file-links'].text, /“Remove everything” shortens them to the file name\.$/);
    for (const n of doc.hidden) assert.doesNotMatch(n.text, /safe/i);
    const after = await openFile('cv.docx', writeOfficeMetadata(cv(), {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['metadata of embedded documents', 'links to files on this computer']);
  });
});
