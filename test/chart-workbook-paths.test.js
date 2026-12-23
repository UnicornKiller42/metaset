// A chart that reads its data from another workbook keeps that workbook's
// full path in its formulas: the series and title references (c:f), the
// c15:f of a c15:datalabelsRange, the c15:sqref of a c15:fullRef, and the
// c:name of the pivot table it is drawn from. They were neither in the
// note on local links nor shortened by "Remove everything", in xlsx, docx
// and pptx alike, and xl/charts was never read, so a broken chart there got
// no "unreadable part" note. The copy now keeps [Book.xlsx], the sheet, the
// range and the quotes, so the formula still reads; nothing else changes.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS = `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"`;
const MAIN = { xlsx: 'xl/workbook.xml', docx: 'word/document.xml', pptx: 'ppt/presentation.xml' };
const TYPE = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
};
const ROOT = {
  xlsx: '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
  docx: '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
  pptx: '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>',
};
const DIR = { xlsx: 'xl', docx: 'word', pptx: 'ppt' };
const KINDS = ['xlsx', 'docx', 'pptx'];
const chartName = (kind) => `${DIR[kind]}/charts/chart1.xml`;
const enc = (s) => (typeof s === 'string' ? new TextEncoder().encode(s) : s);
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: enc(data), method: 8, time: 0x6000, date: 0x5a21 })));
const pkg = (kind, chartXml, extra = []) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/${MAIN[kind]}" ContentType="${TYPE[kind]}"/><Override PartName="/${chartName(kind)}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${MAIN[kind]}"/></Relationships>`],
  [MAIN[kind], XML + ROOT[kind]],
  [chartName(kind), chartXml],
  ...extra,
]);
const chart = (body) => `${XML}<c:chartSpace ${NS}>${body}</c:chartSpace>`;
const series = (f) => `<c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>`;
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const note = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
const removeAll = (bytes) => writeOfficeMetadata(bytes, {}, { removeAll: true });

const P = 'C:\\Users\\jdoe\\Documents';
// [what the chart holds, the text in its place in the copy]
const WHERE = {
  series: (f) => series(f),
  title: (f) => `<c:chart><c:title><c:tx><c:strRef><c:f>${f}</c:f><c:strCache><c:ptCount val="1"/></c:strCache></c:strRef></c:tx></c:title></c:chart>`,
  labels: (f) => `<c:chart><c:plotArea><c:barChart><c:ser><c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:datalabelsRange><c15:f>${f}</c15:f></c15:datalabelsRange></c:ext></c:extLst></c:ser></c:barChart></c:plotArea></c:chart>`,
  fullRef: (f) => `<c:chart><c:plotArea><c:barChart><c:ser><c:cat><c:strRef><c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:fullRef><c15:sqref>${f}</c15:sqref></c15:fullRef></c:ext></c:extLst><c:f>Sheet1!$A$1</c:f></c:strRef></c:cat></c:ser></c:barChart></c:plotArea></c:chart>`,
};

test('a chart formula that names another workbook is in the note, as a file', () => {
  for (const kind of KINDS) {
    for (const [where, make] of Object.entries(WHERE)) {
      const w = note(pkg(kind, chart(make(`'${P}\\[Book.xlsx]Sheet1'!$A$1:$A$3`))));
      assert.ok(w, `${kind} ${where}`);
      assert.deepEqual(w.targets, [`${P}\\Book.xlsx`], `${kind} ${where}`);
      assert.deepEqual(w.parts, [chartName(kind)]);
      assert.deepEqual(w.shortTo, ['file']);
      assert.deepEqual(w.pointTo, ['file']);
      assert.equal(w.count, 1);
      assert.match(w.message, /^1 link points to a file on the computer this was made on \(C:\\Users\\jdoe\\Documents\\Book\.xlsx\); "Remove everything" shortens it to the file name\.$/);
    }
  }
});

test('"Remove everything" keeps [Book.xlsx], the sheet, the range and the quotes', () => {
  for (const kind of KINDS) {
    for (const [where, make] of Object.entries(WHERE)) {
      const before = chart(make(`'${P}\\[Book.xlsx]Sheet1'!$A$1:$A$3`));
      const out = removeAll(pkg(kind, before));
      assert.equal(part(out, chartName(kind)), chart(make("'[Book.xlsx]Sheet1'!$A$1:$A$3")), `${kind} ${where}`);
      assert.equal(note(out), undefined);
    }
  }
});

test('the pivot table a chart is drawn from', () => {
  const body = (name) => `<c:pivotSource><c:name>${name}</c:name><c:fmtId val="0"/></c:pivotSource><c:chart/>`;
  for (const kind of KINDS) {
    const bytes = pkg(kind, chart(body(`[${P}\\Book.xlsx]Sheet1!PivotTable1`)));
    assert.deepEqual(note(bytes).targets, [`${P}\\Book.xlsx`]);
    assert.deepEqual(note(bytes).shortTo, ['file']);
    assert.equal(part(removeAll(bytes), chartName(kind)), chart(body('[Book.xlsx]Sheet1!PivotTable1')));
  }
});

test('quoted names with \'\' and spaces, file: URLs, other path forms', () => {
  const cases = [
    [`'C:\\Users\\jdoe\\My Docs\\[Q''s Book.xlsx]Jane''s Sheet'!$A$1`, "C:\\Users\\jdoe\\My Docs\\Q's Book.xlsx", "'[Q''s Book.xlsx]Jane''s Sheet'!$A$1"],
    [`&apos;C:\\Users\\jdoe\\My Docs\\[Book 2.xlsx]Sales &amp; Costs&apos;!$B$2:$B$9`, 'C:\\Users\\jdoe\\My Docs\\Book 2.xlsx', "'[Book 2.xlsx]Sales &amp; Costs'!$B$2:$B$9"],
    ["'file:///C:/Users/jdoe/Documents/[Book.xlsx]Sheet1'!$A$1", 'C:/Users/jdoe/Documents/Book.xlsx', "'[Book.xlsx]Sheet1'!$A$1"],
    ["'/Users/janesvg/Documents/[Book.xlsx]Sheet1'!$A$1", '/Users/janesvg/Documents/Book.xlsx', "'[Book.xlsx]Sheet1'!$A$1"],
    ["'C:/Users/quinn.marlowe/[Book.xlsx]Sheet1'!$A$1", 'C:/Users/quinn.marlowe/Book.xlsx', "'[Book.xlsx]Sheet1'!$A$1"],
    ["'\\\\server\\share\\Reports\\[Book.xlsx]Sheet1'!$A$1", '\\\\server\\share\\Reports\\Book.xlsx', "'[Book.xlsx]Sheet1'!$A$1"],
    // Two areas of the same workbook: both shortened, counted once.
    [`('${P}\\[Book.xlsx]Sheet1'!$A$1,'${P}\\[Book.xlsx]Sheet1'!$A$3)`, `${P}\\Book.xlsx`, "('[Book.xlsx]Sheet1'!$A$1,'[Book.xlsx]Sheet1'!$A$3)"],
  ];
  for (const kind of KINDS) {
    for (const [f, shown, now] of cases) {
      const bytes = pkg(kind, chart(series(f)));
      const w = note(bytes);
      assert.deepEqual(w?.targets, [shown], f);
      assert.equal(w.count, 1, f);
      assert.equal(part(removeAll(bytes), chartName(kind)), chart(series(now)), f);
    }
  }
});

test('numbered links, workbooks with no folder and plain sheet refs stay', () => {
  const plain = [
    '[1]Sheet1!$A$1:$A$3',
    "'[1]My Sheet'!$A$1",
    "'[Book.xlsx]Sheet1'!$A$1",
    '[Book.xlsx]Sheet1!$A$1',
    'Sheet1!$A$1:$A$3',
    "'My Sheet'!$A$1",
    "'Jane''s [draft]'!$A$1",
    "'https://example.com/Users/x/[Book.xlsx]Sheet1'!$A$1",
  ];
  for (const kind of KINDS) {
    for (const f of plain) {
      const xml = chart(series(f));
      const bytes = pkg(kind, xml);
      assert.equal(note(bytes), undefined, f);
      assert.equal(part(removeAll(bytes), chartName(kind)), xml, f);
    }
  }
});

test('only those elements change, and only with "Remove everything"', () => {
  const path = `'${P}\\[Book.xlsx]Sheet1'!$A$1`;
  // A cached text value and a c:name outside c:pivotSource are no references.
  const xml = (f) => chart(`<c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>${path}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:tx><c:v>${path}</c:v></c:tx><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart><c:extLst><c:name>[${P}\\Other.xlsx]S!A1</c:name></c:extLst>`);
  for (const kind of KINDS) {
    const bytes = pkg(kind, xml(path));
    assert.deepEqual(note(bytes).targets, [`${P}\\Book.xlsx`]);
    assert.equal(part(removeAll(bytes), chartName(kind)), xml("'[Book.xlsx]Sheet1'!$A$1"));
    // An ordinary save leaves the chart as it is.
    assert.equal(part(writeOfficeMetadata(bytes, {}, {}), chartName(kind)), xml(path));
    assert.equal(part(writeOfficeMetadata(bytes, {}, { shortenLocalLinks: false, removeAll: true }), chartName(kind)), xml(path));
  }
});

test('a chart in an embedded document', () => {
  const inner = pkg('xlsx', chart(series(`'${P}\\[Book.xlsx]Sheet1'!$A$1`)));
  const name = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
  const outer = pkg('docx', chart(series('Sheet1!$A$1')), [[name, inner]]);
  const w = note(outer);
  assert.deepEqual(w.targets, [`${P}\\Book.xlsx`]);
  assert.deepEqual(w.parts, [`${name} > xl/charts/chart1.xml`]);
  const out = removeAll(outer);
  const cleaned = readZip(out).entries.find((e) => e.name === name).read();
  assert.equal(part(cleaned, 'xl/charts/chart1.xml'), chart(series("'[Book.xlsx]Sheet1'!$A$1")));
});

test('a chart part that cannot be read gets the unreadable-part note, in xl/charts too', () => {
  for (const kind of KINDS) {
    const bytes = new Uint8Array(pkg(kind, chart('<c:chart/>')));
    const e = readZip(bytes).entries.find((x) => x.name === chartName(kind));
    assert.ok(e.dataOffset > 0);
    bytes.fill(0xff, e.dataOffset, e.dataOffset + 4);
    const parts = readOfficeMetadata(bytes).warnings.filter((w) => w.type === 'unreadable-part').flatMap((w) => w.parts);
    assert.ok(parts.includes(chartName(kind)), kind);
  }
});

// A workbook that would shorten to "." (a home folder alone) keeps the
// last part of its path: Excel can't read '[.]Sheet1'!$A$1.
test('a workbook in brackets keeps a file name, never "."', () => {
  const cases = [
    ["'C:\\Users\\[jdoe]Sheet1'!$A$1", "'[jdoe]Sheet1'!$A$1", 'C:\\Users\\jdoe'],
    ['[C:\\Users\\jdoe]Sheet1!$A$1', '[jdoe]Sheet1!$A$1', 'C:\\Users\\jdoe'],
    ["'/home/[jdoe]Sheet1'!$A$1", "'[jdoe]Sheet1'!$A$1", '/home/jdoe'],
  ];
  for (const kind of KINDS) {
    for (const [f, now, target] of cases) {
      const bytes = pkg(kind, chart(series(f)));
      const w = note(bytes);
      assert.deepEqual(w.targets, [target], `${kind} ${f}`);
      assert.deepEqual(w.shortTo, ['file']);
      assert.deepEqual(w.pointTo, ['file']);
      assert.match(w.message, /shortens it to the file name\.$/);
      assert.equal(part(removeAll(bytes), chartName(kind)), chart(series(now)), `${kind} ${f}`);
    }
  }
});

// Each path was cut into the formula with a new copy of the whole string,
// so a c:f with 100,000 of them took close to a minute.
test('a formula with 100,000 workbook paths is shortened in one pass', () => {
  const unit = "'C:\\Users\\jdoe\\[Book.xlsx]Sheet1'!$A$1,";
  const bytes = pkg('xlsx', chart(series(unit.repeat(100000))));
  const start = performance.now();
  const out = removeAll(bytes);
  assert.ok(performance.now() - start < 10000, `${Math.round(performance.now() - start)} ms`);
  assert.equal(part(out, 'xl/charts/chart1.xml'), chart(series("'[Book.xlsx]Sheet1'!$A$1,".repeat(100000))));
});

// A name defined in another workbook has no brackets, as in
// 'C:\Users\jdoe\Documents\Book.xlsx'!MyName, and Excel also reads the
// path without quotes; both kept the user's folder in the copy.
test('a name defined in another workbook, with and without quotes', () => {
  const cases = [
    [`'${P}\\Book.xlsx'!MyName`, `${P}\\Book.xlsx`, "'Book.xlsx'!MyName"],
    [`${P}\\Book.xlsx!MyName`, `${P}\\Book.xlsx`, "'Book.xlsx'!MyName"],
    ["'C:\\Users\\jdoe\\My Docs\\Q''s Book.xlsx'!Sales_2024", "C:\\Users\\jdoe\\My Docs\\Q's Book.xlsx", "'Q''s Book.xlsx'!Sales_2024"],
    ['&apos;C:\\Users\\jdoe\\Sales &amp; Costs.xlsx&apos;!Total', 'C:\\Users\\jdoe\\Sales & Costs.xlsx', "'Sales &amp; Costs.xlsx'!Total"],
    ["'/Users/janesvg/Documents/Book.xlsx'!MyName", '/Users/janesvg/Documents/Book.xlsx', "'Book.xlsx'!MyName"],
    ['C:/Users/quinn.marlowe/Book.xlsx!MyName', 'C:/Users/quinn.marlowe/Book.xlsx', "'Book.xlsx'!MyName"],
    ['\\\\server\\share\\Reports\\Book.xlsx!MyName', '\\\\server\\share\\Reports\\Book.xlsx', "'Book.xlsx'!MyName"],
    ["'file:///C:/Users/jdoe/Documents/Book.xlsx'!MyName", 'C:/Users/jdoe/Documents/Book.xlsx', "'Book.xlsx'!MyName"],
    // A home folder alone keeps its last part, never ".".
    ["'C:\\Users\\jdoe'!MyName", 'C:\\Users\\jdoe', "'jdoe'!MyName"],
    // Next to a reference with brackets, both shortened, counted once each.
    [`('${P}\\Book.xlsx'!MyName,${P}\\Book.xlsx!Other,'${P}\\[Book.xlsx]Sheet1'!$A$1)`, `${P}\\Book.xlsx`, "('Book.xlsx'!MyName,'Book.xlsx'!Other,'[Book.xlsx]Sheet1'!$A$1)"],
  ];
  for (const kind of KINDS) {
    for (const [where, make] of Object.entries(WHERE)) {
      for (const [f, shown, now] of cases) {
        const bytes = pkg(kind, chart(make(f)));
        const w = note(bytes);
        assert.deepEqual(w?.targets, [shown], `${kind} ${where} ${f}`);
        assert.equal(w.count, 1, f);
        assert.deepEqual(w.shortTo, ['file']);
        assert.deepEqual(w.pointTo, ['file']);
        const out = removeAll(bytes);
        assert.equal(part(out, chartName(kind)), chart(make(now)), `${kind} ${where} ${f}`);
        assert.equal(note(out), undefined, f);
      }
    }
  }
});

test('sheet names, 3D references and names without a path stay', () => {
  const plain = [
    'MyName',
    'Sheet1!MyName',
    "'My Sheet'!MyName",
    "'Sheet1:Sheet3'!$A$1",
    'Sheet1:Sheet3!$A$1',
    "'Book.xlsx'!MyName",
    'Book.xlsx!MyName',
    'Sheet1!$C:$C',
    "'https://example.com/Users/x/Book.xlsx'!MyName",
    'https://example.com/Users/x/Book.xlsx!MyName',
    // A path that is no workbook of a name: no ! after it.
    "'C:\\Users\\jdoe\\Book.xlsx'",
  ];
  for (const kind of KINDS) {
    for (const f of plain) {
      const xml = chart(series(f));
      const bytes = pkg(kind, xml);
      assert.equal(note(bytes), undefined, f);
      assert.equal(part(removeAll(bytes), chartName(kind)), xml, f);
    }
  }
});

// c:name was found only right after <c:pivotSource>; another element
// before it hid the workbook.
test('the pivot table name after other elements of c:pivotSource', () => {
  const bodies = [
    (name) => `<c:pivotSource><c:fmtId val="0"/><c:name>${name}</c:name></c:pivotSource><c:chart/>`,
    (name) => `<c:pivotSource>\r\n  <c:extLst><c:ext uri="{X}"><c14:pivotOptions xmlns:c14="urn:c14"/></c:ext></c:extLst>\r\n  <c:name>${name}</c:name>\r\n</c:pivotSource><c:chart/>`,
  ];
  for (const kind of KINDS) {
    for (const body of bodies) {
      const bytes = pkg(kind, chart(body(`[${P}\\Book.xlsx]Sheet1!PivotTable1`)));
      assert.deepEqual(note(bytes)?.targets, [`${P}\\Book.xlsx`], kind);
      assert.equal(part(removeAll(bytes), chartName(kind)), chart(body('[Book.xlsx]Sheet1!PivotTable1')), kind);
    }
  }
});

test('a c:name past the end of c:pivotSource is no pivot source', () => {
  const other = `<c:extLst><c:name>[${P}\\Other.xlsx]S!A1</c:name></c:extLst>`;
  const bodies = [
    `<c:pivotSource><c:fmtId val="0"/></c:pivotSource><c:chart/>${other}`,
    `<c:pivotSource a="1"/><c:chart/>${other}`,
  ];
  for (const kind of KINDS) {
    for (const body of bodies) {
      const xml = chart(body);
      const bytes = pkg(kind, xml);
      assert.equal(note(bytes), undefined, body);
      assert.equal(part(removeAll(bytes), chartName(kind)), xml, body);
    }
  }
});

// A path without quotes counts only before a !, and a long run of path
// characters with no ! after it was searched again from each place inside
// it: 20,000 C:/ in one c:f took seconds.
test('a long run of path characters with no ! is passed over once', () => {
  for (const unit of ['C:/', '-C:\\', '/\\\\']) {
    const xml = chart(series(`!${unit.repeat(100000)}`));
    const bytes = pkg('xlsx', xml);
    const start = performance.now();
    assert.equal(note(bytes), undefined, unit);
    const out = removeAll(bytes);
    assert.ok(performance.now() - start < 10000, `${unit} ${Math.round(performance.now() - start)} ms`);
    assert.equal(part(out, 'xl/charts/chart1.xml'), xml, unit);
  }
});
