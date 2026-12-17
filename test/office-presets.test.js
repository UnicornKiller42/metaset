// Office presets written the way the apps write them: Word's app.xml
// strings and its dates with the seconds set to 00, Excel's and
// PowerPoint's strings, LibreOffice's build string and the core fields it
// leaves out; the form shows the converted dates, the Save button writes
// both dates in that style, and the "Matches a real ... file" line.
// Facts are checked against the research notes (presets.json) when present.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync, mkdtempSync, writeFileSync, rmSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { PRESETS, resolvePreset, presetsFor, presetLabel } from '../src/presets.js';
import { readOfficeMetadata, writeOfficeMetadata, styleW3cdtf, packageTexts } from '../src/office.js';
import { readZip, writeZip, growthHint } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';
import { checkGone } from '../src/verify.js';
import * as m from '../src/ui-model.js';
import { makeSampleDocx, SAMPLE_DOCX } from '../scripts/make-sample.mjs';

const path = process.env.METASET_RESEARCH
  ? `${process.env.METASET_RESEARCH}/presets.json`
  : fileURLToPath(new URL('../../../metaset-research/presets.json', import.meta.url));
const research = existsSync(path) ? JSON.parse(readFileSync(path, 'utf8')) : null;
const skip = research ? false : `research notes not found at ${path}`;

const at = (minutes) => () => minutes;
const KINDS = ['docx', 'xlsx', 'pptx'];
const word = () => resolvePreset('word-m365-win', {}, 'docx');
const part = (bytes, name) => packageTexts(bytes).find((p) => p.name === name).text;
const HAVE_UNZIP = existsSync('/usr/bin/unzip');
function withTempFile(bytes, ext, fn) {
  const dir = mkdtempSync(join(tmpdir(), 'metaset-'));
  try {
    const p = join(dir, `out.${ext}`);
    writeFileSync(p, bytes);
    return fn(p);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

describe('which presets Office files get', () => {
  test('only Word (with Excel and PowerPoint) and LibreOffice; the PDF-only apps are not offered', () => {
    for (const kind of KINDS) assert.deepEqual(presetsFor(kind).map((p) => p.id), ['word-m365-win', 'libreoffice-writer'], kind);
    for (const id of ['pages-mac', 'mac-print', 'google-docs', 'chrome-pdf', 'latex']) {
      assert.deepEqual(PRESETS.find((p) => p.id === id).kinds, ['pdf'], id);
    }
  });

  test('each is named for the app that really saves that kind of file', () => {
    const [ms, lo] = presetsFor('docx');
    assert.equal(presetLabel(ms, 'pdf'), 'Microsoft Word for Microsoft 365 (Windows)');
    assert.equal(presetLabel(ms, 'docx'), 'Microsoft Word for Microsoft 365 (Windows or Mac)');
    assert.equal(presetLabel(ms, 'xlsx'), 'Microsoft Excel for Microsoft 365 (Windows)');
    assert.equal(presetLabel(ms, 'pptx'), 'Microsoft PowerPoint for Microsoft 365 (Windows)');
    assert.deepEqual(KINDS.map((k) => presetLabel(lo, k)), ['LibreOffice Writer', 'LibreOffice Calc', 'LibreOffice Impress']);
    assert.deepEqual(KINDS.map((k) => resolvePreset('word-m365-win', {}, k).appName), ['Word', 'Excel', 'PowerPoint']);
    assert.equal(resolvePreset('libreoffice-writer', {}, 'xlsx').label, 'LibreOffice Calc');
  });
});

describe('what each Office preset writes', () => {
  test('Word: app strings, Normal.dotm, dates with the seconds at 00', () => {
    const r = word();
    assert.deepEqual(r.office, { Application: 'Microsoft Office Word', AppVersion: '16.0000', Template: 'Normal.dotm' });
    assert.deepEqual(r.fields, r.office);
    assert.deepEqual(r.write, { officeDates: 'minute', datesResearched: true, zip: { versionMadeBy: 45, flags: 6, dosEpoch: true } });
    assert.deepEqual(r.absent, []);
    assert.equal(r.sameDates, false);
  });

  test('Excel: app strings, no template, no revision number, seconds kept', () => {
    const r = resolvePreset('word-m365-win', {}, 'xlsx');
    assert.deepEqual(r.office, { Application: 'Microsoft Excel', AppVersion: '16.0300' });
    assert.deepEqual({ ...r.write, zip: undefined, appOrder: undefined }, { officeDates: 'second', datesResearched: true, zip: undefined, appOrder: undefined }); // zip, appOrder: below
    assert.deepEqual(r.absent, ['revision']);
  });

  test('PowerPoint: app strings only; its dates are not claimed', () => {
    const r = resolvePreset('word-m365-win', {}, 'pptx');
    assert.deepEqual(r.office, { Application: 'Microsoft Office PowerPoint', AppVersion: '16.0000' });
    assert.equal(r.write.datesResearched, false);
    assert.deepEqual(r.absent, []);
  });

  test('LibreOffice: its build string, AppVersion 15.0000, no category, in every kind', () => {
    for (const kind of KINDS) {
      const r = resolvePreset('libreoffice-writer', { version: '7.3' }, kind);
      assert.equal(r.office.Application, SAMPLE_DOCX.application, kind);
      assert.equal(r.office.AppVersion, '15.0000');
      assert.ok(!('Template' in r.office));
      assert.deepEqual(r.absent, ['category']);
      assert.equal(r.write.officeDates, 'second');
    }
  });
});

describe('Office presets match the research (presets.json)', { skip }, () => {
  const o = research?.ooxml ?? {};

  test('every fact comes from a high or medium confidence entry', () => {
    assert.match(o.word_win_and_mac_2016_plus.confidence, /^high/);
    assert.match(o.excel_windows.confidence, /^high for 16\.0300/);
    assert.match(o.powerpoint.confidence, /^(high|medium)/);
    assert.match(o.libreoffice.confidence, /^high/);
    assert.match(o.google_docs.confidence, /^low/, 'Google Docs stays out of the Office list');
  });

  test('Word: Application, AppVersion, Template and the seconds quirk', () => {
    const w = o.word_win_and_mac_2016_plus;
    const r = word();
    assert.equal(r.office.Application, w.Application);
    assert.equal(r.office.AppVersion, w.AppVersion);
    assert.equal(r.office.Template, w.Template);
    assert.match(w.date_quirk, /seconds truncated to :00/);
    assert.ok(w.core.includes('dcterms:created') && w.core.includes('dcterms:modified'));
  });

  test('Excel: no cp:revision, as the research lists', () => {
    assert.ok(o.excel_windows.core.some((c) => /no cp:revision/.test(c)));
    assert.ok(!o.excel_windows.core.includes('cp:revision'));
  });

  test('PowerPoint: the Windows name and the version', () => {
    const r = resolvePreset('word-m365-win', {}, 'pptx').office;
    assert.equal(r.Application, o.powerpoint.windows);
    assert.equal(r.AppVersion, o.powerpoint.AppVersion);
  });

  test('LibreOffice: Application has the documented form; category is not among the core fields it writes', () => {
    const lo = o.libreoffice;
    const r = resolvePreset('libreoffice-writer', {}, 'docx');
    assert.equal(r.office.Application, lo.example);
    const form = new RegExp(`^${lo.Application.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\\\{[a-z_]+\\\}/gi, '.+?')}$`);
    assert.match(r.office.Application, form);
    assert.match(r.office.Application, /LibreOffice_project\/[0-9a-f]{40}$/);
    assert.ok(lo.AppVersion.startsWith(r.office.AppVersion));
    for (const key of r.absent) assert.ok(!lo.core.some((c) => c.endsWith(`:${key}`)), key);
  });
});

describe('the Office writer with a date style', () => {
  const bytes = () => new Uint8Array(makeSampleDocx());

  test('styleW3cdtf sets the seconds to 00 only for minute', () => {
    assert.equal(styleW3cdtf('2026-11-03T09:15:12Z', 'minute'), '2026-11-03T09:15:00Z');
    assert.equal(styleW3cdtf('2026-11-03T09:15:12Z', 'second'), '2026-11-03T09:15:12Z');
    assert.equal(styleW3cdtf('2026-11-03T09:15:12Z'), '2026-11-03T09:15:12Z');
  });

  test("minute: both dates lose their seconds even when they aren't changed", () => {
    const out = writeOfficeMetadata(bytes(), { app: { Application: 'Microsoft Office Word' } }, { dates: 'minute' });
    const core = readOfficeMetadata(out).core;
    assert.equal(core.created, '2026-11-03T09:15:00Z');
    assert.equal(core.modified, '2026-11-10T17:42:00Z');
    assert.match(part(out, 'docProps/core.xml'), /<dcterms:created xsi:type="dcterms:W3CDTF">2026-11-03T09:15:00Z<\/dcterms:created>/);
    // and a changed date, given with seconds and in another zone
    const out2 = writeOfficeMetadata(bytes(), { core: { modified: '2026-11-11T10:20:59+01:00' } }, { dates: 'minute' });
    assert.equal(readOfficeMetadata(out2).core.modified, '2026-11-11T09:20:00Z');
  });

  test('without minute the seconds stay, and lastPrinted is never changed', () => {
    const out = writeOfficeMetadata(bytes(), { core: { lastPrinted: '2026-11-09T08:07:06Z' } });
    assert.equal(readOfficeMetadata(out).core.created, '2026-11-03T09:15:12Z');
    const out2 = writeOfficeMetadata(out, {}, { dates: 'minute' });
    assert.equal(readOfficeMetadata(out2).core.lastPrinted, '2026-11-09T08:07:06Z');
    assert.equal(readOfficeMetadata(out2).core.created, '2026-11-03T09:15:00Z');
  });

  test('removeAll ignores the date style', () => {
    const out = writeOfficeMetadata(bytes(), {}, { removeAll: true, dates: 'minute' });
    assert.equal(readOfficeMetadata(out).core.created, null);
  });

  test('an app.xml field that is replaced keeps its place', () => {
    const out = writeOfficeMetadata(bytes(), { app: { Application: 'Microsoft Office Word', AppVersion: '16.0000', Template: 'Normal.dotm' } });
    const names = [...part(out, 'docProps/app.xml').matchAll(/<(\w+)>/g)].map((x) => x[1]);
    assert.deepEqual(names, ['TotalTime', 'Application', 'AppVersion', 'Pages', 'Company', 'Template']);
  });
});

describe('the form with an Office preset', () => {
  const fields = m.fieldList('docx');
  const values = { created: '2026-11-03T09:15:12Z', modified: '2026-11-10T17:42:33Z', lastPrinted: '2026-11-09T08:07:06Z', Application: 'Old App' };
  const initial = m.formFromValues(fields, values, at(60));
  const now = new Date('2026-12-16T12:00:00Z');
  const ids = (list) => list.map((w) => w.id);

  test('Word: the strings are filled in and both dates shown in UTC with the seconds at 00', () => {
    assert.deepEqual(initial.created, { local: '2026-11-03T10:15:12', offset: '+01:00' });
    const f = m.formWithPreset(fields, initial, word(), at(60));
    assert.deepEqual(f.created, { local: '2026-11-03T09:15:00', offset: 'Z' });
    assert.deepEqual(f.modified, { local: '2026-11-10T17:42:00', offset: 'Z' });
    assert.deepEqual(f.lastPrinted, { local: '2026-11-09T08:07:06', offset: 'Z' }, 'shown in UTC, seconds kept');
    assert.equal(f.Application, 'Microsoft Office Word');
    assert.equal(f.AppVersion, '16.0000');
    assert.equal(f.Template, 'Normal.dotm');
    assert.ok(!('Creator' in f) && !('Producer' in f), 'no PDF fields in an Office form');
  });

  test('Excel and LibreOffice: UTC with the seconds kept', () => {
    for (const r of [resolvePreset('word-m365-win', {}, 'xlsx'), resolvePreset('libreoffice-writer', {}, 'docx')]) {
      const f = m.formWithPreset(fields, initial, r, at(60));
      assert.deepEqual(f.created, { local: '2026-11-03T09:15:12', offset: 'Z' }, r.id);
      assert.ok(!('Template' in f) || f.Template === initial.Template);
    }
  });

  test('switching from Word to another app leaves no Word values behind', () => {
    const w = m.formWithPreset(fields, initial, word(), at(60));
    for (const r of [resolvePreset('libreoffice-writer', {}, 'docx'), resolvePreset('word-m365-win', {}, 'xlsx')]) {
      const f = m.formWithPreset(fields, w, r, at(60), { previous: word(), initial });
      assert.equal(f.Template, '', `${r.id}: Word's Normal.dotm is not kept`);
      assert.deepEqual(f.created, { local: '2026-11-03T09:15:12', offset: 'Z' }, `${r.id}: the seconds come back`);
      assert.ok(!('Template' in m.changesForSave(fields, initial, f, { preset: r }).info));
    }
    // A value typed in after picking Word stays.
    const typed = { ...w, Template: 'Letter.dotx' };
    assert.equal(m.formWithPreset(fields, typed, resolvePreset('libreoffice-writer', {}, 'docx'), at(60), { previous: word(), initial }).Template, 'Letter.dotx');
    // "Keep as it is" after Word: the form is the file's again.
    assert.deepEqual(m.changedKeys(fields, initial, m.formWithoutPreset(fields, w, word(), initial)), new Set());
  });

  test('Save: both dates are written, in the style, even untouched', () => {
    const r = word();
    const c = m.changesForSave(fields, initial, m.formWithPreset(fields, initial, r, at(60)), { preset: r });
    assert.equal(c.info.created, '2026-11-03T09:15:00Z');
    assert.equal(c.info.modified, '2026-11-10T17:42:00Z');
    assert.deepEqual(c.write, { officeDates: 'minute', datesResearched: true, zip: { versionMadeBy: 45, flags: 6, dosEpoch: true } });
    // untouched, and no preset: nothing about dates
    assert.deepEqual(m.changesForSave(fields, initial, initial).info, {});
  });

  test('Save: seconds typed in after picking Word are set to 00', () => {
    const r = word();
    const f = { ...m.formWithPreset(fields, initial, r, at(60)), modified: { local: '2026-11-12T08:30:45', offset: '+01:00' } };
    assert.equal(m.changesForSave(fields, initial, f, { preset: r }).info.modified, '2026-11-12T08:30:00+01:00');
    // Excel keeps them
    const x = resolvePreset('word-m365-win', {}, 'xlsx');
    assert.equal(m.changesForSave(fields, initial, f, { preset: x }).info.modified, '2026-11-12T08:30:45+01:00');
  });

  test('a note when a Word date has seconds, with a fix', () => {
    const r = word();
    const f = m.formWithPreset(fields, initial, r, at(60));
    assert.deepEqual(m.checkForm(fields, f, { now, preset: r, kind: 'docx' }), []);
    const g = { ...f, modified: { local: '2026-11-10T17:42:33', offset: 'Z' } };
    const w = m.checkForm(fields, g, { now, preset: r, kind: 'docx' });
    assert.deepEqual(ids(w), ['seconds-modified']);
    assert.equal(w[0].text, 'Word writes times with the seconds set to 00, so “Last changed” will be saved as 17:42:00.');
    assert.deepEqual(w[0].action, { label: 'Set the seconds to 00', type: 'set', key: 'modified', value: { local: '2026-11-10T17:42:00', offset: 'Z' } });
    // no such note for Excel, and no zone or same-time notes for Office files
    assert.deepEqual(m.checkForm(fields, g, { now, preset: resolvePreset('word-m365-win', {}, 'xlsx'), kind: 'xlsx' }), []);
  });

  test('fields the app leaves out: revision for Excel, category for LibreOffice', () => {
    const f = { ...initial, revision: '3', category: 'Letters' };
    const x = m.checkForm(fields, f, { now, preset: resolvePreset('word-m365-win', {}, 'xlsx'), kind: 'xlsx' });
    assert.deepEqual(ids(x), ['absent-revision']);
    assert.match(x[0].text, /^Microsoft Excel for Microsoft 365 \(Windows\) normally leaves “Revision number” empty/);
    assert.deepEqual(x[0].action, { label: 'Remove it', type: 'clear', key: 'revision' });
    assert.deepEqual(ids(m.checkForm(fields, f, { now, preset: resolvePreset('libreoffice-writer', {}, 'docx'), kind: 'docx' })), ['absent-category']);
    assert.deepEqual(m.checkForm(fields, m.formWithPreset(fields, f, word(), at(60)), { now, preset: word(), kind: 'docx' }), []);
  });
});

describe('"Matches a real ... file" for Office presets', () => {
  const now = new Date('2026-12-16T12:34:56Z');
  const line = (id, kind) => m.presetMatchLine(resolvePreset(id, {}, kind), at(60), now);

  test('Word', () => {
    assert.equal(line('word-m365-win', 'docx'),
      'Matches a real Word file: Application “Microsoft Office Word”, AppVersion 16.0000, template Normal.dotm and both times in UTC with the seconds set to 00, as in 2026-12-16T12:34:00Z. The rewritten parts get the zip headers Office writes, worked out from Excel and PowerPoint files because no Word file was at hand.');
  });

  test('Excel', () => {
    assert.equal(line('word-m365-win', 'xlsx'),
      'Matches a real Excel file: Application “Microsoft Excel”, AppVersion 16.0300, no revision number and both times in UTC to the second, as in 2026-12-16T12:34:56Z. The rewritten parts get the zip headers Office writes.');
  });

  test('PowerPoint and LibreOffice say nothing about dates', () => {
    assert.equal(line('word-m365-win', 'pptx'), 'Matches a real PowerPoint file: Application “Microsoft Office PowerPoint” and AppVersion 16.0000. The rewritten parts get the zip headers Office writes.');
    assert.equal(line('libreoffice-writer', 'docx'), `Matches a real LibreOffice file: Application “${SAMPLE_DOCX.application}”, AppVersion 15.0000 and no category.`);
  });

  test('PDF lines are unchanged', () => {
    assert.match(m.presetMatchLine(resolvePreset('word-m365-win'), at(60)), /^Matches a real Microsoft Word for Microsoft 365 file: PDF version 1\.7/);
  });

  test('the user-facing text never says "safe"', () => {
    const fields = m.fieldList('docx');
    for (const kind of KINDS) {
      for (const p of presetsFor(kind)) {
        const r = resolvePreset(p.id, {}, kind);
        for (const t of [presetLabel(p, kind), m.presetMatchLine(r, at(60), now), ...r.notes]) assert.doesNotMatch(t, /safe/i);
        const f = { ...m.formFromValues(fields, { created: '2026-11-03T09:15:12Z', modified: '2026-11-10T17:42:33Z', revision: '1', category: 'x' }, at(0)) };
        for (const w of m.checkForm(fields, f, { now, preset: r, kind })) assert.doesNotMatch(`${w.text} ${w.action?.label ?? ''}`, /safe/i);
      }
    }
  });
});

describe('end to end: the Word sample saved with the Word preset', () => {
  test('the app strings and minute dates are written and the LibreOffice values are gone', async () => {
    const bytes = new Uint8Array(makeSampleDocx());
    const doc = await openFile('jane-doe-cover-letter.docx', bytes);
    const fields = m.fieldList(doc.kind, doc.values);
    const initial = m.formFromValues(fields, doc.values, at(60));
    const r = word();
    const form = m.formWithPreset(fields, initial, r, at(60));
    const changes = m.changesForSave(fields, initial, form, { preset: r });
    const out = doc.write(changes);
    const after = doc.reread(out);
    assert.equal(after.values.Application, 'Microsoft Office Word');
    assert.equal(after.values.AppVersion, '16.0000');
    assert.equal(after.values.Template, 'Normal.dotm');
    assert.equal(after.values.created, '2026-11-03T09:15:00Z');
    assert.equal(after.values.modified, '2026-11-10T17:42:00Z');
    assert.equal(after.values.creator, 'Jane Doe');
    const app = part(out, 'docProps/app.xml');
    assert.match(app, /<Application>Microsoft Office Word<\/Application><AppVersion>16\.0000<\/AppVersion>/);
    const items = m.oldValuesToCheck(fields, doc.raw, after.values, doc.extra, doc.older);
    assert.deepEqual(items.map((i) => i.label).sort(), ['App version', 'Created', 'Last changed', 'Made with']);
    for (const g of checkGone(out, items.flatMap((i) => i.terms))) assert.deepEqual(g.found, [], g.value);
    // the matching line says what the file now holds
    assert.match(m.presetMatchLine(r, at(60)), /seconds set to 00/);
  });
});

// The zip container and app.xml layout of the Microsoft presets, checked
// against Office files that ship inside the Mac apps (Dec 2026, Excel
// 16.115.2 / PowerPoint 16.115.3): Solver.xlam, ATPVBAEN.XLAM, FUNCRES.XLAM
// and PROCDB.XLAM in Excel.app, FontTemplate.xlsx (Excel 2011 for Mac) in
// Pages/Numbers/Keynote.app, and the .thmx themes in PowerPoint.app.
// Every part Office writes there has version made by 45 (MS-DOS), version
// needed 20, general-purpose flags 6 (deflate, superfast), method 8, the
// time 1980-01-01 00:00, no data descriptor and no central extra field.
// Excel also puts a 0xA220 growth-hint extra field in the local header of
// [Content_Types].xml and _rels/.rels (512 bytes of padding) and of
// docProps/core.xml and docProps/app.xml (256), and lays out app.xml as
// Application, DocSecurity, ScaleCrop, HeadingPairs, TitlesOfParts,
// Company, LinksUpToDate, SharedDoc, HyperlinksChanged, AppVersion.
describe('the zip container and app.xml layout of the Microsoft presets', () => {
  const u16 = (b, o) => b[o] | (b[o + 1] << 8);
  const hex = (b) => Buffer.from(b).toString('hex');
  // Every entry: its central record (readZip) and its local header fields.
  const entries = (bytes) => readZip(bytes).entries.map((e) => {
    const lo = e.localOffset;
    const nameLen = u16(bytes, lo + 26);
    const extraLen = u16(bytes, lo + 28);
    return {
      ...e,
      local: {
        version: u16(bytes, lo + 4), flags: u16(bytes, lo + 6), method: u16(bytes, lo + 8),
        time: u16(bytes, lo + 10), date: u16(bytes, lo + 12),
        extra: bytes.slice(lo + 30 + nameLen, lo + 30 + nameLen + extraLen),
      },
    };
  });
  const entry = (bytes, name) => entries(bytes).find((e) => e.name === name);
  const raw = (bytes, e) => hex(bytes.subarray(e.localOffset, e.rawEnd));
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  const SOURCE_TIME = { time: 0x6000, date: 0x5a21 }; // 2025-01-01 12:00
  // An .xlsx whose app.xml has the vectors but no Application, Company or AppVersion.
  const xlsx = () => writeZip([
    { name: '[Content_Types].xml', ...SOURCE_TIME, data: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` },
    { name: '_rels/.rels', ...SOURCE_TIME, data: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', ...SOURCE_TIME, data: `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>` },
    { name: 'docProps/core.xml', ...SOURCE_TIME, data: `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>A</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created></cp:coreProperties>` },
    { name: 'docProps/app.xml', ...SOURCE_TIME, data: `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Sheet1</vt:lpstr></vt:vector></TitlesOfParts><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged></Properties>` },
  ]);
  const excel = () => resolvePreset('word-m365-win', {}, 'xlsx');
  const options = (r) => ({ dates: r.write.officeDates, zip: r.write.zip, appOrder: r.write.appOrder });
  // The header fields of a part Office wrote, from the files above.
  const assertOfficeHeaders = (e) => {
    assert.equal(e.versionMadeBy, 45, e.name);
    assert.equal(e.versionNeeded, 20, e.name);
    assert.equal(e.flags, 6, e.name);
    assert.equal(e.method, 8, e.name);
    assert.deepEqual([e.time, e.date], [0, 0x21], e.name);
    assert.equal(e.extra.length, 0, `${e.name}: no central extra field`);
    assert.deepEqual([e.local.version, e.local.flags, e.local.method, e.local.time, e.local.date], [20, 6, 8, 0, 0x21], e.name);
  };

  test('the presets carry the container style: Excel with growth hints and its app.xml order, Word and PowerPoint without', () => {
    assert.deepEqual(excel().write.zip, {
      versionMadeBy: 45, flags: 6, dosEpoch: true,
      growthHint: { '[Content_Types].xml': 512, '_rels/.rels': 512, 'docProps/core.xml': 256, 'docProps/app.xml': 256 },
    });
    assert.deepEqual(excel().write.appOrder, ['Application', 'DocSecurity', 'ScaleCrop', 'HeadingPairs', 'TitlesOfParts', 'Company', 'LinksUpToDate', 'SharedDoc', 'HyperlinksChanged', 'AppVersion']);
    for (const kind of ['docx', 'pptx']) {
      const r = resolvePreset('word-m365-win', {}, kind);
      assert.deepEqual(r.write.zip, { versionMadeBy: 45, flags: 6, dosEpoch: true }, kind);
      assert.equal(r.write.appOrder, undefined, kind);
    }
    for (const kind of KINDS) assert.equal(resolvePreset('libreoffice-writer', {}, kind).write.zip, undefined, kind);
  });

  test('growthHint builds the 0xA220 field byte for byte as Excel writes it', () => {
    assert.equal(growthHint(256).length, 264);
    assert.equal(hex(growthHint(256).subarray(0, 8)), '20a2040128a00001');
    assert.equal(growthHint(512).length, 520);
    assert.equal(hex(growthHint(512).subarray(0, 8)), '20a2040228a00002');
    assert.ok(growthHint(512).subarray(8).every((x) => x === 0));
  });

  test('Excel preset: the rewritten parts get Office headers and growth hints; the others are copied byte for byte', () => {
    const src = xlsx();
    const r = excel();
    const out = writeOfficeMetadata(src, { app: { ...r.office, Company: 'Acme' }, core: { title: 'Budget' } }, options(r));
    for (const name of ['docProps/core.xml', 'docProps/app.xml']) {
      const e = entry(out, name);
      assertOfficeHeaders(e);
      assert.equal(e.local.extra.length, 264, name);
      assert.equal(hex(e.local.extra), hex(growthHint(256)), name);
    }
    for (const name of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml']) {
      assert.equal(raw(out, entry(out, name)), raw(src, entry(src, name)), `${name} copied`);
    }
    assert.deepEqual(entries(out).map((e) => e.name), entries(src).map((e) => e.name));
    if (HAVE_UNZIP) assert.doesNotThrow(() => withTempFile(out, 'xlsx', (p) => execFileSync('unzip', ['-tqq', p])));
  });

  test('Excel preset: app.xml in Excel\'s order, Application first, Company before LinksUpToDate, AppVersion last', () => {
    const r = excel();
    const out = writeOfficeMetadata(xlsx(), { app: { ...r.office, Company: 'Acme' } }, options(r));
    const app = part(out, 'docProps/app.xml');
    const names = [...app.matchAll(/<([A-Za-z]+)[ >]/g)].map((x) => x[1]).filter((n) => n !== 'Properties');
    assert.deepEqual(names, ['Application', 'DocSecurity', 'ScaleCrop', 'HeadingPairs', 'TitlesOfParts', 'Company', 'LinksUpToDate', 'SharedDoc', 'HyperlinksChanged', 'AppVersion']);
    assert.ok(app.startsWith(`${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity>`));
    assert.ok(app.endsWith('<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>'));
  });

  test('Excel preset: core.xml as Excel writes it (declaration, namespaces, order, seconds kept)', () => {
    const r = excel();
    const out = writeOfficeMetadata(xlsx(), { core: { title: 'Budget', lastModifiedBy: 'B', modified: '2026-02-03T04:05:06Z' } }, options(r));
    assert.equal(part(out, 'docProps/core.xml'), `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Budget</dc:title><dc:creator>A</dc:creator><cp:lastModifiedBy>B</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-02-03T04:05:06Z</dcterms:modified></cp:coreProperties>`);
  });

  test('Excel preset: a rewritten [Content_Types].xml and _rels/.rels get 512 bytes of padding; a new custom.xml none', () => {
    const r = excel();
    const out = writeOfficeMetadata(xlsx(), { custom: { Project: 'X' } }, options(r));
    for (const name of ['[Content_Types].xml', '_rels/.rels']) {
      const e = entry(out, name);
      assertOfficeHeaders(e);
      assert.equal(hex(e.local.extra), hex(growthHint(512)), name);
    }
    const c = entry(out, 'docProps/custom.xml');
    assertOfficeHeaders(c);
    assert.equal(c.local.extra.length, 0);
  });

  test('Word preset on the sample: Office headers on the rewritten parts, no growth hint, through the app', async () => {
    const bytes = new Uint8Array(makeSampleDocx());
    const doc = await openFile('jane-doe-cover-letter.docx', bytes);
    const fields = m.fieldList(doc.kind, doc.values);
    const initial = m.formFromValues(fields, doc.values, at(60));
    const r = word();
    const out = doc.write(m.changesForSave(fields, initial, m.formWithPreset(fields, initial, r, at(60)), { preset: r }));
    // The sample's photo carries camera data, so it is rewritten too.
    for (const name of ['docProps/core.xml', 'docProps/app.xml', 'word/media/image1.jpeg']) {
      const e = entry(out, name);
      assertOfficeHeaders(e);
      assert.equal(e.local.extra.length, 0, name);
    }
    for (const e of entries(bytes).filter((x) => !/^(docProps\/(core|app)\.xml|word\/media\/image1\.jpeg)$/.test(x.name))) {
      assert.equal(raw(out, entry(out, e.name)), raw(bytes, e), `${e.name} copied`);
    }
  });

  test('without a preset nothing changes: zip 2.0 headers, the part\'s own time, new fields at the end', () => {
    const src = xlsx();
    const out = writeOfficeMetadata(src, { app: { Application: 'Microsoft Excel', Company: 'Acme' } });
    const e = entry(out, 'docProps/app.xml');
    assert.deepEqual([e.versionMadeBy, e.flags, e.time, e.date, e.local.extra.length], [20, 0, SOURCE_TIME.time, SOURCE_TIME.date, 0]);
    assert.ok(part(out, 'docProps/app.xml').endsWith('<HyperlinksChanged>false</HyperlinksChanged><Application>Microsoft Excel</Application><Company>Acme</Company></Properties>'));
  });
});
