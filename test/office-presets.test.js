// Office presets written the way the apps write them: Word's app.xml
// strings and its dates with the seconds set to 00, Excel's and
// PowerPoint's strings, LibreOffice's build string and the core fields it
// leaves out; the form shows the converted dates, the Save button writes
// both dates in that style, and the "Matches a real ... file" line.
// Facts are checked against the research notes (presets.json) when present.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { PRESETS, resolvePreset, presetsFor, presetLabel } from '../src/presets.js';
import { readOfficeMetadata, writeOfficeMetadata, styleW3cdtf, packageTexts } from '../src/office.js';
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
    assert.deepEqual(r.write, { officeDates: 'minute', datesResearched: true });
    assert.deepEqual(r.absent, []);
    assert.equal(r.sameDates, false);
  });

  test('Excel: app strings, no template, no revision number, seconds kept', () => {
    const r = resolvePreset('word-m365-win', {}, 'xlsx');
    assert.deepEqual(r.office, { Application: 'Microsoft Excel', AppVersion: '16.0300' });
    assert.deepEqual(r.write, { officeDates: 'second', datesResearched: true });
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
    assert.deepEqual(c.write, { officeDates: 'minute', datesResearched: true });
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
      'Matches a real Word file: Application “Microsoft Office Word”, AppVersion 16.0000, template Normal.dotm and both times in UTC with the seconds set to 00, as in 2026-12-16T12:34:00Z.');
  });

  test('Excel', () => {
    assert.equal(line('word-m365-win', 'xlsx'),
      'Matches a real Excel file: Application “Microsoft Excel”, AppVersion 16.0300, no revision number and both times in UTC to the second, as in 2026-12-16T12:34:56Z.');
  });

  test('PowerPoint and LibreOffice say nothing about dates', () => {
    assert.equal(line('word-m365-win', 'pptx'), 'Matches a real PowerPoint file: Application “Microsoft Office PowerPoint” and AppVersion 16.0000.');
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
