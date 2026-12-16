// Every preset string must be one the research found real apps writing
// (presets.json, high or medium confidence). The research notes live next
// to the repo in ~/.weekly-repo/metaset-research; set METASET_RESEARCH to
// point elsewhere. Without them the comparison tests are skipped.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { PRESETS, resolvePreset, defaultChoices, choicesFor, presetsFor } from '../src/presets.js';

const path = process.env.METASET_RESEARCH
  ? `${process.env.METASET_RESEARCH}/presets.json`
  : fileURLToPath(new URL('../../../metaset-research/presets.json', import.meta.url));
const research = existsSync(path) ? JSON.parse(readFileSync(path, 'utf8')) : null;
const skip = research ? false : `research notes not found at ${path}`;

// A template from presets.json as a regular expression: {placeholders} match anything.
const templateRe = (t) => new RegExp(`^${t.split(/\{[a-z_:]+\}/).map((s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('(.+?)')}$`);

// Every combination of a preset's options, for one file kind.
function* combos(preset, kind) {
  const opts = preset.options;
  const rec = function* (i, acc) {
    if (i === opts.length) return yield { ...acc };
    for (const c of choicesFor(opts[i], kind)) yield* rec(i + 1, { ...acc, [opts[i].id]: c.value });
  };
  yield* rec(0, {});
}

const all = (kind) => PRESETS.filter((p) => p.kinds.includes(kind)).flatMap((p) => [...combos(p, kind)].map((c) => [p, c, resolvePreset(p.id, c, kind)]));

describe('presets', () => {
  test('the seven presets, each with a default for every option', () => {
    assert.deepEqual(PRESETS.map((p) => p.id), ['word-m365-win', 'pages-mac', 'mac-print', 'libreoffice-writer', 'google-docs', 'chrome-pdf', 'latex']);
    for (const p of PRESETS) {
      const d = defaultChoices(p);
      for (const o of p.options) assert.equal(d[o.id], o.choices[0].value, `${p.id} ${o.id}`);
      assert.ok(resolvePreset(p.id).fields.Producer, `${p.id} has a Producer`);
    }
    assert.equal(resolvePreset('nope'), null);
  });

  test('current defaults', () => {
    assert.equal(resolvePreset('chrome-pdf').fields.Producer, 'Skia/PDF m159');
    assert.equal(resolvePreset('pages-mac').fields.Producer, 'macOS Version 26.6.2 (Build 25G83) Quartz PDFContext');
    assert.equal(resolvePreset('libreoffice-writer').fields.Producer, 'LibreOffice 26.8.3.1 (AARCH64)');
    assert.equal(resolvePreset('google-docs').fields.Producer, 'Skia/PDF m159 Google Docs Renderer');
  });

  test('a choice that does not exist falls back to the default', () => {
    assert.equal(resolvePreset('chrome-pdf', { chrome: '9999' }).fields.Producer, 'Skia/PDF m159');
  });

  test('Office files only get presets and versions with known Office strings', () => {
    assert.deepEqual(presetsFor('docx').map((p) => p.id), ['word-m365-win', 'libreoffice-writer']);
    const lo = PRESETS.find((p) => p.id === 'libreoffice-writer');
    assert.deepEqual(choicesFor(lo.options[0], 'docx').map((c) => c.value), ['26.8.3.1-mac']);
    assert.equal(choicesFor(lo.options[0], 'pdf').length, 5);
    assert.equal(resolvePreset('libreoffice-writer', { version: '7.3' }, 'docx').office.AppVersion, '15.0000');
    assert.equal(resolvePreset('word-m365-win', {}, 'pdf').office, null);
  });

  test('fields each app leaves empty, and how it writes dates', () => {
    assert.deepEqual(resolvePreset('libreoffice-writer').absent, ['ModDate']);
    assert.deepEqual(resolvePreset('google-docs').absent, ['Creator', 'Author', 'CreationDate', 'ModDate']);
    assert.equal(resolvePreset('google-docs').fields.Creator, null);
    assert.deepEqual(resolvePreset('mac-print', { app: '' }).absent, ['Creator']);
    assert.equal(resolvePreset('mac-print', { app: '' }).fields.Creator, null);
    assert.deepEqual(resolvePreset('mac-print', { app: 'TextEdit' }).absent, []);
    assert.equal(resolvePreset('chrome-pdf').dates, 'utc-offset');
    assert.equal(resolvePreset('pages-mac').dates, 'utc-z');
    assert.equal(resolvePreset('mac-print').dates, 'utc-z');
    for (const id of ['word-m365-win', 'libreoffice-writer', 'latex']) assert.equal(resolvePreset(id).dates, 'local', id);
  });
});

describe('presets match the research (presets.json)', { skip }, () => {
  const pdf = research?.pdf ?? {};
  const ooxml = research?.ooxml ?? {};

  test('every preset comes from a high or medium confidence entry', () => {
    for (const p of PRESETS) {
      const entry = pdf[p.research];
      assert.ok(entry, `${p.id}: ${p.research} missing from presets.json`);
      const conf = JSON.stringify(entry.confidence);
      assert.doesNotMatch(conf, /^"low/, `${p.id} is low confidence`);
      if (typeof entry.confidence === 'object') {
        const key = Object.keys(entry.confidence).find((k) => /strings|creator|producer/i.test(k));
        if (key) assert.match(entry.confidence[key], /^(high|medium)/, `${p.id} ${key}`);
      }
    }
  });

  test('Creator and Producer match the templates for every option', () => {
    for (const [p, c, r] of all('pdf')) {
      const info = pdf[p.research].info;
      const where = `${p.id} ${JSON.stringify(c)}`;
      if (r.fields.Creator == null) assert.ok(!('Creator' in info) || p.id === 'mac-print', `${where}: Creator left out`);
      else assert.match(r.fields.Creator, templateRe(info.Creator), `${where} Creator`);
      if (p.id === 'libreoffice-writer') continue; // checked below, the format depends on the version
      assert.match(r.fields.Producer, templateRe(info.Producer), `${where} Producer`);
    }
  });

  test('exact strings where the research has no placeholder', () => {
    assert.equal(resolvePreset('word-m365-win').fields.Creator, pdf.word_win_m365.info.Creator);
    assert.equal(resolvePreset('word-m365-win').fields.Producer, pdf.word_win_m365.info.Producer);
    assert.equal(resolvePreset('pages-mac').fields.Creator, pdf.apple_pages.info.Creator);
    assert.equal(resolvePreset('libreoffice-writer').fields.Creator, pdf.libreoffice_writer.info.Creator);
    assert.equal(resolvePreset('latex').fields.Creator, pdf.pdftex_latex.info.Creator);
  });

  test('Mac print: Producer as macOS 10.12+ writes it, Creator an app the research names', () => {
    const rule = pdf.quartz_print_to_pdf.version_dependent.producer_10_12_plus;
    for (const [p, c, r] of all('pdf').filter(([p]) => ['pages-mac', 'mac-print'].includes(p.id))) {
      assert.match(r.fields.Producer, templateRe(rule.replace('X.Y.Z', '{v}').replace('NNNNN', '{b}')), `${p.id} ${JSON.stringify(c)}`);
      if (p.id === 'mac-print' && r.fields.Creator) {
        assert.ok(pdf.quartz_print_to_pdf.creator_rules.includes(r.fields.Creator) || pdf.word_mac_print_quality.info.Creator === r.fields.Creator);
      }
    }
    assert.match(pdf.quartz_print_to_pdf.creator_rules, /Safari export writes no Creator/);
  });

  test('LibreOffice Producer has the form of its version', () => {
    const rules = pdf.libreoffice_writer.version_dependent;
    assert.match(rules['Producer <=7.3'], /LibreOffice 7\.3\b/);
    for (const [, c, r] of all('pdf').filter(([p]) => p.id === 'libreoffice-writer')) {
      const v = r.fields.Producer;
      const m = /^LibreOffice (\d+)\.(\d+)/.exec(v);
      const major = +m[1] + +m[2] / 100;
      if (major >= 24.08) assert.match(v, /^LibreOffice \d+\.\d+\.\d+\.\d+ \((X86_64|AARCH64)\)$/, c.version);
      else if (major >= 7.04) assert.match(v, /^LibreOffice \d+\.\d+\.\d+\.\d+$/, c.version);
      else assert.match(v, /^LibreOffice \d+\.\d+$/, c.version);
    }
    assert.equal(pdf.libreoffice_writer.no_moddate, true);
  });

  test('Chrome: the platform is one of the examples and both strings carry the same version', () => {
    const ex = pdf.chrome_save_as_pdf.ua_platform_examples;
    for (const [, c, r] of all('pdf').filter(([p]) => p.id === 'chrome-pdf')) {
      assert.ok(ex.includes(c.platform));
      assert.ok(r.fields.Creator.includes(`Chrome/${c.chrome}.0.0.0`));
      assert.equal(r.fields.Producer, `Skia/PDF m${c.chrome}`);
    }
  });

  test('Google Docs: renderer versions inside the observed range, fields the research says are absent', () => {
    for (const [, c] of all('pdf').filter(([p]) => p.id === 'google-docs')) assert.ok(+c.skia >= 81 && +c.skia <= 159);
    const absent = pdf.google_docs.absent.map((s) => s.split(' ')[0]);
    assert.deepEqual(resolvePreset('google-docs').absent, absent);
  });

  test('LaTeX: the banner follows the template', () => {
    const banner = resolvePreset('latex').expected['PTEX.Fullbanner'];
    assert.match(banner, templateRe(pdf.pdftex_latex.info['PTEX.Fullbanner']));
  });

  test('Office Application and AppVersion', () => {
    const w = resolvePreset('word-m365-win', {}, 'docx').office;
    assert.equal(w.Application, ooxml.word_win_and_mac_2016_plus.Application);
    assert.equal(w.AppVersion, ooxml.word_win_and_mac_2016_plus.AppVersion);
    const x = resolvePreset('word-m365-win', {}, 'xlsx').office;
    assert.equal(x.Application, ooxml.excel_windows.Application);
    assert.ok(ooxml.excel_windows.AppVersion.startsWith(x.AppVersion));
    const p = resolvePreset('word-m365-win', {}, 'pptx').office;
    assert.equal(p.Application, ooxml.powerpoint.windows);
    assert.equal(p.AppVersion, ooxml.powerpoint.AppVersion);
    for (const kind of ['docx', 'xlsx', 'pptx']) {
      const lo = resolvePreset('libreoffice-writer', {}, kind).office;
      assert.equal(lo.Application, ooxml.libreoffice.example);
      assert.ok(ooxml.libreoffice.AppVersion.startsWith(lo.AppVersion));
    }
  });
});
