// The browser UI's logic without the DOM: which fields to show, turning
// stored dates into form values and back, the form into the changes the
// writers take, the plain warnings, and the old values to look for after
// saving. Everything here is pure, so node:test can cover it.

import { parseIsoDate, parsePdfDate, utcMs } from './text.js';

// ---------------------------------------------------------------- fields

export const GROUPS = [
  { id: 'who', title: 'Who' },
  { id: 'app', title: 'App' },
  { id: 'when', title: 'When' },
  { id: 'about', title: 'About' },
  { id: 'other', title: 'Other' },
];

// key: the technical name, shown small next to the plain label.
export const PDF_FIELDS = [
  { key: 'Author', group: 'who', label: 'Author' },
  { key: 'Creator', group: 'app', label: 'Made with', help: 'The app the document was written in.' },
  { key: 'Producer', group: 'app', label: 'PDF made by', help: 'The app that turned it into a PDF.' },
  { key: 'CreationDate', group: 'when', label: 'Created', type: 'date', role: 'created' },
  { key: 'ModDate', group: 'when', label: 'Last changed', type: 'date', role: 'modified' },
  { key: 'Title', group: 'about', label: 'Title' },
  { key: 'Subject', group: 'about', label: 'Subject' },
  { key: 'Keywords', group: 'about', label: 'Keywords' },
];

// Office (docx, xlsx, pptx): docProps/core.xml and docProps/app.xml.
export const OFFICE_FIELDS = [
  { key: 'creator', group: 'who', label: 'Author', tech: 'dc:creator' },
  { key: 'lastModifiedBy', group: 'who', label: 'Last saved by', tech: 'cp:lastModifiedBy' },
  { key: 'Company', group: 'who', label: 'Company', tech: 'Company' },
  { key: 'Manager', group: 'who', label: 'Manager', tech: 'Manager' },
  { key: 'Application', group: 'app', label: 'Made with', tech: 'Application', help: 'The app that saved the file.' },
  { key: 'AppVersion', group: 'app', label: 'App version', tech: 'AppVersion' },
  { key: 'Template', group: 'app', label: 'Template', tech: 'Template' },
  { key: 'created', group: 'when', label: 'Created', type: 'date', role: 'created', tech: 'dcterms:created' },
  { key: 'modified', group: 'when', label: 'Last changed', type: 'date', role: 'modified', tech: 'dcterms:modified' },
  { key: 'lastPrinted', group: 'when', label: 'Last printed', type: 'date', tech: 'cp:lastPrinted' },
  { key: 'title', group: 'about', label: 'Title', tech: 'dc:title' },
  { key: 'subject', group: 'about', label: 'Subject', tech: 'dc:subject' },
  { key: 'keywords', group: 'about', label: 'Keywords', tech: 'cp:keywords' },
  { key: 'description', group: 'about', label: 'Comments', tech: 'dc:description' },
  { key: 'category', group: 'about', label: 'Category', tech: 'cp:category' },
  { key: 'revision', group: 'other', label: 'Revision number', tech: 'cp:revision' },
  { key: 'TotalTime', group: 'other', label: 'Minutes spent editing', tech: 'TotalTime' },
];

// OpenDocument (odt, ods, odp, odg): meta.xml, under the Office keys where
// they mean the same.
export const ODF_FIELDS = [
  { key: 'creator', group: 'who', label: 'Author', tech: 'meta:initial-creator' },
  { key: 'lastModifiedBy', group: 'who', label: 'Last saved by', tech: 'dc:creator' },
  { key: 'printedBy', group: 'who', label: 'Last printed by', tech: 'meta:printed-by' },
  { key: 'Application', group: 'app', label: 'Made with', tech: 'meta:generator', help: 'The app that saved the file.' },
  { key: 'Template', group: 'app', label: 'Template', tech: 'meta:template' },
  { key: 'created', group: 'when', label: 'Created', type: 'date', role: 'created', tech: 'meta:creation-date' },
  { key: 'modified', group: 'when', label: 'Last changed', type: 'date', role: 'modified', tech: 'dc:date' },
  { key: 'lastPrinted', group: 'when', label: 'Last printed', type: 'date', tech: 'meta:print-date' },
  { key: 'title', group: 'about', label: 'Title', tech: 'dc:title' },
  { key: 'subject', group: 'about', label: 'Subject', tech: 'dc:subject' },
  { key: 'keywords', group: 'about', label: 'Keywords', tech: 'meta:keyword' },
  { key: 'description', group: 'about', label: 'Comments', tech: 'dc:description' },
  { key: 'revision', group: 'other', label: 'Revision number', tech: 'meta:editing-cycles' },
  { key: 'editingDuration', group: 'other', label: 'Time spent editing', tech: 'meta:editing-duration', help: 'As stored, such as PT1H30M, or a number of minutes.' },
];

// Bidi embedding, override and isolate controls (U+202A to U+202E, U+2066 to
// U+2069) in text read from a file reorder the text around them on screen,
// so a value or file name ending in "\u202Egpj.exe" shows as "exe.jpg" and can
// turn the rest of a sentence around. The page shows them as their code
// point; the edit fields and the saved file keep them as they are.
export const showControls = (s) => String(s).replace(/[\u202A-\u202E\u2066-\u2069]/g, (c) => `[U+${c.charCodeAt(0).toString(16).toUpperCase()}]`);

// Whether a form value holds something: text that isn't empty, or a date
// with a day and time (an empty date is still an object with its zone).
export const isFilled = (v) => (v && typeof v === 'object' ? !!v.local : !!v);

export const fieldsFor = (kind) => (kind === 'pdf' ? PDF_FIELDS : ['odt', 'ods', 'odp', 'odg'].includes(kind) ? ODF_FIELDS : OFFICE_FIELDS);

// The known fields plus one "other" text field for each extra key the
// file carries (custom keys), in file order.
export function fieldList(kind, values = {}, extraKeys = []) {
  const base = fieldsFor(kind);
  const known = new Set(base.map((f) => f.key));
  const out = [...base];
  for (const key of [...Object.keys(values), ...extraKeys]) {
    if (known.has(key)) continue;
    known.add(key);
    out.push({ key, group: 'other', label: key.startsWith('custom: ') ? key.slice(8) : key, custom: true });
  }
  return out.map((f) => ({ tech: f.key, ...f }));
}

// ---------------------------------------------------------------- dates

const pad = (n, w = 2) => String(n).padStart(w, '0');

// Minutes east of UTC on this device at a moment.
export const deviceOffsetAt = (ms) => -new Date(ms).getTimezoneOffset();

export function offsetString(minutes) {
  const sign = minutes < 0 ? '-' : '+';
  const a = Math.abs(minutes);
  return `${sign}${pad(Math.floor(a / 60))}:${pad(a % 60)}`;
}

// 'Z', '+HH:MM' or '-HH:MM' -> minutes east of UTC; null if not an offset.
export function parseOffset(s) {
  if (s === 'Z') return 0;
  const m = /^([+-])(\d{2}):(\d{2})$/.exec(s ?? '');
  if (!m || +m[2] > 23 || +m[3] > 59) return null;
  return (m[1] === '-' ? -1 : 1) * (+m[2] * 60 + +m[3]);
}

// The time-zone choices for the date fields. 'Z' is UTC written as Z (what
// the Mac writes), '+00:00' is UTC written as an offset (what Chrome writes).
export const OFFSETS = (() => {
  const mins = new Set();
  for (let h = -12; h <= 14; h++) mins.add(h * 60);
  for (const m of [-570, -210, 210, 270, 330, 345, 390, 525, 570, 630, 765, 825]) mins.add(m);
  const list = [...mins].sort((a, b) => a - b).map((m) => ({ value: offsetString(m), label: `UTC${offsetString(m)}` }));
  for (const o of list) if (o.value === '+00:00') o.label = 'UTC+00:00';
  const i = list.findIndex((o) => o.value === '+00:00');
  list.splice(i, 0, { value: 'Z', label: 'UTC (written as Z)' });
  return list;
})();

const wallFromMs = (ms) => {
  const d = new Date(ms);
  return `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}T${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
};

const WALL = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?$/;

function wallToUtcMs(local) {
  const m = WALL.exec(local ?? '');
  if (!m) return null;
  const [, y, mo, d, h, mi, s = '0'] = m;
  if (+mo < 1 || +mo > 12 || +d < 1 || +d > 31 || +h > 23 || +mi > 59 || +s > 59) return null;
  return utcMs(+y, +mo, +d, +h, +mi, +s);
}

// The offset this device uses at a wall-clock time (daylight saving included).
export function deviceOffsetForWall(local, offsetAt = deviceOffsetAt) {
  const asUtc = wallToUtcMs(local);
  if (asUtc == null) return offsetString(offsetAt(Date.now()));
  // Two passes settle the offset around a daylight-saving change.
  let off = offsetAt(asUtc);
  off = offsetAt(asUtc - off * 60000);
  return offsetString(off);
}

// A stored date (ISO 8601 with or without zone, or a PDF date) -> the form's
// { local: 'YYYY-MM-DDTHH:MM:SS', offset }. The time is shown in this
// device's own time zone; a date stored without a zone keeps its clock time.
export function isoToForm(stored, offsetAt = deviceOffsetAt) {
  if (stored == null || stored === '') return { local: '', offset: offsetString(offsetAt(Date.now())) };
  const p = (/^\s*D:/.test(stored) ? parsePdfDate(stored) : parseIsoDate(stored)) ?? parsePdfDate(stored);
  if (!p) return { local: '', offset: offsetString(offsetAt(Date.now())), invalid: stored };
  // A date field takes no year below 1, so a date in the year 0 is left
  // as stored, and one that is there in this device's zone (0001-01-01 UTC
  // west of UTC) is shown in the zone it was stored in.
  if (p.y < 1) return { local: '', offset: offsetString(offsetAt(Date.now())), invalid: stored };
  const wallMs = utcMs(p.y, p.mo, p.d, p.h, p.mi, p.s);
  if (!p.tz) {
    const local = wallFromMs(wallMs);
    return { local, offset: deviceOffsetForWall(local, offsetAt), noZone: true };
  }
  const instant = wallMs - parseOffset(p.tz) * 60000;
  const off = offsetAt(instant);
  const local = wallFromMs(instant + off * 60000);
  if (beforeYear1(local)) return { local: wallFromMs(wallMs), offset: p.tz };
  return { local, offset: offsetString(off) };
}

const beforeYear1 = (local) => !/^\d{4}/.test(local) || local.startsWith('0000');

// The form's date -> ISO 8601 with offset; null when empty; undefined when
// it can't be read.
export function formToIso(d) {
  if (!d || !d.local) return null;
  const ms = wallToUtcMs(d.local);
  if (ms == null || parseOffset(d.offset) == null) return undefined;
  return wallFromMs(ms) + (d.offset === 'Z' ? 'Z' : d.offset);
}

// Milliseconds since 1970 for an ISO date with a zone (no zone: as UTC).
export function instantOf(iso) {
  const p = parseIsoDate(iso ?? '');
  if (!p) return null;
  return utcMs(p.y, p.mo, p.d, p.h, p.mi, p.s) - (p.tz ? parseOffset(p.tz) : 0) * 60000;
}

// The same moment shown in another time zone.
export function reZone(d, offset) {
  const iso = formToIso(d);
  if (!iso) return { ...d, offset };
  const ms = instantOf(iso) + parseOffset(offset) * 60000;
  const local = wallFromMs(ms);
  // Not into the year 0, which a date field can't show.
  if (beforeYear1(local)) return { ...d };
  return { local, offset };
}

// A date form value for a moment, in this device's time zone.
export function formFromDate(date, offsetAt = deviceOffsetAt) {
  const ms = date.getTime() - (date.getTime() % 1000);
  const off = offsetAt(ms);
  return { local: wallFromMs(ms + off * 60000), offset: offsetString(off) };
}

// ---------------------------------------------------------------- presets and dates

// The zone a preset writes its dates in: 'Z' or '+00:00' for apps that
// always write UTC, null for apps that write the computer's own zone.
// Office files always hold UTC, written as Z.
export function presetZone(preset) {
  if (preset?.write?.officeDates) return 'Z';
  const style = preset?.write?.dateStyle;
  if (style === 'quartz' || preset?.dates === 'utc-z') return 'Z';
  if (style === 'skia' || preset?.dates === 'utc-offset') return '+00:00';
  return null;
}

// Whether a preset writes this date field with the seconds set to 00
// (Word's created and modified times in .docx files).
const zeroesSeconds = (preset, f) => preset?.write?.officeDates === 'minute' && (f.role === 'created' || f.role === 'modified');
const toMinute = (d) => ({ ...d, local: `${d.local.slice(0, 16)}:00` });
const hasSeconds = (d) => !!d?.local && formToIso(d) && !/:00$/.test(d.local.length > 16 ? d.local : `${d.local}:00`);

// The date fields moved to the zone the preset's app writes, the same
// moment kept: UTC for the Mac, Chrome and every Office file, this
// device's zone otherwise (as Word, LibreOffice and pdfTeX take it from the
// computer for PDFs). Word's Office dates also lose their seconds. Empty
// and unreadable dates are left as they are.
export function datesForPreset(fields, form, preset, offsetAt = deviceOffsetAt) {
  const out = { ...form };
  const utc = presetZone(preset);
  for (const f of fields) {
    if (f.type !== 'date') continue;
    const d = form[f.key];
    const iso = formToIso(d);
    if (!iso) continue;
    out[f.key] = reZone(d, utc ?? offsetString(offsetAt(instantOf(iso))));
    if (zeroesSeconds(preset, f)) out[f.key] = toMinute(out[f.key]);
  }
  return out;
}

// The form after choosing a preset: its strings (PDF Creator/Producer, null
// when the app leaves it empty; Office Application, AppVersion, Template)
// and the dates written as the app writes them.
export function formWithPreset(fields, form, preset, offsetAt = deviceOffsetAt, { previous = null, initial = null } = {}) {
  const out = formWithoutPreset(fields, form, previous, initial);
  for (const [k, v] of Object.entries(preset.fields ?? {})) out[k] = v ?? '';
  return datesForPreset(fields, out, preset, offsetAt);
}

// The form with what the previous preset filled in taken back to the
// file's own values, so a newly picked app (or "Keep as it is") doesn't
// carry the old app's strings (Word's Normal.dotm) or its dates (seconds
// set to 00, another zone). Values typed in since are left as they are.
export function formWithoutPreset(fields, form, previous, initial) {
  const out = { ...form };
  if (!previous || !initial) return out;
  for (const [k, v] of Object.entries(previous.fields ?? {})) {
    if ((out[k] ?? '') === (v ?? '')) out[k] = initial[k] ?? '';
  }
  for (const f of fields) {
    if (f.type !== 'date') continue;
    const was = formToIso(initial[f.key]);
    const now = formToIso(out[f.key]);
    if (!was || !now) continue;
    const a = instantOf(was);
    const b = instantOf(now);
    if (a === b || (zeroesSeconds(previous, f) && b === Math.floor(a / 60000) * 60000)) out[f.key] = initial[f.key];
  }
  return out;
}

const pdfOffsetExample = (minutes, style) => {
  const o = offsetString(minutes);
  if (style === 'libreoffice') return minutes === 0 ? "Z'" : `${o.slice(0, 3)}'${o.slice(4)}`;
  if (style === 'standard' && minutes === 0) return 'Z';
  return `${o.slice(0, 3)}'${o.slice(4)}'`;
};

const OFFICE_ABSENT_TEXT = { revision: 'no revision number', category: 'no category' };

// The Office version of presetMatchLine: the app.xml strings, the core
// fields the app leaves out, how it writes the dates (when known), and
// for Microsoft's apps the zip headers of the rewritten parts.
function officeMatchLine(preset, now) {
  const w = preset.write;
  const o = preset.office ?? {};
  const parts = [];
  if (o.Application) parts.push(`Application “${o.Application}”`);
  if (o.AppVersion) parts.push(`AppVersion ${o.AppVersion}`);
  if (o.Template) parts.push(`template ${o.Template}`);
  for (const key of preset.absent ?? []) parts.push(OFFICE_ABSENT_TEXT[key] ?? `no ${key}`);
  if (w.datesResearched) {
    const iso = `${now.toISOString().slice(0, 19)}Z`;
    if (w.officeDates === 'minute') parts.push(`both times in UTC with the seconds set to 00, as in ${iso.slice(0, 17)}00Z`);
    else parts.push(`both times in UTC to the second, as in ${iso}`);
  }
  const list = parts.length > 1 ? `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}` : parts[0];
  let zip = '';
  if (w.zip) {
    zip = preset.appName === 'Word'
      ? ' The rewritten parts get the zip headers Office writes, worked out from Excel and PowerPoint files because no Word file was at hand.'
      : ' The rewritten parts get the zip headers Office writes.';
  }
  return `Matches a real ${preset.appName} file: ${list}.${zip}`;
}

// One plain line on what the saved file will share with a real file from
// the preset's app: for a PDF the header, XMP, how the dates are written
// and, for Quartz, the file layout; for an Office file the app strings,
// the dates and Office's zip headers. null when the
// preset has no file-level traits.
export function presetMatchLine(preset, offsetAt = deviceOffsetAt, now = new Date()) {
  const w = preset?.write;
  if (!w) return null;
  if (w.officeDates) return officeMatchLine(preset, now);
  const parts = [];
  if (w.pdfVersion) parts.push(`PDF version ${w.pdfVersion} in the header`);
  if (w.xmp === false) parts.push('no XMP block');
  else if (w.xmpIds === 'word') parts.push('an XMP block with one ID in capitals, as Word writes it');
  else if (w.xmpIds === 'none') parts.push('an XMP block without document IDs');
  else parts.push('an XMP block');
  const absent = new Set(preset.absent ?? []);
  const which = absent.has('CreationDate') && absent.has('ModDate') ? null
    : absent.has('ModDate') ? 'only a created time' : 'both times';
  const local = pdfOffsetExample(offsetAt(now.getTime()), w.dateStyle);
  if (!which) parts.push('no dates');
  else if (w.dateStyle === 'quartz') parts.push(`${which} in UTC, written as Z00'00'`);
  else if (w.dateStyle === 'skia') parts.push(`${which} in UTC, written as +00'00'`);
  else if (w.dateStyle === 'libreoffice') parts.push(`${which} in your time zone, written as ${local}${local === "Z'" ? '' : ' with no closing apostrophe'}`);
  else parts.push(`${which} in your time zone, written as ${local}`);
  const layout = w.syntax === 'quartz' ? ' The objects, cross-reference table and trailer are laid out as Quartz writes them.' : '';
  return `Matches a real ${preset.label.replace(/ \(.*\)$/, '')} file: ${parts.join(', ')}.${layout}`;
}

// ---------------------------------------------------------------- form <-> changes

// Form state from stored values: text as is, dates as { local, offset }.
export function formFromValues(fields, values, offsetAt = deviceOffsetAt) {
  const form = {};
  for (const f of fields) {
    const v = values[f.key];
    form[f.key] = f.type === 'date' ? isoToForm(v ?? '', offsetAt) : v ?? '';
  }
  return form;
}

const sameDate = (a, b) => formToIso(a) === formToIso(b);

/**
 * The changes to hand to a writer: only the fields the person changed.
 *   initial: the form as it was filled from the file
 *   current: the form now (it may hold keys initial lacks, e.g. added by a preset)
 * Returns { removeAll: true } or { info: { key: value | null } } where a
 * string sets the key and null removes it. Dates are ISO 8601 with offset.
 * Unreadable dates are listed in `invalid` and left out.
 */
export function buildChanges(fields, initial, current, { removeAll = false } = {}) {
  if (removeAll) return { removeAll: true, info: {}, invalid: [] };
  const info = {};
  const invalid = [];
  const types = new Map(fields.map((f) => [f.key, f.type]));
  for (const key of new Set([...Object.keys(initial), ...Object.keys(current)])) {
    const now = current[key];
    const was = initial[key];
    if (types.get(key) === 'date' || (now && typeof now === 'object')) {
      if (now === undefined || sameDate(was, now)) continue;
      const iso = formToIso(now);
      if (iso === undefined) invalid.push(key);
      else if (iso !== null || formToIso(was)) info[key] = iso;
    } else {
      const a = now ?? '';
      const b = was ?? '';
      if (a === b) continue;
      info[key] = a === '' ? null : a;
    }
  }
  return { removeAll: false, info, invalid };
}

// The changes the Save button hands to the writer. With a preset, they
// also carry its file-level options (header, XMP, date style...) as
// `write`, and both dates, touched or not, so they are written in the
// app's style and zone. Without a preset this is buildChanges.
export function changesForSave(fields, initial, current, { removeAll = false, preset = null } = {}) {
  const changes = buildChanges(fields, initial, current, { removeAll });
  if (removeAll || !preset?.write) return changes;
  changes.write = { ...preset.write };
  for (const f of fields) {
    if (f.type !== 'date') continue;
    if (!(f.key in changes.info)) {
      const iso = formToIso(current[f.key]);
      if (iso) changes.info[f.key] = iso;
    }
    // Word's created and modified: the seconds set to 00, also when typed in later.
    const iso = changes.info[f.key];
    if (iso && zeroesSeconds(preset, f)) changes.info[f.key] = formToIso(toMinute(isoToFormKeepZone(iso)));
  }
  return changes;
}

// An ISO date as a form value in its own zone (no conversion).
function isoToFormKeepZone(iso) {
  const m = /^(.*?)(Z|[+-]\d{2}:\d{2})$/.exec(iso);
  return m ? { local: m[1], offset: m[2] } : { local: iso, offset: 'Z' };
}

// The values a reader would see after these changes (for the warnings).
export function valuesAfter(initialValues, changes) {
  const out = changes.removeAll ? {} : { ...initialValues };
  for (const [k, v] of Object.entries(changes.info ?? {})) {
    if (v === null || v === '') delete out[k];
    else out[k] = v;
  }
  return out;
}

// ---------------------------------------------------------------- warnings

const FUTURE_SLACK_MS = 5 * 60000;

// A warning's sentence from text and { value } parts: text is the sentence
// as plain text, and parts keep each quoted name apart, so the page can
// show it in a bdi. quote(v) makes such a part.
const quote = (v) => ({ value: String(v) });
const said = (...parts) => ({ text: parts.map((x) => x.value ?? x).join(''), parts: parts.filter((x) => x !== '') });

/**
 * Plain warnings about the form; none of them blocks saving.
 * Each: { id, key?, text, parts, action?: { label, type: 'clear'|'zone'|'add'|'copy'|'set', key, value } }
 *   parts: text as text and { value } parts, one for each quoted name.
 *   key: the field the warning is about, so the UI can show it under that
 *   row; none for warnings about a field the form doesn't have yet.
 *   preset: resolvePreset(...) or null; kind: 'pdf' or an Office kind.
 */
export function checkForm(fields, form, { preset = null, kind = 'pdf', now = new Date(), removeAll = false } = {}) {
  const out = [];
  if (removeAll) return out;
  const byRole = (role) => fields.find((f) => f.role === role);
  const label = (key) => fields.find((f) => f.key === key)?.label ?? key;
  const created = byRole('created');
  const modified = byRole('modified');
  const iso = (f) => (f ? formToIso(form[f.key]) : null);
  const cIso = iso(created);
  const mIso = iso(modified);

  for (const f of fields) {
    if (f.type !== 'date') continue;
    const v = formToIso(form[f.key]);
    if (v === undefined) out.push({ id: `invalid-${f.key}`, key: f.key, ...said('“', quote(f.label), "” isn't a complete date and time, so it will be left as it is.") });
    else if (v && instantOf(v) > now.getTime() + FUTURE_SLACK_MS) {
      out.push({ id: `future-${f.key}`, key: f.key, ...said('“', quote(f.label), '” is in the future. Anyone who looks will notice that.') });
    }
  }
  if (cIso && mIso && instantOf(mIso) < instantOf(cIso)) {
    out.push({
      id: 'modified-before-created',
      key: modified.key,
      ...said('“', quote(modified.label), '” is earlier than “', quote(created.label), '”. No app writes it that way.'),
      action: { label: `Use the created time for both`, type: 'copy', key: modified.key, from: created.key },
    });
  }
  if (!preset) return out;

  for (const key of preset.absent) {
    if (isFilled(form[key])) {
      out.push({
        id: `absent-${key}`,
        key,
        ...said(`${preset.label} normally leaves “`, quote(label(key)), '” empty, but it is filled in.'),
        action: { label: 'Remove it', type: 'clear', key },
      });
    }
  }
  if (kind !== 'pdf') {
    // Office files hold UTC whatever zone the form shows, so only Word's
    // seconds are worth a note.
    for (const f of [created, modified]) {
      if (!f || !zeroesSeconds(preset, f) || !hasSeconds(form[f.key])) continue;
      const fixed = toMinute(form[f.key]);
      out.push({
        id: `seconds-${f.key}`,
        key: f.key,
        ...said(`${preset.appName} writes times with the seconds set to 00, so “`, quote(f.label), `” will be saved as ${fixed.local.slice(11)}.`),
        action: { label: 'Set the seconds to 00', type: 'set', key: f.key, value: fixed },
      });
    }
    return out;
  }
  const utcWanted = preset.dates === 'utc-z' ? 'Z' : preset.dates === 'utc-offset' ? '+00:00' : null;
  if (utcWanted) {
    for (const f of [created, modified]) {
      const v = form[f.key];
      if (v?.local && formToIso(v) && v.offset !== utcWanted) {
        out.push({
          id: `zone-${f.key}`,
          key: f.key,
          ...said(`${preset.label} writes times in UTC, but “`, quote(f.label), `” is set to UTC${v.offset === 'Z' ? '' : v.offset}.`),
          action: { label: 'Switch to UTC', type: 'zone', key: f.key, value: utcWanted },
        });
      }
    }
  }
  if (preset.sameDates && cIso && mIso && instantOf(cIso) !== instantOf(mIso) && !out.some((w) => w.id === 'modified-before-created')) {
    out.push({
      id: 'same-dates',
      key: modified.key,
      ...said(`${preset.label} writes the same time for “`, quote(created.label), '” and “', quote(modified.label), '”.'),
      action: { label: 'Use the created time for both', type: 'copy', key: modified.key, from: created.key },
    });
  }
  for (const [key, value] of Object.entries(preset.expected ?? {})) {
    if (!form[key]) {
      out.push({
        id: `expected-${key}`,
        ...said(`Files from ${preset.label} also carry a field called “`, quote(key), "”. This one doesn't."),
        action: { label: 'Add it', type: 'add', key, value },
      });
    }
  }
  return out;
}

// ---------------------------------------------------------------- after saving

const DATE_RE = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})/;

// Search terms for a stored date: the clock time as a PDF date writes it
// (14 digits) and as ISO 8601 writes it, both without the zone.
function dateTerms(v) {
  const p = /^\s*D:/.test(v) ? parsePdfDate(v) : parseIsoDate(v) ?? parsePdfDate(v);
  if (!p) return [];
  const iso = `${pad(p.y, 4)}-${pad(p.mo)}-${pad(p.d)}T${pad(p.h)}:${pad(p.mi)}:${pad(p.s)}`;
  const m = DATE_RE.exec(iso);
  return [`${m[1]}${m[2]}${m[3]}${m[4]}${m[5]}${m[6]}`, iso];
}

const IGNORED = new Set(['application/pdf', 'True', 'False', 'Unknown', '1.0']);
// PDF/A extension schemas describe other schemas (their namespace, prefix and
// property names), which any new XMP packet writes again. Illustrator's page
// and swatch fields (xmpTPg:, xmpG:, stDim:) hold numbers such as 255 that
// any PDF holds anyway.
const SKIP_XMP = /^(dc:format|pdf:PDFVersion|pdfaid:|pdfuaid:|xmpTPg:|xmpG:|stDim:|xmp:Rating|http:\/\/www\.aiim\.org\/pdfa\/ns\/)/;

// A long History, DocumentAncestors or Ingredients list (InDesign and
// Photoshop can keep thousands of entries) is checked for its first values
// only, so the check stays quick and the list stays readable.
export const MAX_LIST_VALUES = 100;
const extraValues = (v) => [...new Set((Array.isArray(v) ? v : [v]).filter((s) => typeof s === 'string' && s.trim()))];

/**
 * The old values to look for in the saved file, as
 * [{ label, shown, terms: [strings] }]. Values the new file is meant to
 * keep (equal to, or part of, a new value) are left out, and so are
 * values too short to search for.
 *   old: { key: value } of the file before (dates in any stored form)
 *   oldExtra: further [label, value] pairs, e.g. XMP fields
 *   after: { key: value } the new file holds
 *   older: [{ key, raw }] values only an earlier revision held; their
 *          items say older: true
 * Of a long list in oldExtra only the first MAX_LIST_VALUES unique values
 * are looked for (see longLists).
 */
export function oldValuesToCheck(fields, old, after, oldExtra = [], older = []) {
  const kept = [];
  for (const [key, v] of Object.entries(after)) {
    if (v == null) continue;
    const f = fields.find((x) => x.key === key);
    kept.push(String(v), ...(f?.type === 'date' ? dateTerms(String(v)) : []));
  }
  const isKept = (t) => kept.some((k) => k.includes(t));
  const items = [];
  const seen = new Set();
  const add = (label, shown, terms, extra) => {
    terms = [...new Set(terms)].filter((t) => t.length >= 3 && !IGNORED.has(t) && !isKept(t) && !seen.has(t));
    if (!terms.length) return;
    terms.forEach((t) => seen.add(t));
    items.push({ label, shown, terms, ...extra });
  };
  for (const [key, v] of Object.entries(old)) {
    if (v == null || v === '') continue;
    const f = fields.find((x) => x.key === key);
    const label = f?.label ?? key;
    const s = String(v);
    if (f?.type === 'date' || dateTerms(s).length && /date/i.test(key)) add(label, s, dateTerms(s));
    else add(label, s, [s]);
  }
  for (const { key, raw } of older) {
    if (raw == null || raw === '') continue;
    const f = fields.find((x) => x.key === key);
    const label = `${f?.label ?? key}, earlier version`;
    const s = String(raw);
    const isDate = f?.type === 'date' || /date/i.test(key);
    add(label, s, isDate ? dateTerms(s) : [s], { older: true, date: isDate });
  }
  for (const [key, v] of oldExtra) {
    if (SKIP_XMP.test(key)) continue;
    for (const s of extraValues(v).slice(0, MAX_LIST_VALUES)) {
      if (/Date$/.test(key)) add(key, s, dateTerms(s));
      else add(key, s, [s]);
    }
  }
  return items;
}

// The lists in oldExtra too long to check whole, as [{ label, count }]:
// count is how many of their values oldValuesToCheck left out.
export function longLists(oldExtra = []) {
  return oldExtra
    .filter(([key]) => !SKIP_XMP.test(key))
    .map(([key, v]) => ({ label: key, count: extraValues(v).length - MAX_LIST_VALUES }))
    .filter((x) => x.count > 0);
}

// ---------------------------------------------------------------- the page

// A stored date (ISO or PDF) as its moment and the offset it is written
// with; null when empty or unreadable.
function momentOf(stored) {
  if (stored == null || stored === '') return null;
  const s = String(stored);
  const p = /^\s*D:/.test(s) ? parsePdfDate(s) : parseIsoDate(s) ?? parsePdfDate(s);
  if (!p) return s;
  const off = p.tz ? parseOffset(p.tz) : null;
  return `${utcMs(p.y, p.mo, p.d, p.h, p.mi, p.s) - (off ?? 0) * 60000}|${off}`;
}

// Whether two stored dates say the same: the same moment in the same zone.
// UTC written as Z or as +00:00 is the same to anyone reading it.
export const sameDateValue = (a, b) => momentOf(a) === momentOf(b);

// The keys whose form value differs from the one filled in from the file:
// text compared as typed, dates by moment and zone (so the same moment
// shown in another zone counts, as the file then says another time).
export function changedKeys(fields, initial, form) {
  const out = new Set();
  for (const f of fields) {
    const a = initial[f.key];
    const b = form[f.key];
    if (f.type === 'date' || (a && typeof a === 'object') || (b && typeof b === 'object')) {
      const ia = formToIso(a);
      const ib = formToIso(b);
      if (ia === undefined || ib === undefined ? ia !== ib || a?.local !== b?.local : !sameDateValue(ia, ib)) out.add(f.key);
    } else if ((a ?? '') !== (b ?? '')) out.add(f.key);
  }
  return out;
}

const clip = (s, n = 40) => {
  const t = String(s).replace(/\s+/g, ' ').trim();
  if (t.length <= n) return t;
  // Not between the two halves of an emoji or other astral character.
  return `${t.slice(0, n - 1).replace(/[\uD800-\uDBFF]$/, '').trimEnd()}…`;
};

const PLATFORM = [
  [/Macintosh|Mac OS X|MacOSX|macOS|Darwin/i, 'on a Mac'],
  [/Windows|Win64|WNT|Win32/i, 'on Windows'],
  [/Android/i, 'on Android'],
  [/iPhone|iPad|iOS/i, 'on an iPhone or iPad'],
  [/Linux|X11|Unix/i, 'on Linux'],
];
const platformOf = (s) => PLATFORM.find(([re]) => re.test(s))?.[1] ?? null;
const withPlatform = (name, s) => {
  const p = platformOf(s);
  return p ? `${name} ${p}` : name;
};

// A short, plain name for the app a file says made it ("Chrome on a Mac",
// "Word", "LibreOffice on a Mac"), or the stored text cut to 40 characters.
// null when the value is empty.
export function appShortName(value) {
  const s = String(value ?? '').trim();
  if (!s) return null;
  if (/Mozilla\/5\.0/.test(s)) {
    const browser = /Edg\//.test(s) ? 'Edge' : /OPR\//.test(s) ? 'Opera' : /Chrome\//.test(s) ? 'Chrome'
      : /Firefox\//.test(s) ? 'Firefox' : /Safari\//.test(s) ? 'Safari' : 'a web browser';
    return withPlatform(browser, s);
  }
  if (/^Skia\/PDF/i.test(s)) return 'Chrome';
  if (/LibreOffice|OpenOffice/i.test(s)) return withPlatform('LibreOffice', s);
  const ms = /Microsoft[®\s]*(?:Office\s+)?(Word|Excel|PowerPoint)/i.exec(s);
  if (ms) return ms[1][0].toUpperCase() + ms[1].slice(1).toLowerCase();
  if (/Google Docs/i.test(s)) return 'Google Docs';
  if (/^Pages\b/i.test(s)) return 'Pages';
  if (/^Keynote\b/i.test(s)) return 'Keynote';
  if (/^Numbers\b/i.test(s)) return 'Numbers';
  if (/LaTeX|pdfTeX|XeTeX|LuaTeX/i.test(s)) return 'LaTeX';
  if (/Quartz PDFContext/i.test(s)) return 'a Mac';
  return clip(s);
}

const KEYS = {
  pdf: { who: ['Author'], app: ['Creator', 'Producer'], dates: ['CreationDate', 'ModDate'] },
  office: { who: ['creator', 'lastModifiedBy', 'Company', 'Manager', 'printedBy'], app: ['Application'], dates: ['created', 'modified', 'lastPrinted'] },
};

const listOf = (parts) => (parts.length > 1 ? `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}` : parts[0]);

/**
 * One sentence on what a file says about who made it, with which app and
 * when, built from the values it has:
 *   "This file names Jane Doe, says it came from Chrome on a Mac, and dates
 *    itself to the second."
 * Falls back to a general line when it names no one, no app and no date,
 * and to "says nothing" when it holds no metadata at all.
 */
export function verdictLine(kind, values = {}) {
  const k = kind === 'pdf' ? KEYS.pdf : KEYS.office;
  const has = (key) => values[key] != null && String(values[key]).trim() !== '';
  if (!Object.keys(values).some(has)) return 'This file says nothing about who made it, with which app, or when.';

  const parts = [];
  const names = [];
  for (const key of k.who) {
    if (!has(key)) continue;
    const n = clip(values[key]);
    if (!names.includes(n)) names.push(n);
  }
  if (names.length) {
    const shown = names.slice(0, 2);
    if (names.length > 2) shown.push(names.length === 3 ? 'one more name' : `${names.length - 2} more names`);
    parts.push(`names ${listOf(shown)}`);
  }
  const appKey = k.app.find(has);
  if (appKey) parts.push(`says it came from ${appShortName(values[appKey])}`);
  const dates = k.dates.filter(has).map((key) => {
    const s = String(values[key]);
    return (/^\s*D:/.test(s) ? parsePdfDate(s) : parseIsoDate(s) ?? parsePdfDate(s));
  });
  if (dates.length) {
    // A date alone (or exactly midnight) says less than a time to the second.
    if (dates.some((p) => p?.s)) parts.push('dates itself to the second');
    else if (dates.some((p) => p && (p.h || p.mi))) parts.push('dates itself to the minute');
    else parts.push('carries a date');
  }
  if (!parts.length) return 'Here is what this file says about who made it.';
  if (parts.length === 1) return `This file ${parts[0]}.`;
  return `This file ${parts.slice(0, -1).join(', ')}${parts.length > 2 ? ',' : ''} and ${parts.at(-1)}.`;
}

// The short mark and name on a preset's tile (the full label is the tile's
// accessible name). Office files show the app that saves that kind.
const TILES = {
  'word-m365-win': { sym: 'Wd', name: 'Word', byKind: { xlsx: { sym: 'Xl', name: 'Excel' }, pptx: { sym: 'Pp', name: 'PowerPoint' } } },
  'pages-mac': { sym: 'Pg', name: 'Pages', os: 'Mac' },
  'mac-print': { sym: 'Pr', name: 'Print to PDF', os: 'Mac' },
  'libreoffice-writer': { sym: 'Lo', name: 'LibreOffice' },
  'google-docs': { sym: 'Gd', name: 'Google Docs' },
  'chrome-pdf': { sym: 'Ch', name: 'Chrome' },
  latex: { sym: 'Tx', name: 'LaTeX' },
};

export function presetTile(id, kind = 'pdf', label = id) {
  const t = TILES[id];
  if (!t) {
    const name = String(label).replace(/ \(.*\)$/, '');
    const letters = name.replace(/[^A-Za-z]/g, '');
    return { sym: letters.slice(0, 1).toUpperCase() + letters.slice(1, 2).toLowerCase(), name, os: null };
  }
  const k = t.byKind?.[kind] ?? {};
  return { sym: k.sym ?? t.sym, name: k.name ?? t.name, os: t.os ?? null };
}

// The line next to the change count on the save bar.
export function changeCountText(n, removeAll = false) {
  if (removeAll) return 'Everything will be removed.';
  if (n === 0) return 'No changes yet.';
  return n === 1 ? '1 change.' : `${n} changes.`;
}

// The verdict of the read-back check: n old values looked for, found of
// them still in the saved file.
export function verifyVerdict(n, found) {
  if (!found) return n === 1 ? 'The old value is not left in the new copy.' : 'None of the old values are left in the new copy.';
  if (n === 1) return 'The old value is still somewhere in the saved file.';
  return found === 1 ? 'One old value is still somewhere in the saved file.' : `${found} old values are still somewhere in the saved file.`;
}

// The end of its detail line when some were found: how many were not ('' if none).
export function notFoundText(n, found) {
  const rest = n - found;
  if (rest <= 0) return '';
  return rest === 1 ? ' The other one was not found.' : ` The other ${rest} were not found.`;
}
