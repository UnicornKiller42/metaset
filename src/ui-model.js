// The browser UI's logic without the DOM: which fields to show, turning
// stored dates into form values and back, the form into the changes the
// writers take, the plain warnings, and the old values to look for after
// saving. Everything here is pure, so node:test can cover it.

import { parseIsoDate, parsePdfDate } from './text.js';

// ---------------------------------------------------------------- fields

export const GROUPS = [
  { id: 'who', title: 'Who' },
  { id: 'app', title: 'App' },
  { id: 'when', title: 'When' },
  { id: 'about', title: 'Title, subject and keywords' },
  { id: 'other', title: 'Other fields' },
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

export const fieldsFor = (kind) => (kind === 'pdf' ? PDF_FIELDS : OFFICE_FIELDS);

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
  return Date.UTC(+y, +mo - 1, +d, +h, +mi, +s);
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
  const wallMs = Date.UTC(p.y, p.mo - 1, p.d, p.h, p.mi, p.s);
  if (!p.tz) {
    const local = wallFromMs(wallMs);
    return { local, offset: deviceOffsetForWall(local, offsetAt), noZone: true };
  }
  const instant = wallMs - parseOffset(p.tz) * 60000;
  const off = offsetAt(instant);
  return { local: wallFromMs(instant + off * 60000), offset: offsetString(off) };
}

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
  return Date.UTC(p.y, p.mo - 1, p.d, p.h, p.mi, p.s) - (p.tz ? parseOffset(p.tz) : 0) * 60000;
}

// The same moment shown in another time zone.
export function reZone(d, offset) {
  const iso = formToIso(d);
  if (!iso) return { ...d, offset };
  const ms = instantOf(iso) + parseOffset(offset) * 60000;
  return { local: wallFromMs(ms), offset };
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
export function presetZone(preset) {
  const style = preset?.write?.dateStyle;
  if (style === 'quartz' || preset?.dates === 'utc-z') return 'Z';
  if (style === 'skia' || preset?.dates === 'utc-offset') return '+00:00';
  return null;
}

// The date fields moved to the zone the preset's app writes, the same
// moment kept: UTC for the Mac and Chrome, this device's zone otherwise
// (as Word, LibreOffice and pdfTeX take it from the computer). Empty and
// unreadable dates are left as they are.
export function datesForPreset(fields, form, preset, offsetAt = deviceOffsetAt) {
  const out = { ...form };
  const utc = presetZone(preset);
  for (const f of fields) {
    if (f.type !== 'date') continue;
    const d = form[f.key];
    const iso = formToIso(d);
    if (!iso) continue;
    out[f.key] = reZone(d, utc ?? offsetString(offsetAt(instantOf(iso))));
  }
  return out;
}

// The PDF form after choosing a preset: its Creator/Producer (null: the
// app leaves it empty) and the dates moved to the app's zone.
export function formWithPreset(fields, form, preset, offsetAt = deviceOffsetAt) {
  const out = { ...form };
  for (const [k, v] of Object.entries(preset.fields ?? {})) out[k] = v ?? '';
  return datesForPreset(fields, out, preset, offsetAt);
}

const pdfOffsetExample = (minutes, style) => {
  const o = offsetString(minutes);
  if (style === 'libreoffice') return minutes === 0 ? "Z'" : `${o.slice(0, 3)}'${o.slice(4)}`;
  if (style === 'standard' && minutes === 0) return 'Z';
  return `${o.slice(0, 3)}'${o.slice(4)}'`;
};

// One plain line on what the saved PDF will share with a real file from
// the preset's app: header, XMP and how the dates are written. null when
// the preset has no file-level traits.
export function presetMatchLine(preset, offsetAt = deviceOffsetAt, now = new Date()) {
  const w = preset?.write;
  if (!w) return null;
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
  return `Matches a real ${preset.label.replace(/ \(.*\)$/, '')} file: ${parts.join(', ')}.`;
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
    if (f.type !== 'date' || f.key in changes.info) continue;
    const iso = formToIso(current[f.key]);
    if (iso) changes.info[f.key] = iso;
  }
  return changes;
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

/**
 * Plain warnings about the form; none of them blocks saving.
 * Each: { id, text, action?: { label, type: 'clear'|'zone'|'add'|'copy', key, value } }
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
    if (v === undefined) out.push({ id: `invalid-${f.key}`, text: `“${f.label}” isn't a complete date and time, so it will be left as it is.` });
    else if (v && instantOf(v) > now.getTime() + FUTURE_SLACK_MS) {
      out.push({ id: `future-${f.key}`, text: `“${f.label}” is in the future. Anyone who looks will notice that.` });
    }
  }
  if (cIso && mIso && instantOf(mIso) < instantOf(cIso)) {
    out.push({
      id: 'modified-before-created',
      text: `“${modified.label}” is earlier than “${created.label}”. No app writes it that way.`,
      action: { label: `Use the created time for both`, type: 'copy', key: modified.key, from: created.key },
    });
  }
  if (!preset || kind !== 'pdf') return out;

  for (const key of preset.absent) {
    const v = form[key];
    const set = v && typeof v === 'object' ? !!v.local : !!v;
    if (set) {
      out.push({
        id: `absent-${key}`,
        text: `${preset.label} normally leaves “${label(key)}” empty, but it is filled in.`,
        action: { label: 'Remove it', type: 'clear', key },
      });
    }
  }
  const utcWanted = preset.dates === 'utc-z' ? 'Z' : preset.dates === 'utc-offset' ? '+00:00' : null;
  if (utcWanted) {
    for (const f of [created, modified]) {
      const v = form[f.key];
      if (v?.local && formToIso(v) && v.offset !== utcWanted) {
        out.push({
          id: `zone-${f.key}`,
          text: `${preset.label} writes times in UTC, but “${f.label}” is set to UTC${v.offset === 'Z' ? '' : v.offset}.`,
          action: { label: 'Switch to UTC', type: 'zone', key: f.key, value: utcWanted },
        });
      }
    }
  }
  if (preset.sameDates && cIso && mIso && instantOf(cIso) !== instantOf(mIso) && !out.some((w) => w.id === 'modified-before-created')) {
    out.push({
      id: 'same-dates',
      text: `${preset.label} writes the same time for “${created.label}” and “${modified.label}”.`,
      action: { label: 'Use the created time for both', type: 'copy', key: modified.key, from: created.key },
    });
  }
  for (const [key, value] of Object.entries(preset.expected ?? {})) {
    if (!form[key]) {
      out.push({
        id: `expected-${key}`,
        text: `Files from ${preset.label} also carry a field called “${key}”. This one doesn't.`,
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
const SKIP_XMP = /^(dc:format|pdf:PDFVersion|pdfaid:|xmpTPg:|xmp:Rating)/;

/**
 * The old values to look for in the saved file, as
 * [{ label, shown, terms: [strings] }]. Values the new file is meant to
 * keep (equal to, or part of, a new value) are left out, and so are
 * values too short to search for.
 *   old: { key: value } of the file before (dates in any stored form)
 *   oldExtra: further [label, value] pairs, e.g. XMP fields
 *   after: { key: value } the new file holds
 */
export function oldValuesToCheck(fields, old, after, oldExtra = []) {
  const kept = [];
  for (const [key, v] of Object.entries(after)) {
    if (v == null) continue;
    const f = fields.find((x) => x.key === key);
    kept.push(String(v), ...(f?.type === 'date' ? dateTerms(String(v)) : []));
  }
  const isKept = (t) => kept.some((k) => k.includes(t));
  const items = [];
  const seen = new Set();
  const add = (label, shown, terms) => {
    terms = [...new Set(terms)].filter((t) => t.length >= 3 && !IGNORED.has(t) && !isKept(t) && !seen.has(t));
    if (!terms.length) return;
    terms.forEach((t) => seen.add(t));
    items.push({ label, shown, terms });
  };
  for (const [key, v] of Object.entries(old)) {
    if (v == null || v === '') continue;
    const f = fields.find((x) => x.key === key);
    const label = f?.label ?? key;
    const s = String(v);
    if (f?.type === 'date' || dateTerms(s).length && /date/i.test(key)) add(label, s, dateTerms(s));
    else add(label, s, [s]);
  }
  for (const [key, v] of oldExtra) {
    if (SKIP_XMP.test(key)) continue;
    for (const s of Array.isArray(v) ? v : [v]) {
      if (typeof s !== 'string' || !s.trim()) continue;
      if (/Date$/.test(key)) add(key, s, dateTerms(s));
      else add(key, s, [s]);
    }
  }
  return items;
}
