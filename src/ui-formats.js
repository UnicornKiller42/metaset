// One shape for every file kind the UI opens:
//   { kind, values, raw, extra, flags, notes, write(changes), reread(bytes) }
// values: { key: string } with dates as ISO 8601 (keys match ui-model's fields)
// raw:    the values as stored, for the "old values are gone" check
// extra:  [[label, value]] further stored values to look for (e.g. XMP)

import { readMetadata, writeMetadata, EncryptedPDFError, PDFError } from './pdf.js';

export class UnsupportedError extends Error {}
export class OfficeComingSoon extends Error {}

const OFFICE_EXT = /\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx)$/i;
const OFFICE_KIND = (name) => {
  const e = (/\.(\w+)$/.exec(name)?.[1] ?? '').toLowerCase();
  if (e.startsWith('d')) return 'docx';
  if (e.startsWith('x')) return 'xlsx';
  return 'pptx';
};

const isPdf = (b) => {
  const head = String.fromCharCode(...b.subarray(0, 1024));
  return head.includes('%PDF-');
};
const isZip = (b) => b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b;

export function detectKind(name, bytes) {
  if (isPdf(bytes)) return 'pdf';
  if (isZip(bytes) && OFFICE_EXT.test(name)) return 'office';
  if (/\.pdf$/i.test(name)) return 'pdf';
  if (OFFICE_EXT.test(name)) return 'office';
  if (/\.(doc|xls|ppt)$/i.test(name)) throw new UnsupportedError('old-office');
  throw new UnsupportedError('unknown');
}

// ---------------------------------------------------------------- PDF

function pdfView(meta) {
  return {
    values: { ...meta.info },
    raw: { ...meta.raw },
    extra: Object.entries(meta.xmpFields ?? {}),
    flags: { encrypted: meta.encrypted, signed: meta.signed },
    facts: { pages: meta.pageCount, version: meta.pdfVersion, revisions: meta.revisions },
    notes: [],
  };
}

function openPdf(bytes) {
  const meta = readMetadata(bytes);
  return {
    kind: 'pdf',
    ...pdfView(meta),
    // changes.write: a preset's file-level options (header, XMP, date style...).
    write: (changes) => writeMetadata(bytes, changes.removeAll
      ? { removeAll: true, info: changes.info }
      : { ...(changes.write ?? {}), info: changes.info }),
    reread: (out) => pdfView(readMetadata(out)),
  };
}

// ---------------------------------------------------------------- Office

let officeModule;
async function loadOffice() {
  if (officeModule !== undefined) return officeModule;
  try {
    const m = await import('./office.js');
    officeModule = typeof m.readOfficeMetadata === 'function' && typeof m.writeOfficeMetadata === 'function' ? m : null;
  } catch {
    officeModule = null;
  }
  return officeModule;
}

const CUSTOM = 'custom: ';
const APP_KEYS = ['Application', 'AppVersion', 'Company', 'Manager', 'Template', 'TotalTime', 'HyperlinkBase'];

const PEOPLE_TEXT = {
  'comment-authors': 'Comments in this file name the people who wrote them',
  'tracked-change-authors': 'Tracked changes in this file name the people who made them',
  people: 'This file keeps a list of the people who commented or edited',
};

function officeView(m) {
  const values = {};
  const raw = {};
  for (const [k, v] of Object.entries(m.core ?? {})) if (v != null && v !== '') values[k] = String(v);
  for (const [k, v] of Object.entries(m.coreRaw ?? {})) if (v != null && v !== '') raw[k] = String(v);
  for (const [k, v] of Object.entries(m.app ?? {})) {
    if (v == null || v === '') continue;
    if (APP_KEYS.includes(k)) values[k] = raw[k] = String(v);
  }
  for (const [k, v] of Object.entries(m.custom ?? {})) if (v != null && v !== '') values[CUSTOM + k] = raw[CUSTOM + k] = String(v);
  const notes = [];
  for (const w of m.warnings ?? []) {
    const lead = PEOPLE_TEXT[w.type];
    if (!lead) continue;
    const names = (w.names ?? []).slice(0, 6);
    notes.push(`${lead}${names.length ? `: ${names.join(', ')}` : ''}. metaset doesn't change those, so remove or resolve them in the app before you send the file.`);
  }
  return { values, raw, extra: [], flags: { encrypted: false, signed: false }, facts: {}, notes };
}

function splitOfficeChanges(info) {
  const out = { core: {}, app: {}, custom: {} };
  for (const [k, v] of Object.entries(info ?? {})) {
    if (k.startsWith(CUSTOM)) out.custom[k.slice(CUSTOM.length)] = v;
    else if (APP_KEYS.includes(k)) out.app[k] = v;
    else out.core[k] = v;
  }
  return out;
}

async function openOffice(name, bytes) {
  const office = await loadOffice();
  if (!office) throw new OfficeComingSoon();
  const m = office.readOfficeMetadata(bytes);
  const kind = ['docx', 'xlsx', 'pptx'].includes(m.kind) ? m.kind : OFFICE_KIND(name);
  return {
    kind,
    ...officeView(m),
    write: (changes) => office.writeOfficeMetadata(bytes, splitOfficeChanges(changes.info), { removeAll: !!changes.removeAll }),
    reread: (out) => officeView(office.readOfficeMetadata(out)),
  };
}

// ---------------------------------------------------------------- entry

export async function openFile(name, bytes) {
  const kind = detectKind(name, bytes);
  return kind === 'pdf' ? openPdf(bytes) : openOffice(name, bytes);
}

export { EncryptedPDFError, PDFError, splitOfficeChanges, CUSTOM };
