// metaset PDF core: read a PDF's metadata, and write a fresh copy of the
// file with new metadata.
//
//   readMetadata(bytes)            -> { info, raw, xmp, xmpFields, encrypted, signed, pdfVersion, pageCount, revisions }
//   writeMetadata(bytes, changes)  -> Uint8Array
//
// The writer never appends an incremental update. It writes a new file
// holding only the objects reachable from the new trailer, so earlier
// revisions, the old Info dictionary and the old XMP packet are not in it.

import { PDFDocument, PDFError } from './document.js';
import {
  PDFDict, PDFName, PDFRef, PDFStream, PDFString, binaryToBytes, isName, serialize,
} from './objects.js';
import { DATE_STYLES, decodeText, encodeText, parsePdfDate, partsToIso, partsToPdf, toDateParts } from './text.js';
import { buildXmp, decodeXmpBytes, parseXmp, uuid } from './xmp.js';

export { PDFError };
export { DATE_STYLES, decodeText, encodeText, parsePdfDate, pdfDateToIso, partsToIso, partsToPdf, toDateParts } from './text.js';
export { parseXmp, buildXmp } from './xmp.js';

export class EncryptedPDFError extends PDFError {
  constructor() {
    super('This PDF is encrypted. metaset cannot rewrite encrypted files; remove the password protection first (for example by printing to a new PDF), then try again.');
    this.name = 'EncryptedPDFError';
    this.code = 'ENCRYPTED';
  }
}

export const STANDARD_KEYS = ['Title', 'Author', 'Subject', 'Keywords', 'Creator', 'Producer', 'CreationDate', 'ModDate', 'Trapped'];
export const DATE_KEYS = new Set(['CreationDate', 'ModDate']);

// A reference that already carries its number in the new file.
class NewRef extends PDFRef {}

const toBytes = (b) => (b instanceof Uint8Array ? b : new Uint8Array(b));

// ---------------------------------------------------------------- reading

function infoDict(doc) {
  const info = doc.resolve(doc.trailer.get('Info'));
  return info instanceof PDFDict ? info : null;
}

// An Info value as a string: text strings decoded, names without the
// slash, numbers and booleans as written. null for anything else.
function infoValueText(doc, v) {
  v = doc.resolve(v);
  if (v instanceof PDFString) return decodeText(v.bytes);
  if (v instanceof PDFName) return v.name;
  if (typeof v === 'number' || typeof v === 'boolean') return String(v);
  return null;
}

function readXmpText(doc) {
  const cat = doc.catalog;
  const m = cat instanceof PDFDict ? doc.resolve(cat.get('Metadata')) : null;
  if (!(m instanceof PDFStream)) return null;
  try {
    return decodeXmpBytes(doc.decodeStream(m));
  } catch {
    return null;
  }
}

function pdfVersionOf(doc) {
  let v = doc.headerVersion;
  const cat = doc.catalog;
  const cv = cat instanceof PDFDict ? doc.resolve(cat.get('Version')) : null;
  if (cv instanceof PDFName && /^\d+\.\d+$/.test(cv.name) && (!v || +cv.name > +v)) v = cv.name;
  return v;
}

// A signature that saving would break: a signature field with a value
// (/V), or document permissions (/Perms: DocMDP, UR3) in the catalog.
function isSigned(doc) {
  const cat = doc.catalog;
  if (!(cat instanceof PDFDict)) return false;
  const perms = doc.resolve(cat.get('Perms'));
  if (perms instanceof PDFDict && perms.keys().length) return true;
  const form = doc.resolve(cat.get('AcroForm'));
  if (!(form instanceof PDFDict)) return false;
  const seen = new Set();
  const visit = (fields, inheritedFT, depth) => {
    if (!Array.isArray(fields) || depth > 32) return false;
    for (const ref of fields) {
      if (ref instanceof PDFRef) {
        if (seen.has(ref.key)) continue;
        seen.add(ref.key);
      }
      const f = doc.resolve(ref);
      if (!(f instanceof PDFDict)) continue;
      const ft = f.nameOf('FT') ?? inheritedFT;
      if (ft === 'Sig' && doc.resolve(f.get('V')) instanceof PDFDict) return true;
      if (visit(doc.resolve(f.get('Kids')), ft, depth + 1)) return true;
    }
    return false;
  };
  try {
    return visit(doc.resolve(form.get('Fields')), undefined, 0);
  } catch {
    return false;
  }
}

function pageCountOf(doc) {
  const cat = doc.catalog;
  const pages = cat instanceof PDFDict ? doc.resolve(cat.get('Pages')) : null;
  const n = pages instanceof PDFDict ? doc.resolve(pages.get('Count')) : null;
  return typeof n === 'number' ? n : null;
}

export function readMetadata(bytes) {
  const doc = new PDFDocument(toBytes(bytes));
  return readFromDocument(doc);
}

function readFromDocument(doc) {
  const encrypted = doc.encrypted;
  const info = {};
  const raw = {};
  if (!encrypted) {
    const dict = infoDict(doc);
    for (const key of dict ? dict.keys() : []) {
      const text = infoValueText(doc, dict.get(key));
      if (text == null) continue;
      raw[key] = text;
      const parts = DATE_KEYS.has(key) ? parsePdfDate(text) : null;
      info[key] = parts ? partsToIso(parts) : text;
    }
  }
  const xmp = encrypted ? null : readXmpText(doc);
  let signed = false;
  let pageCount = null;
  try {
    signed = isSigned(doc);
    pageCount = pageCountOf(doc);
  } catch {
    // encrypted or damaged: leave the defaults
  }
  return {
    info,
    raw,
    xmp,
    xmpFields: xmp ? parseXmp(xmp) : {},
    encrypted,
    signed,
    pdfVersion: pdfVersionOf(doc),
    pageCount,
    revisions: doc.revisions,
    repaired: doc.repaired,
  };
}

// ---------------------------------------------------------------- writing

// The Info value to write for key, from what the caller passed.
function encodeInfoValue(key, v, dateStyle = 'standard') {
  if (DATE_KEYS.has(key)) {
    const parts = toDateParts(v);
    if (!parts) throw new TypeError(`${key}: not a date: ${v}`);
    return new PDFString(binaryToBytes(partsToPdf(parts, dateStyle)), false);
  }
  if (key === 'Trapped' && /^(True|False|Unknown)$/.test(String(v))) return new PDFName(String(v));
  if (typeof v === 'boolean' || typeof v === 'number') v = String(v);
  if (typeof v !== 'string') throw new TypeError(`${key}: expected a string`);
  return encodeText(v);
}

// xmpMM:DocumentID and InstanceID as each app writes them.
function xmpIdsFor(style) {
  if (style === 'none') return {};
  if (style === 'word') {
    const id = `uuid:${uuid().toUpperCase()}`;
    return { documentId: id, instanceId: id };
  }
  return { documentId: `uuid:${uuid()}`, instanceId: `uuid:${uuid()}` };
}

const randomHex = (n) => {
  const b = new Uint8Array(n);
  globalThis.crypto.getRandomValues(b);
  return b;
};

/**
 * Write a new copy of the PDF with changed metadata.
 *
 * changes = {
 *   info: { Title: 'x', Author: null, CreationDate: Date|ISO|'D:...', MyKey: 'v' },
 *          // a string sets the key, null or '' removes it, undefined leaves it
 *   removeAll: false,      // start from no metadata at all (Info and XMP)
 *   keepNestedXmp: false,  // keep /Metadata streams on pages, images, fonts...
 *   keepPieceInfo: false,  // keep /PieceInfo (app private data, e.g. Illustrator's
 *                          // editing copy) and /LastModified on pages and forms
 *   xmp: true,             // write an XMP packet that matches Info; false: no /Metadata at all
 *   xmpIds: 'random',      // xmpMM IDs: 'random' (two lowercase uuids), 'word' (one
 *                          // uppercase GUID for both, as Word writes) or 'none'
 *   pdfVersion: '1.3',     // the %PDF- header (default: the file's own); a higher
 *                          // catalog /Version is dropped so readers see this one
 *   dateStyle: 'standard', // how dates are written, see DATE_STYLES in text.js;
 *                          // applied to every date in Info, kept ones included
 *   binaryComment: '%\xc4\xe5…', // the second line, as latin1 (default %\xe2\xe3\xcf\xd3)
 *   infoOrder: ['Title', 'Producer', ...], // these Info keys first, in this order
 *   trailerId: true,       // the trailer /ID: true (upper hex), 'lower', or false (none)
 * }
 */
export function writeMetadata(bytes, changes = {}) {
  const doc = new PDFDocument(toBytes(bytes));
  if (doc.encrypted) throw new EncryptedPDFError();
  const {
    info: set = {}, removeAll = false, keepNestedXmp = false, keepPieceInfo = false, xmp: wantXmp = true,
    xmpIds = 'random', pdfVersion, dateStyle = 'standard', binaryComment, infoOrder, trailerId = true,
  } = changes;
  if (!DATE_STYLES.includes(dateStyle)) throw new TypeError(`dateStyle: unknown style ${dateStyle}`);
  if (pdfVersion !== undefined && !/^[12]\.\d$/.test(String(pdfVersion))) throw new TypeError(`pdfVersion: not a PDF version: ${pdfVersion}`);
  if (binaryComment !== undefined && !/^%[^\r\n]*$/.test(binaryComment)) throw new TypeError('binaryComment: one line starting with %');
  const catalog = doc.catalog;
  if (!(catalog instanceof PDFDict)) throw new PDFError('the document catalog is missing');

  // ---- the new Info dictionary (direct values only)
  const info = new Map();
  const oldInfo = infoDict(doc);
  if (!removeAll && oldInfo) {
    for (const key of oldInfo.keys()) {
      const v = doc.resolve(oldInfo.get(key));
      if (v instanceof PDFString || v instanceof PDFName || typeof v === 'number' || typeof v === 'boolean') info.set(key, v);
    }
  }
  for (const [key, v] of Object.entries(set)) {
    if (v === undefined) continue;
    if (v === null || v === '') info.delete(key);
    else info.set(key, encodeInfoValue(key, v, dateStyle));
  }
  // Dates kept from the file are written in the same style as new ones.
  if (dateStyle !== 'standard') {
    for (const key of DATE_KEYS) {
      const v = info.get(key);
      const parts = v instanceof PDFString ? parsePdfDate(decodeText(v.bytes)) : null;
      if (parts) info.set(key, new PDFString(binaryToBytes(partsToPdf(parts, dateStyle)), false));
    }
  }
  if (Array.isArray(infoOrder)) {
    const ordered = new Map();
    for (const key of infoOrder) if (info.has(key)) ordered.set(key, info.get(key));
    for (const [key, v] of info) if (!ordered.has(key)) ordered.set(key, v);
    info.clear();
    for (const [key, v] of ordered) info.set(key, v);
  }

  // ---- the new XMP packet, from the new Info
  const oldXmp = removeAll ? {} : parseXmp(readXmpText(doc));
  const text = (key) => (info.has(key) ? infoValueText(doc, info.get(key)) : undefined);
  const iso = (key) => {
    const p = info.has(key) ? parsePdfDate(text(key)) : null;
    return p ? partsToIso(p) : undefined;
  };
  const custom = {};
  for (const key of info.keys()) if (!STANDARD_KEYS.includes(key)) custom[key] = text(key);
  const pdfaid = oldXmp['pdfaid:part'] ? { part: oldXmp['pdfaid:part'], conformance: oldXmp['pdfaid:conformance'] } : null;
  const xmpText = wantXmp && (info.size || pdfaid)
    ? buildXmp({
        title: text('Title'),
        author: text('Author'),
        subject: text('Subject'),
        keywords: text('Keywords'),
        producer: text('Producer'),
        creatorTool: text('Creator'),
        trapped: info.get('Trapped') instanceof PDFName ? info.get('Trapped').name : undefined,
        createDate: iso('CreationDate'),
        modifyDate: iso('ModDate'),
        metadataDate: iso('ModDate'),
        ...xmpIdsFor(xmpIds),
        custom,
        pdfaid,
      })
    : null;

  // ---- objects reachable from the new catalog
  const dropped = new Set();
  const oldMeta = catalog.get('Metadata');
  if (oldMeta instanceof PDFRef) dropped.add(oldMeta.key);
  const oldInfoRef = doc.trailer.get('Info');
  if (oldInfoRef instanceof PDFRef) dropped.add(oldInfoRef.key);

  const newNum = new Map(); // old ref key -> new number
  const order = []; // [old ref, value]
  let next = 1;
  const catalogRef = doc.trailer.get('Root');
  const rootKey = catalogRef instanceof PDFRef ? catalogRef.key : '#root';
  newNum.set(rootKey, next++);
  order.push([rootKey, null]);

  // Copy a value, dropping nested /Metadata (and /PieceInfo, /LastModified)
  // and noting the references it makes.
  const queue = [];
  const prune = (v, depth = 0) => {
    if (depth > 256) throw new PDFError('object graph too deep');
    if (v instanceof PDFRef) {
      if (dropped.has(v.key) || v.key === rootKey) return v;
      if (!newNum.has(v.key)) {
        const target = doc.getObject(v.num, v.gen);
        if (target === null || target === undefined) return null;
        if (target instanceof PDFStream && (isName(target.dict.get('Type'), 'XRef') || isName(target.dict.get('Type'), 'ObjStm'))) return null;
        newNum.set(v.key, next++);
        order.push([v.key, null]);
        queue.push([v.key, target]);
      }
      return v;
    }
    if (Array.isArray(v)) return v.map((x) => prune(x, depth + 1));
    if (v instanceof PDFDict) {
      const out = new PDFDict();
      for (const [k, x] of v.map) {
        if (k === 'Metadata' && !keepNestedXmp) continue;
        if ((k === 'PieceInfo' || k === 'LastModified') && !keepPieceInfo) continue;
        out.set(k, prune(x, depth + 1));
      }
      return out;
    }
    if (v instanceof PDFStream) {
      const d = prune(v.dict, depth + 1);
      d.set('Length', v.data.length);
      return new PDFStream(d, v.data);
    }
    return v;
  };

  const values = new Map();
  const newCatalog = prune(catalog);
  newCatalog.delete('Metadata');
  if (pdfVersion !== undefined) {
    const cv = doc.resolve(newCatalog.get('Version'));
    if (cv instanceof PDFName && +cv.name > +pdfVersion) newCatalog.delete('Version');
  }
  values.set(rootKey, newCatalog);
  while (queue.length) {
    const [key, target] = queue.shift();
    values.set(key, prune(target));
  }

  let infoNum = null;
  if (info.size) {
    infoNum = next++;
    order.push(['#info', null]);
    values.set('#info', new PDFDict(new Map(info)));
  }
  if (xmpText) {
    const xmpNum = next++;
    order.push(['#xmp', null]);
    const data = new TextEncoder().encode(xmpText);
    values.set('#xmp', new PDFStream(new PDFDict().set('Type', new PDFName('Metadata')).set('Subtype', new PDFName('XML')).set('Length', data.length), data));
    newCatalog.set('Metadata', new NewRef(xmpNum, 0));
    newNum.set('#xmp', xmpNum);
  }

  const mapOut = (r) => {
    if (r instanceof NewRef) return r;
    const n = newNum.get(r.key);
    return n && !dropped.has(r.key) ? new PDFRef(n, 0) : null;
  };

  // ---- serialize
  const chunks = [];
  let size = 0;
  const push = (x) => {
    const b = typeof x === 'string' ? binaryToBytes(x) : x;
    chunks.push(b);
    size += b.length;
  };
  const version = pdfVersion ?? doc.headerVersion ?? '1.7';
  push(`%PDF-${version}\n${binaryComment ?? '%\xe2\xe3\xcf\xd3'}\n`);
  const offsets = [];
  for (const [key] of order) {
    const num = key === '#info' ? infoNum : newNum.get(key);
    const v = values.get(key);
    offsets[num] = size;
    if (v instanceof PDFStream) {
      push(`${num} 0 obj\n${serialize(v.dict, mapOut)}\nstream\n`);
      push(v.data);
      push('\nendstream\nendobj\n');
    } else push(`${num} 0 obj\n${serialize(v, mapOut)}\nendobj\n`);
  }
  const xrefAt = size;
  const count = next;
  let xref = `xref\n0 ${count}\n0000000000 65535 f\r\n`;
  for (let n = 1; n < count; n++) xref += `${String(offsets[n]).padStart(10, '0')} 00000 n\r\n`;
  const trailer = new PDFDict().set('Size', count).set('Root', new NewRef(newNum.get(rootKey), 0));
  if (infoNum) trailer.set('Info', new NewRef(infoNum, 0));
  let trailerText = serialize(trailer, mapOut);
  if (trailerId) {
    // Both halves the same, as a freshly made file has (Quartz writes lowercase hex).
    let hex = [...randomHex(16)].map((x) => x.toString(16).padStart(2, '0')).join('');
    hex = trailerId === 'lower' ? hex : hex.toUpperCase();
    trailerText = trailerText.replace(/>>\s*$/, ` /ID [<${hex}> <${hex}>] >>`);
  }
  push(`${xref}trailer\n${trailerText}\nstartxref\n${xrefAt}\n%%EOF\n`);

  const out = new Uint8Array(size);
  let p = 0;
  for (const c of chunks) {
    out.set(c, p);
    p += c.length;
  }
  return out;
}
