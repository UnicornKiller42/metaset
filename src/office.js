// Office Open XML (DOCX, XLSX, PPTX) metadata: docProps/core.xml,
// docProps/app.xml and docProps/custom.xml.
//
// Writing rebuilds the ZIP: every part metaset does not change is copied
// byte for byte; core.xml is written from scratch, app.xml and custom.xml are
// edited as XML trees and re-serialized, so none of the old docProps bytes
// survive. Places that still name people but are not changed here (comment
// authors, tracked changes, people.xml, ...) are reported as warnings.

import { readZip, writeZip, ZipError } from './zip.js';

export { ZipError };
export class OfficeError extends Error {}

const NS = {
  cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dc: 'http://purl.org/dc/elements/1.1/',
  dcterms: 'http://purl.org/dc/terms/',
  dcmitype: 'http://purl.org/dc/dcmitype/',
  xsi: 'http://www.w3.org/2001/XMLSchema-instance',
  ep: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  epStrict: 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
  custom: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  customStrict: 'http://purl.oclc.org/ooxml/officeDocument/customProperties',
  vt: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
  vtStrict: 'http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
};

const REL = {
  core: [
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
    'http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties',
  ],
  app: [
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
    'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties',
  ],
  custom: [
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
    'http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties',
  ],
};

const CONTENT_TYPE = {
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  custom: 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
};

const DEFAULT_PART = { core: 'docProps/core.xml', app: 'docProps/app.xml', custom: 'docProps/custom.xml' };

// core.xml fields in the order Word writes them: [key, namespace prefix].
export const CORE_FIELDS = [
  ['title', 'dc'], ['subject', 'dc'], ['creator', 'dc'], ['keywords', 'cp'], ['description', 'dc'],
  ['lastModifiedBy', 'cp'], ['revision', 'cp'], ['lastPrinted', 'cp'], ['created', 'dcterms'],
  ['modified', 'dcterms'], ['category', 'cp'], ['contentStatus', 'cp'],
  ['language', 'dc'], ['identifier', 'dc'], ['version', 'cp'],
];
export const CORE_KEYS = ['title', 'subject', 'creator', 'keywords', 'description', 'lastModifiedBy', 'revision', 'created', 'modified', 'lastPrinted', 'category', 'contentStatus'];
const CORE_DATES = new Set(['created', 'modified', 'lastPrinted']);
const CORE_PREFIX = Object.fromEntries(CORE_FIELDS);

// app.xml fields that removeAll clears. Statistics (Pages, Words, ...),
// DocSecurity and the HeadingPairs / TitlesOfParts vectors are kept.
export const APP_PERSONAL = ['Application', 'AppVersion', 'Company', 'Manager', 'Template', 'TotalTime', 'HyperlinkBase'];

// ---------------------------------------------------------------- tiny XML

const utf8 = new TextEncoder();
const utf8Decoder = new TextDecoder('utf-8');

function decodeXmlBytes(bytes) {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  return utf8Decoder.decode(bytes).replace(/^﻿/, '');
}

const ENTITIES = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
function unescapeXml(s) {
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, e) => {
    if (e[0] === '#') {
      const cp = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return cp <= 0x10ffff ? String.fromCodePoint(cp) : m;
    }
    return ENTITIES[e] ?? m;
  });
}
const escText = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const escAttr = (s) => escText(s).replace(/"/g, '&quot;').replace(/\r/g, '&#13;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
// XML 1.0 cannot carry most control characters at all.
const cleanText = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '');

// Element: { name, attrs: [[name, value]], children: [Element | string], parent }
export function parseXml(text) {
  const root = { name: '#document', attrs: [], children: [], parent: null };
  let cur = root;
  let i = 0;
  const n = text.length;
  while (i < n) {
    const lt = text.indexOf('<', i);
    if (lt < 0) {
      if (cur !== root) cur.children.push(unescapeXml(text.slice(i)));
      break;
    }
    if (lt > i && cur !== root) cur.children.push(unescapeXml(text.slice(i, lt)));
    if (text.startsWith('<!--', lt)) {
      const end = text.indexOf('-->', lt + 4);
      if (end < 0) throw new OfficeError('XML: unterminated comment');
      i = end + 3;
    } else if (text.startsWith('<![CDATA[', lt)) {
      const end = text.indexOf(']]>', lt + 9);
      if (end < 0) throw new OfficeError('XML: unterminated CDATA');
      cur.children.push(text.slice(lt + 9, end));
      i = end + 3;
    } else if (text.startsWith('<?', lt)) {
      const end = text.indexOf('?>', lt + 2);
      if (end < 0) throw new OfficeError('XML: unterminated processing instruction');
      i = end + 2;
    } else if (text.startsWith('<!', lt)) {
      throw new OfficeError('XML: DOCTYPE declarations are not allowed in OOXML parts');
    } else if (text[lt + 1] === '/') {
      const end = text.indexOf('>', lt);
      if (end < 0) throw new OfficeError('XML: unterminated end tag');
      const name = text.slice(lt + 2, end).trim();
      if (cur === root || cur.name !== name) throw new OfficeError(`XML: unexpected </${name}>`);
      cur = cur.parent;
      i = end + 1;
    } else {
      const m = /^<([^\s/>]+)/.exec(text.slice(lt, lt + 256));
      if (!m) throw new OfficeError('XML: bad start tag');
      const el = { name: m[1], attrs: [], children: [], parent: cur };
      let j = lt + m[0].length;
      const attrRe = /\s*([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')|\s*(\/?>)/y;
      let closed = false;
      for (;;) {
        attrRe.lastIndex = j;
        const a = attrRe.exec(text);
        if (!a) throw new OfficeError(`XML: bad attribute in <${el.name}>`);
        j = attrRe.lastIndex;
        if (a[5]) {
          closed = a[5] === '/>';
          break;
        }
        el.attrs.push([a[1], unescapeXml(a[3] ?? a[4])]);
      }
      cur.children.push(el);
      if (!closed) cur = el;
      i = j;
    }
  }
  if (cur !== root) throw new OfficeError(`XML: <${cur.name}> is not closed`);
  const top = root.children.find((c) => typeof c === 'object');
  if (!top) throw new OfficeError('XML: no root element');
  return top;
}

export function serializeXml(el) {
  const attrs = el.attrs.map(([k, v]) => ` ${k}="${escAttr(v)}"`).join('');
  if (!el.children.length) return `<${el.name}${attrs}/>`;
  const inner = el.children.map((c) => (typeof c === 'string' ? escText(c) : serializeXml(c))).join('');
  return `<${el.name}${attrs}>${inner}</${el.name}>`;
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const toXmlBytes = (root) => utf8.encode(XML_DECL + serializeXml(root));

const attr = (el, name) => el.attrs.find(([k]) => k === name)?.[1];
function setAttr(el, name, value) {
  const a = el.attrs.find(([k]) => k === name);
  if (a) a[1] = value;
  else el.attrs.push([name, value]);
}
const localName = (name) => name.slice(name.indexOf(':') + 1);
const prefixOf = (name) => (name.includes(':') ? name.slice(0, name.indexOf(':')) : '');
function nsOf(el, prefix = prefixOf(el.name)) {
  const key = prefix ? `xmlns:${prefix}` : 'xmlns';
  for (let e = el; e; e = e.parent) {
    const v = attr(e, key);
    if (v !== undefined) return v;
  }
  return prefix === 'xml' ? 'http://www.w3.org/XML/1998/namespace' : '';
}
const elements = (el) => el.children.filter((c) => typeof c === 'object');
const textOf = (el) => el.children.map((c) => (typeof c === 'string' ? c : textOf(c))).join('');
const el = (name, attrs = [], children = [], parent = null) => {
  const e = { name, attrs, children, parent };
  for (const c of children) if (typeof c === 'object') c.parent = e;
  return e;
};

// ---------------------------------------------------------------- dates

// Any date input -> 'YYYY-MM-DDThh:mm:ssZ' (UTC), or null if unparseable.
export function toW3cdtf(v) {
  let d;
  if (v instanceof Date) d = v;
  else {
    const s = String(v).trim();
    if (/^\d{4}$/.test(s)) d = new Date(`${s}-01-01T00:00:00Z`);
    else if (/^\d{4}-\d{2}$/.test(s)) d = new Date(`${s}-01T00:00:00Z`);
    else if (/^\d{4}-\d{2}-\d{2}$/.test(s)) d = new Date(`${s}T00:00:00Z`);
    else if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?$/.test(s)) d = new Date(`${s}Z`); // no zone: UTC
    else if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})$/i.test(s)) d = new Date(s);
    else return null;
  }
  if (!d || Number.isNaN(d.getTime())) return null;
  return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

// ---------------------------------------------------------------- package

function toBytes(b) {
  if (b instanceof Uint8Array) return b;
  if (b instanceof ArrayBuffer) return new Uint8Array(b);
  if (ArrayBuffer.isView(b)) return new Uint8Array(b.buffer, b.byteOffset, b.byteLength);
  throw new TypeError('expected bytes (Uint8Array or ArrayBuffer)');
}

function openPackage(bytes) {
  const b = toBytes(bytes);
  if (b.length >= 8 && b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) {
    throw new OfficeError('this is an OLE compound file: a password-protected Office file or an old .doc/.xls/.ppt, which metaset does not handle');
  }
  if (b.length < 4 || b[0] !== 0x50 || b[1] !== 0x4b) throw new OfficeError('not an Office Open XML file (not a ZIP archive)');
  const zip = readZip(b);
  const byName = new Map();
  for (const e of zip.entries) {
    const key = e.name.toLowerCase();
    if (!byName.has(key)) byName.set(key, []);
    byName.get(key).push(e);
  }
  const pkg = { bytes: b, zip, byName };
  pkg.get = (name) => byName.get(name.replace(/^\//, '').toLowerCase())?.[0] ?? null;
  pkg.text = (name) => {
    const e = pkg.get(name);
    return e ? decodeXmlBytes(e.read()) : null;
  };
  pkg.xml = (name) => {
    const t = pkg.text(name);
    return t == null ? null : parseXml(t);
  };
  if (!pkg.get('[Content_Types].xml')) throw new OfficeError('not an Office Open XML package ([Content_Types].xml is missing)');
  return pkg;
}

// Resolve a package-level relationship target to a part name.
function resolveTarget(target) {
  let t = target;
  try {
    t = decodeURIComponent(t);
  } catch {
    // keep as is
  }
  t = t.replace(/\\/g, '/');
  const parts = [];
  for (const seg of t.replace(/^\//, '').split('/')) {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

// The package relationships: [{ el, id, type, target, part }]
function packageRels(pkg) {
  const root = pkg.xml('_rels/.rels');
  if (!root) return { root: null, rels: [] };
  const rels = elements(root)
    .filter((e) => localName(e.name) === 'Relationship')
    .map((e) => ({
      el: e,
      id: attr(e, 'Id'),
      type: attr(e, 'Type') ?? '',
      target: attr(e, 'Target') ?? '',
      external: attr(e, 'TargetMode') === 'External',
    }));
  for (const r of rels) r.part = r.external ? null : resolveTarget(r.target);
  return { root, rels };
}

function findPropsPart(pkg, rels, which) {
  const rel = rels.find((r) => REL[which].includes(r.type) && !r.external);
  if (rel && pkg.get(rel.part)) return { name: pkg.get(rel.part).name, rel };
  const fallback = pkg.get(DEFAULT_PART[which]);
  return fallback ? { name: fallback.name, rel: rel ?? null } : { name: null, rel: rel ?? null };
}

function detectKind(pkg) {
  const ct = pkg.xml('[Content_Types].xml');
  const types = ct ? elements(ct).map((e) => attr(e, 'ContentType') ?? '') : [];
  const has = (re) => types.some((t) => re.test(t));
  if (has(/wordprocessingml\.(document|template)(\.main\+xml|\.macroEnabled)|ms-word\.(document|template)\.macroEnabled/i)) return 'docx';
  if (has(/spreadsheetml\.(sheet|template)\.main\+xml|ms-excel\.(sheet|template|addin)\.macroEnabled/i)) return 'xlsx';
  if (has(/presentationml\.(presentation|slideshow|template)\.main\+xml|ms-powerpoint\.(presentation|slideshow|template|addin)\.macroEnabled/i)) return 'pptx';
  if (pkg.get('word/document.xml')) return 'docx';
  if (pkg.get('xl/workbook.xml')) return 'xlsx';
  if (pkg.get('ppt/presentation.xml')) return 'pptx';
  return 'unknown';
}

// ---------------------------------------------------------------- reading parts

function readCore(root) {
  const core = Object.fromEntries(CORE_KEYS.map((k) => [k, null]));
  const raw = {};
  const warnings = [];
  if (!root) return { core, raw, warnings };
  for (const child of elements(root)) {
    const key = localName(child.name);
    if (!(key in CORE_PREFIX)) continue;
    const value = textOf(child).trim();
    raw[key] = value;
    if (CORE_DATES.has(key)) {
      const iso = value ? toW3cdtf(value) : null;
      if (value && !iso) warnings.push({ type: 'bad-date', message: `core.xml ${key} is not a valid date: ${value}`, field: key });
      core[key] = iso ?? (value || null);
    } else core[key] = value;
  }
  return { core, raw, warnings };
}

function readApp(root) {
  const app = {};
  if (!root) return app;
  for (const child of elements(root)) {
    if (elements(child).length) continue; // HeadingPairs, TitlesOfParts, HLinks, DigSig
    app[localName(child.name)] = textOf(child);
  }
  return app;
}

function readCustom(root) {
  const custom = {};
  if (!root) return custom;
  for (const prop of elements(root)) {
    if (localName(prop.name) !== 'property') continue;
    const name = attr(prop, 'name');
    if (name == null) continue;
    const v = elements(prop)[0];
    custom[name] = v ? textOf(v) : '';
  }
  return custom;
}

// ---------------------------------------------------------------- warnings

const uniq = (a) => [...new Set(a.filter((x) => x != null && x !== ''))];

function xmlParts(pkg, re) {
  return pkg.zip.entries.filter((e) => re.test(e.name) && /\.xml$/i.test(e.name));
}

function safeText(pkg, entry, warnings) {
  try {
    return decodeXmlBytes(entry.read());
  } catch (err) {
    warnings.push({ type: 'unreadable-part', message: `could not read ${entry.name}: ${err.message}`, parts: [entry.name] });
    return '';
  }
}

const attrValues = (text, re) => [...text.matchAll(re)].map((m) => unescapeXml(m[1]));

const TRACK_TAGS = 'ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge|customXmlInsRangeStart|customXmlDelRangeStart|customXmlMoveFromRangeStart|customXmlMoveToRangeStart|moveFromRangeStart|moveToRangeStart';
const TRACK_RE = new RegExp(`<\\w+:(?:${TRACK_TAGS})\\b[^>]*?\\s\\w+:author\\s*=\\s*"([^"]*)"`, 'g');
const COMMENT_AUTHOR_RE = /<\w+:comment\b[^>]*?\s\w+:author\s*=\s*"([^"]*)"/g;

function findPeople(pkg, kind) {
  const warnings = [];
  const add = (type, message, parts, names) => {
    if (parts.length) warnings.push({ type, message, parts: uniq(parts), names: uniq(names) });
  };

  // Word
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^word\/comments[^/]*\.xml$/i)) {
      const found = attrValues(safeText(pkg, e, warnings), COMMENT_AUTHOR_RE);
      if (found.length) {
        parts.push(e.name);
        names.push(...found);
      }
    }
    add('comment-authors', 'Comments name their authors; metaset does not change them.', parts, names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^word\/[^/]+\.xml$/i)) {
      const found = attrValues(safeText(pkg, e, warnings), TRACK_RE);
      if (found.length) {
        parts.push(e.name);
        names.push(...found);
      }
    }
    add('tracked-change-authors', 'Tracked changes name their authors; accept or reject them in the app first.', parts, names);
  }
  for (const e of xmlParts(pkg, /^word\/people\.xml$/i)) {
    const names = attrValues(safeText(pkg, e, warnings), /\s\w+:author\s*=\s*"([^"]*)"/g);
    add('people', 'word/people.xml lists the people who commented or edited, with their account IDs.', [e.name], names);
  }

  // Excel
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^xl\/comments[^/]*\.xml$/i)) {
      const t = safeText(pkg, e, warnings);
      const found = [...t.matchAll(/<(?:\w+:)?author>([^<]*)<\/(?:\w+:)?author>/g)].map((m) => unescapeXml(m[1]));
      parts.push(e.name);
      names.push(...found);
    }
    add('comment-authors', 'Cell comments (notes) name their authors; metaset does not change them.', parts, names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^xl\/persons\/[^/]+\.xml$/i)) {
      parts.push(e.name);
      names.push(...attrValues(safeText(pkg, e, warnings), /\sdisplayName\s*=\s*"([^"]*)"/g));
    }
    const threaded = xmlParts(pkg, /^xl\/threadedComments\//i).map((e) => e.name);
    add('people', 'The workbook lists the people in threaded comments (xl/persons).', [...parts, ...threaded], names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^xl\/revisions\//i)) {
      parts.push(e.name);
      names.push(...attrValues(safeText(pkg, e, warnings), /\s(?:userName|name)\s*=\s*"([^"]*)"/g));
    }
    add('tracked-change-authors', 'Shared-workbook revision history names the people who made changes.', parts, names);
  }

  // PowerPoint
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^ppt\/(commentAuthors|authors)\.xml$/i)) {
      parts.push(e.name);
      names.push(...attrValues(safeText(pkg, e, warnings), /<\w+:(?:cmAuthor|author)\b[^>]*?\sname\s*=\s*"([^"]*)"/g));
    }
    const comments = xmlParts(pkg, /^ppt\/comments\//i).map((e) => e.name);
    add('comment-authors', 'Slide comments name their authors; metaset does not change them.', [...parts, ...comments], names);
  }

  // Anything
  const embedded = pkg.zip.entries.filter((e) => /^(word|xl|ppt)\/embeddings\//i.test(e.name)).map((e) => e.name);
  if (embedded.length) warnings.push({ type: 'embedded-files', message: 'Embedded files carry their own metadata, which metaset does not change.', parts: embedded, names: [] });
  const thumbs = pkg.zip.entries.filter((e) => /^docProps\/thumbnail\./i.test(e.name)).map((e) => e.name);
  if (thumbs.length) warnings.push({ type: 'thumbnail', message: 'The package has a thumbnail picture of the first page.', parts: thumbs, names: [] });
  const customXml = pkg.zip.entries.filter((e) => /^customXml\/item\d*\.xml$/i.test(e.name)).map((e) => e.name);
  if (customXml.length) warnings.push({ type: 'custom-xml', message: 'customXml parts (SharePoint and other add-ins) can hold more properties.', parts: customXml, names: [] });
  void kind;
  return warnings;
}

// ---------------------------------------------------------------- public: read

/**
 * Read the metadata of a DOCX/XLSX/PPTX (and their template/macro variants).
 * Returns { kind, core, app, custom, hasCore, hasApp, hasCustom, parts, warnings }.
 */
export function readOfficeMetadata(bytes) {
  const pkg = openPackage(bytes);
  const { rels } = packageRels(pkg);
  const corePart = findPropsPart(pkg, rels, 'core');
  const appPart = findPropsPart(pkg, rels, 'app');
  const customPart = findPropsPart(pkg, rels, 'custom');
  const warnings = [];
  const load = (part) => {
    if (!part.name) return null;
    try {
      return pkg.xml(part.name);
    } catch (err) {
      warnings.push({ type: 'unreadable-part', message: `could not read ${part.name}: ${err.message}`, parts: [part.name] });
      return null;
    }
  };
  const { core, raw, warnings: coreWarnings } = readCore(load(corePart));
  warnings.push(...coreWarnings);
  const app = readApp(load(appPart));
  const custom = readCustom(load(customPart));
  const kind = detectKind(pkg);
  warnings.push(...findPeople(pkg, kind));
  return {
    kind,
    core,
    coreRaw: raw,
    app,
    custom,
    hasCore: corePart.name != null,
    hasApp: appPart.name != null,
    hasCustom: customPart.name != null,
    parts: { core: corePart.name, app: appPart.name, custom: customPart.name },
    warnings,
  };
}

// ---------------------------------------------------------------- public: write

const isRemove = (v) => v === null || v === '';
const has = (o, k) => o && Object.prototype.hasOwnProperty.call(o, k) && o[k] !== undefined;

function buildCore(current, changes, removeAll) {
  const values = {};
  if (!removeAll) for (const [key, v] of Object.entries(current)) if (v != null && v !== '') values[key] = v;
  for (const [key, v] of Object.entries(changes || {})) {
    if (v === undefined) continue;
    if (!(key in CORE_PREFIX)) throw new OfficeError(`core: unknown field ${key}`);
    if (isRemove(v)) delete values[key];
    else if (CORE_DATES.has(key)) {
      const iso = toW3cdtf(v);
      if (!iso) throw new OfficeError(`core.${key}: not a date: ${v}`);
      values[key] = iso;
    } else values[key] = cleanText(v);
  }
  const children = [];
  for (const [key, prefix] of CORE_FIELDS) {
    if (!(key in values)) continue;
    let v = String(values[key]);
    const attrs = [];
    if (CORE_DATES.has(key)) {
      v = toW3cdtf(v) ?? v;
      if (key !== 'lastPrinted') attrs.push(['xsi:type', 'dcterms:W3CDTF']);
    }
    children.push(el(`${prefix}:${key}`, attrs, [v]));
  }
  return el(
    'cp:coreProperties',
    [
      ['xmlns:cp', NS.cp],
      ['xmlns:dc', NS.dc],
      ['xmlns:dcterms', NS.dcterms],
      ['xmlns:dcmitype', NS.dcmitype],
      ['xmlns:xsi', NS.xsi],
    ],
    children,
  );
}

function newAppRoot() {
  return el('Properties', [['xmlns', NS.ep], ['xmlns:vt', NS.vt]], []);
}

function editApp(root, changes, removeAll) {
  const prefix = prefixOf(root.name);
  const q = (n) => (prefix ? `${prefix}:${n}` : n);
  const find = (key) => elements(root).filter((c) => localName(c.name) === key && [NS.ep, NS.epStrict].includes(nsOf(c)));
  const drop = (key) => {
    root.children = root.children.filter((c) => !(typeof c === 'object' && find(key).includes(c)));
  };
  if (removeAll) for (const key of APP_PERSONAL) drop(key);
  for (const [key, v] of Object.entries(changes || {})) {
    if (v === undefined) continue;
    if (!/^[A-Za-z][A-Za-z0-9]*$/.test(key)) throw new OfficeError(`app: bad field name ${key}`);
    if (isRemove(v)) {
      drop(key);
      continue;
    }
    const existing = find(key);
    if (existing.some((c) => elements(c).length)) throw new OfficeError(`app.${key} is a structured field and cannot be set as text`);
    drop(key);
    const node = el(q(key), [], [cleanText(v)], root);
    root.children.push(node);
  }
  // No leftover whitespace-only text between elements.
  root.children = root.children.filter((c) => typeof c === 'object' || c.trim());
  return root;
}

function newCustomRoot() {
  return el('Properties', [['xmlns', NS.custom], ['xmlns:vt', NS.vt]], []);
}

const FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';

function editCustom(root, changes) {
  const props = () => elements(root).filter((c) => localName(c.name) === 'property');
  const rootPrefix = prefixOf(root.name);
  let vtPrefix = 'vt';
  const vtDecl = root.attrs.find(([k, v]) => k.startsWith('xmlns:') && (v === NS.vt || v === NS.vtStrict));
  if (vtDecl) vtPrefix = vtDecl[0].slice(6);
  else if (attr(root, 'xmlns:vt') === undefined) root.attrs.push(['xmlns:vt', NS.vt]);
  for (const [name, v] of Object.entries(changes || {})) {
    if (v === undefined) continue;
    const matches = props().filter((p) => attr(p, 'name') === name);
    if (isRemove(v)) {
      root.children = root.children.filter((c) => !matches.includes(c));
      continue;
    }
    const text = cleanText(v);
    if (matches.length) {
      const p = matches[0];
      root.children = root.children.filter((c) => !matches.slice(1).includes(c));
      const typed = elements(p)[0];
      const typeName = typed ? localName(typed.name) : 'lpwstr';
      const keepType = ['lpwstr', 'lpstr', 'bstr', 'i4', 'i8', 'int', 'r8', 'r4', 'bool', 'filetime', 'decimal'].includes(typeName);
      const t = keepType && typed ? typed.name : `${vtPrefix}:lpwstr`;
      p.children = [el(t, [], [typeName === 'filetime' && keepType ? (toW3cdtf(text) ?? text) : text], p)];
    } else {
      const pids = props().map((p) => parseInt(attr(p, 'pid'), 10)).filter((x) => x >= 2);
      const pid = String(pids.length ? Math.max(...pids) + 1 : 2);
      const q = rootPrefix ? `${rootPrefix}:property` : 'property';
      const p = el(q, [['fmtid', FMTID], ['pid', pid], ['name', cleanText(name)]], [], root);
      p.children = [el(`${vtPrefix}:lpwstr`, [], [text], p)];
      root.children.push(p);
    }
  }
  root.children = root.children.filter((c) => typeof c === 'object' || c.trim());
  return root;
}

function nextRelId(rels) {
  const ids = new Set(rels.map((r) => r.id));
  let n = rels.length + 1;
  while (ids.has(`rId${n}`)) n++;
  return `rId${n}`;
}

/**
 * Write a new copy of the package with changed metadata.
 *
 * changes = {
 *   core:   { title, creator, created: Date|ISO, ... },   // string sets, null/'' removes
 *   app:    { Application, AppVersion, Company, ... },
 *   custom: { 'My Property': 'value' },
 * }
 * options = { removeAll }   // start core, app personal fields and custom.xml empty
 */
export function writeOfficeMetadata(bytes, changes = {}, options = {}) {
  const removeAll = !!(options.removeAll ?? changes.removeAll);
  const pkg = openPackage(bytes);
  const { root: relsRoot, rels } = packageRels(pkg);
  const parts = {
    core: findPropsPart(pkg, rels, 'core'),
    app: findPropsPart(pkg, rels, 'app'),
    custom: findPropsPart(pkg, rels, 'custom'),
  };
  const touches = (o) => o && Object.values(o).some((v) => v !== undefined);

  const replaced = new Map(); // lower-case part name -> bytes
  const removed = new Set(); // lower-case part names
  const added = []; // { name, data }
  let ctRoot = null;
  let relsChanged = false;
  let ctChanged = false;
  const ct = () => (ctRoot ??= pkg.xml('[Content_Types].xml'));
  const ensureRelsRoot = () => relsRoot ?? el('Relationships', [['xmlns', NS.rels]], []);
  let relsTree = relsRoot;

  const linkPart = (which, name) => {
    relsTree = relsTree ?? ensureRelsRoot();
    const existing = elements(relsTree).find((r) => REL[which].includes(attr(r, 'Type')) && attr(r, 'TargetMode') !== 'External');
    if (existing) {
      if (resolveTarget(attr(existing, 'Target') ?? '').toLowerCase() !== name.toLowerCase()) {
        setAttr(existing, 'Target', name);
        relsChanged = true;
      }
    } else {
      const all = elements(relsTree).map((r) => ({ id: attr(r, 'Id') }));
      relsTree.children.push(el('Relationship', [['Id', nextRelId(all)], ['Type', REL[which][0]], ['Target', name]], [], relsTree));
      relsChanged = true;
    }
    const root = ct();
    const partName = `/${name}`.toLowerCase();
    const override = elements(root).find((o) => localName(o.name) === 'Override' && (attr(o, 'PartName') ?? '').toLowerCase() === partName);
    if (!override) {
      root.children.push(el('Override', [['PartName', `/${name}`], ['ContentType', CONTENT_TYPE[which]]], [], root));
      ctChanged = true;
    } else if (attr(override, 'ContentType') !== CONTENT_TYPE[which]) {
      setAttr(override, 'ContentType', CONTENT_TYPE[which]);
      ctChanged = true;
    }
  };

  const unlinkPart = (which, name) => {
    if (relsTree) {
      const n = relsTree.children.length;
      relsTree.children = relsTree.children.filter(
        (r) => typeof r !== 'object' || !(REL[which].includes(attr(r, 'Type')) || (name && resolveTarget(attr(r, 'Target') ?? '').toLowerCase() === name.toLowerCase())),
      );
      if (relsTree.children.length !== n) relsChanged = true;
    }
    if (name) {
      const root = ct();
      const n = root.children.length;
      root.children = root.children.filter((o) => typeof o !== 'object' || (attr(o, 'PartName') ?? '').toLowerCase() !== `/${name}`.toLowerCase());
      if (root.children.length !== n) ctChanged = true;
      removed.add(name.toLowerCase());
      const slash = name.lastIndexOf('/');
      removed.add(`${name.slice(0, slash + 1)}_rels/${name.slice(slash + 1)}.rels`.toLowerCase());
    }
  };

  // core.xml
  if (removeAll || touches(changes.core)) {
    let current = {};
    if (parts.core.name) {
      try {
        current = readCore(pkg.xml(parts.core.name)).core;
      } catch {
        current = {}; // unreadable: start over
      }
    }
    const root = buildCore(current, changes.core, removeAll);
    const name = parts.core.name ?? DEFAULT_PART.core;
    if (parts.core.name || root.children.length) {
      replaced.set(name.toLowerCase(), toXmlBytes(root));
      if (!parts.core.name) added.push(name);
      linkPart('core', name);
    }
  }

  // app.xml
  if (removeAll || touches(changes.app)) {
    let root = null;
    if (parts.app.name) {
      try {
        root = pkg.xml(parts.app.name);
      } catch {
        root = null; // unreadable: start over
      }
    }
    const existed = !!parts.app.name;
    root = editApp(root ?? newAppRoot(), changes.app, removeAll);
    const name = parts.app.name ?? DEFAULT_PART.app;
    if (existed || elements(root).length) {
      replaced.set(name.toLowerCase(), toXmlBytes(root));
      if (!existed) added.push(name);
      linkPart('app', name);
    }
  }

  // custom.xml
  if (removeAll) {
    if (parts.custom.name || parts.custom.rel) unlinkPart('custom', parts.custom.name);
    if (touches(changes.custom)) {
      const root = editCustom(newCustomRoot(), Object.fromEntries(Object.entries(changes.custom).filter(([, v]) => !isRemove(v))));
      if (elements(root).length) {
        const name = DEFAULT_PART.custom;
        removed.delete(name.toLowerCase());
        replaced.set(name.toLowerCase(), toXmlBytes(root));
        if (!parts.custom.name) added.push(name);
        linkPart('custom', name);
      }
    }
  } else if (touches(changes.custom)) {
    let root = null;
    if (parts.custom.name) {
      try {
        root = pkg.xml(parts.custom.name);
      } catch {
        root = null;
      }
    }
    root = editCustom(root ?? newCustomRoot(), changes.custom);
    const name = parts.custom.name ?? DEFAULT_PART.custom;
    if (elements(root).length) {
      replaced.set(name.toLowerCase(), toXmlBytes(root));
      if (!parts.custom.name) added.push(name);
      linkPart('custom', name);
    } else if (parts.custom.name || parts.custom.rel) unlinkPart('custom', parts.custom.name);
  }

  if (relsChanged) replaced.set('_rels/.rels', toXmlBytes(relsTree));
  if (ctChanged) replaced.set('[content_types].xml', toXmlBytes(ctRoot));
  if (relsChanged && !relsRoot) added.push('_rels/.rels');

  // Assemble: [Content_Types].xml first, then the original order, new parts last.
  const items = [];
  const seen = new Set();
  const emit = (e) => {
    const key = e.name.toLowerCase();
    if (removed.has(key)) return;
    if (replaced.has(key)) {
      if (seen.has(key)) return; // duplicate names: only one survives, rewritten
      seen.add(key);
      items.push({ name: e.name, data: replaced.get(key), time: e.time, date: e.date });
      return;
    }
    items.push({ entry: e });
  };
  const ctEntries = pkg.byName.get('[content_types].xml');
  emit(ctEntries[0]);
  for (const e of pkg.zip.entries) if (e !== ctEntries[0]) emit(e);
  for (const name of added) {
    const key = name.toLowerCase();
    if (seen.has(key) || pkg.get(name)) continue;
    seen.add(key);
    items.push({ name, data: replaced.get(key) });
  }
  return writeZip(items, pkg.bytes);
}

/** The text of every XML part, for "is the old value still anywhere?" checks. */
export function packageTexts(bytes) {
  const pkg = openPackage(bytes);
  return pkg.zip.entries.map((e) => ({ name: e.name, text: decodeXmlBytes(e.read()) }));
}
