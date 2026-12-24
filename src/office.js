// Office Open XML (DOCX, XLSX, PPTX) metadata: docProps/core.xml,
// docProps/app.xml and docProps/custom.xml.
//
// Writing rebuilds the ZIP: every part metaset does not change is copied
// byte for byte; core.xml is written from scratch, app.xml and custom.xml are
// edited as XML trees and re-serialized, so none of the old docProps bytes
// survive. Places that still name people (comment authors, tracked changes,
// people.xml, ...) are reported as warnings. On request (opt-in options) the
// writer puts another name on comments and tracked changes, editing only
// those attributes in the parts that hold them, and drops the thumbnail.

import { readZip, writeZip, growthHint, DOS_EPOCH, ZipError, ZipLimitError } from './zip.js';
import { fileMetadata, stripFile, svgLinkKinds, pictureType, isBigTiff, isUnreadableTiff } from './image-meta.js';
import { LOCAL_TARGET, isLocalTarget, showTarget, pointsTo, linkKind, linkPoints, shortBook, shortTarget, shortenedTo, unpercent } from './local-paths.js';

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
  thumbnail: [
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail',
    'http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/thumbnail',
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

// Text back into the encoding `like` has: UTF-16 (LE or BE, with its BOM)
// stays UTF-16, anything else becomes UTF-8 (with the BOM if it had one).
export function encodeLike(like, text) {
  const le = like[0] === 0xff && like[1] === 0xfe;
  if (le || (like[0] === 0xfe && like[1] === 0xff)) {
    const out = new Uint8Array(2 + text.length * 2);
    out[0] = like[0];
    out[1] = like[1];
    for (let i = 0; i < text.length; i++) {
      const c = text.charCodeAt(i);
      out[2 + 2 * i + (le ? 0 : 1)] = c & 0xff;
      out[2 + 2 * i + (le ? 1 : 0)] = c >> 8;
    }
    return out;
  }
  const bom = like[0] === 0xef && like[1] === 0xbb && like[2] === 0xbf;
  return utf8.encode(bom ? `\ufeff${text}` : text);
}

export function decodeXmlBytes(bytes) {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  return utf8Decoder.decode(bytes).replace(/^﻿/, '');
}

const ENTITIES = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
export function unescapeXml(s) {
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, e) => {
    if (e[0] === '#') {
      const cp = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return cp <= 0x10ffff ? String.fromCodePoint(cp) : m;
    }
    return ENTITIES[e] ?? m;
  });
}
// A carriage return goes as &#13;: a reader turns a bare one into a line feed.
export const escText = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r/g, '&#13;');
const escAttr = (s) => escText(s).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
// XML 1.0 cannot carry most control characters at all.
export const cleanText = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '');

// Far beyond the props, relationships and content-types parts parsed into
// trees here; the walks over a tree are recursive, so depth needs a bound.
export const XML_MAX_DEPTH = 256;
export const XML_MAX_ELEMENTS = 1000000;

// Element: { name, attrs: [[name, value]], children: [Element | string], parent }
export function parseXml(text) {
  text = text.replace(/\r\n?/g, '\n'); // line ends as an XML reader sees them
  const root = { name: '#document', attrs: [], children: [], parent: null };
  let cur = root;
  let depth = 0;
  let count = 0;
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
      depth--;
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
      if (++count > XML_MAX_ELEMENTS) throw new OfficeError(`XML: more than ${XML_MAX_ELEMENTS} elements, far more than an Office metadata part holds.`);
      cur.children.push(el);
      if (!closed) {
        cur = el;
        if (++depth > XML_MAX_DEPTH) throw new OfficeError(`XML: elements are nested more than ${XML_MAX_DEPTH} levels deep, far more than an Office metadata part holds.`);
      }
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

// Where each element right under the root starts and ends in an XML text as
// it is: [{ name, start, end }], or null if the text cannot be followed.
function rootChildSpans(text) {
  const spans = [];
  const tagRe = /<([^\s/>]+)(?:\s*[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*(\/?)>/y;
  let depth = 0;
  let open = null;
  let i = 0;
  for (;;) {
    const lt = text.indexOf('<', i);
    if (lt < 0) return depth === 0 ? spans : null;
    let end;
    if (text.startsWith('<!--', lt)) end = text.indexOf('-->', lt + 4) + 3;
    else if (text.startsWith('<![CDATA[', lt)) end = text.indexOf(']]>', lt + 9) + 3;
    else if (text.startsWith('<?', lt)) end = text.indexOf('?>', lt + 2) + 2;
    else if (text[lt + 1] === '/') {
      end = text.indexOf('>', lt) + 1;
      if (end > 0 && --depth === 1) spans.push({ ...open, end });
    } else {
      tagRe.lastIndex = lt;
      const m = tagRe.exec(text);
      if (!m) return null;
      end = tagRe.lastIndex;
      if (depth === 1) open = { name: m[1], start: lt };
      if (m[2] && depth === 1) spans.push({ ...open, end });
      else if (!m[2]) depth++;
    }
    if (end <= lt) return null;
    i = end;
  }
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
    // Date() moves 29 February 2023 to 1 March and 24:00 to the next day;
    // such a date is not one the file holds.
    const [, mo = 1, day = 1, h = 0, mi = 0, sec = 0] = (/^\d{4}(?:-(\d{2})(?:-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?)?)?/.exec(s) ?? []).map((x) => (x === undefined ? undefined : +x));
    const days = new Date(Date.UTC(2000 + (+s.slice(0, 4) % 400), mo, 0)).getUTCDate();
    if (mo < 1 || mo > 12 || day < 1 || day > days || h > 23 || mi > 59 || sec > 59) return null;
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
  // Only a main part's type (".main+xml") says what the package is: an
  // embedded .docm in a workbook is listed as "ms-word.document.macroEnabled.12".
  const has = (re) => types.some((t) => re.test(t));
  if (has(/(?:wordprocessingml\.(document|template)|ms-word\.(document|template)\.macroEnabled\w*)\.main\+xml/i)) return 'docx';
  if (has(/(?:spreadsheetml\.(sheet|template)|ms-excel\.(sheet|template|addin)\.macroEnabled)\.main\+xml/i)) return 'xlsx';
  if (has(/(?:presentationml\.(presentation|slideshow|template)|ms-powerpoint\.(presentation|slideshow|template|addin)\.macroEnabled)\.main\+xml/i)) return 'pptx';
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
  // twins: a field written twice; only the last copy is shown.
  let twins = false;
  if (!root) return { core, raw, warnings, twins };
  for (const child of elements(root)) {
    const key = localName(child.name);
    if (!(key in CORE_PREFIX)) continue;
    if (key in raw) twins = true;
    const value = textOf(child).trim();
    raw[key] = value;
    if (CORE_DATES.has(key)) {
      const iso = value ? toW3cdtf(value) : null;
      if (value && !iso) warnings.push({ type: 'bad-date', message: `core.xml ${key} is not a valid date: ${value}`, field: key, value });
      core[key] = iso ?? (value || null);
    } else core[key] = value;
  }
  return { core, raw, warnings, twins };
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
// push(...list) passes every item as an argument, and a part with 200,000
// comment authors overflows the stack.
const pushAll = (to, list) => {
  for (const x of list) to.push(x);
};

// Several readers can read the same part (the main text, a chart, a header,
// the workbook), and each notes it when it can't: keep the first note for
// each part, in the order they came, and drop the rest.
function oneNotePerPart(warnings) {
  const seen = new Set();
  return warnings.filter((w) => {
    if (w.type !== 'unreadable-part') return true;
    const key = `${w.embedded ? '>' : ''}${(w.parts ?? []).join('\n')}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function xmlParts(pkg, re) {
  return pkg.zip.entries.filter((e) => re.test(e.name) && /\.xml$/i.test(e.name));
}

function safeText(pkg, entry, warnings) {
  try {
    return decodeXmlBytes(entry.read());
  } catch (err) {
    if (err instanceof ZipLimitError) throw err;
    warnings.push({ type: 'unreadable-part', message: `could not read ${entry.name}: ${err.message}`, parts: [entry.name] });
    return '';
  }
}

// A part the writer edits, as { src: its bytes, text }, or null when it
// can't be read: the writer then copies it as it is, as the unreadable-part
// note says. src: the part's bytes when an earlier step rewrote them.
function partText(e, src) {
  try {
    const bytes = src ?? e.read();
    return { src: bytes, text: decodeXmlBytes(bytes) };
  } catch (err) {
    if (err instanceof ZipLimitError) throw err;
    return null;
  }
}

// re captures a double-quoted value in group 1 or a single-quoted one in 2.
const attrValues = (text, re) => [...text.matchAll(re)].map((m) => unescapeXml(m[1] ?? m[2]));
// An attribute's value in either quotes, for attrValues.
const QUOTED = `(?:"([^"]*)"|'([^']*)')`;

const TRACK_TAGS = 'ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|tblPrExChange|trPrChange|tcPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge|customXmlInsRangeStart|customXmlDelRangeStart|customXmlMoveFromRangeStart|customXmlMoveToRangeStart|moveFromRangeStart|moveToRangeStart';
// Any prefix or none: a part can make the main namespace its default.
const TRACK_RE = new RegExp(`<(?:[\\w.-]+:)?(?:${TRACK_TAGS})\\b[^<>]*?\\s(?:[\\w.-]+:)?author\\s*=\\s*${QUOTED}`, 'g');
// Word's XML parts at any depth (word/glossary/document.xml too), but not
// the relationship parts.
const WORD_TEXT_PARTS = /^word\/(?![^/]*_rels\/)(?:[^/]+\/)*[^/]+\.xml$/i;
// Restrict Editing > Exceptions: <w:permStart w:id="1" w:ed="CONTOSO\jdoe"/>
// lets one person edit a range of a protected document (w:edGrp names a
// group, such as "everyone", not a person).
const PERM_ED_RE = new RegExp(`<(?:[\\w.-]+:)?permStart(?=[\\s/>])[^<>]*?\\s(?:[\\w.-]+:)?ed\\s*=\\s*${QUOTED}`, 'g');
const COMMENT_AUTHOR_RE = new RegExp(`<(?:[\\w.-]+:)?comment\\b[^<>]*?\\s(?:[\\w.-]+:)?author\\s*=\\s*${QUOTED}`, 'g');
// Word's comments and list of people, the main document's and the
// glossary's (word/glossary/comments.xml, people.xml): the building blocks
// of a template or cover page are a document of their own.
const WORD_COMMENTS = /^word\/(?:glossary\/)?comments[^/]*\.xml$/i;
const WORD_PEOPLE = /^word\/(?:glossary\/)?people\.xml$/i;
// PowerPoint's change history (ppt/changesInfos/changesInfo1.xml), written
// when a deck is edited in PowerPoint for the web or saved to OneDrive or
// SharePoint.
const CHANGES_PARTS = /^ppt\/changesInfos\/[^/]+\.xml$/i;
const CHANGES_REL = /\/relationships\/changesInfo$/i;
// Custom XML parts (customXml/item1.xml), where SharePoint and other
// add-ins keep their own data. Each has its properties (itemProps1.xml,
// whose ds:itemID content controls bind to) and a relationship part.
const CUSTOM_XML_ITEM = /^customXml\/item\d*\.xml$/i;
const DATA_BINDING_RE = /<(?:[\w.-]+:)?dataBinding(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const normId = (id) => String(id ?? '').replace(/[{}\s]/g, '').toLowerCase();
// Word's bibliography: the sources the document's citations point to, in a
// part whose root is b:Sources. The authors it names are document content.
const SOURCES_ROOT = /^\uFEFF?\s*(?:(?:<\?[\s\S]*?\?>|<!--[\s\S]*?-->)\s*)*<(?:[\w.-]+:)?Sources[\s/>]/;
const isSources = (text) => text != null && SOURCES_ROOT.test(text) && text.includes('schemas.openxmlformats.org/officeDocument/2006/bibliography');

// The custom XML parts, as [{ name, props, rels, bound, sources }]: props
// and rels are the names of its properties and relationship parts (or
// null), bound says whether the part stays with "Remove everything": Word
// content controls show its data (w:dataBinding with its ds:itemID as
// w:storeItemID), or it holds the sources of the citations (sources).
// Without it the controls lose their link to the data and the citations
// their sources. A binding that names no part, or a Word part metaset can't
// read, keeps every part.
function customXmlItems(pkg) {
  const items = pkg.zip.entries.filter((e) => CUSTOM_XML_ITEM.test(e.name)).map((e) => {
    const slash = e.name.lastIndexOf('/');
    const relsName = `${e.name.slice(0, slash + 1)}_rels/${e.name.slice(slash + 1)}.rels`;
    const relsEntry = pkg.get(relsName);
    let props = null;
    const relsText = relsEntry ? partText(relsEntry)?.text ?? '' : '';
    for (const tag of relsText.match(relationshipRe()) ?? []) {
      const a = relAttrs(tag);
      if (a.TargetMode !== 'External' && /\/customXmlProps$/i.test(a.Type ?? '') && a.Target) {
        props = resolveTarget(a.Target.startsWith('/') ? a.Target : `${e.name.slice(0, slash + 1)}${a.Target}`);
      }
    }
    props = props ?? e.name.replace(/item(\d*)\.xml$/i, 'itemProps$1.xml');
    const propsEntry = pkg.get(props);
    const id = propsEntry ? /\sds:itemID\s*=\s*["']([^"']*)["']|\s(?:[\w.-]+:)?itemID\s*=\s*["']([^"']*)["']/.exec(partText(propsEntry)?.text ?? '') : null;
    return { name: e.name, props: propsEntry ? propsEntry.name : null, rels: relsEntry ? relsEntry.name : null, id: id ? normId(id[1] ?? id[2]) : null, bound: false, sources: isSources(partText(e)?.text) };
  });
  if (!items.length) return items;
  let all = false;
  const ids = new Set();
  for (const e of xmlParts(pkg, WORD_TEXT_PARTS)) {
    const text = partText(e)?.text;
    if (text == null) {
      all = true;
      continue;
    }
    for (const tag of text.match(DATA_BINDING_RE) ?? []) {
      const store = relAttrs(tag).storeItemID;
      if (filled(store)) ids.add(normId(store));
      else all = true;
    }
  }
  for (const it of items) it.bound = all || it.sources || (it.id != null && ids.has(it.id));
  return items;
}

// Excel's shared-workbook revision history (xl/revisions): who saved each
// revision (header userName), the list of users (userInfo name) and who
// changed a comment (rcmt author). Other names there, such as a defined name
// (rdn name) or an added sheet (ris name), are not people.
const REVISION_WHO = { header: 'userName', userInfo: 'name', rcmt: 'author' };
const revisionTagRe = () => tagRe('header|userInfo|rcmt'); // tagRe is defined further down
const revisionLocal = (tag) => /^<(?:[\w.-]+:)?([\w.-]+)/.exec(tag)[1];
const revisionName = (tag) => relAttrs(tag)[REVISION_WHO[revisionLocal(tag)]];

// A shared workbook keeps a personal view (window size, filters, print
// settings) for each person who opened it: <customWorkbookView
// name="Jane Doe - Personal View" guid=... personalView="1"/> in
// xl/workbook.xml, with a <customSheetView guid=...> of the same guid in each
// sheet. Excel puts the person's name before the last " - "; the rest is the
// words "Personal View" in Excel's language. Other custom views are named by
// whoever made them ("Print setup"): not people.
const personalViewRe = () => tagRe('customWorkbookView'); // tagRe is defined further down
const isPersonalView = (a) => /^(?:1|true)$/i.test(a.personalView ?? '') && filled(a.name);
const personalViewPerson = (name) => {
  const i = name.lastIndexOf(' - ');
  return i > 0 ? name.slice(0, i) : name;
};
// The view's name with `who` in place of the person.
const personalViewRenamed = (name, who) => {
  const i = name.lastIndexOf(' - ');
  return i > 0 ? who + name.slice(i) : who;
};

// A sheet's notes: Excel writes xl/comments1.xml, openpyxl (and so pandas
// and many Python reports) xl/comments/comment1.xml.
const XL_COMMENTS = /^xl\/comments(?:[^/]*|\/[^/]+)\.xml$/i;

function findPeople(pkg, kind, depth = 0) {
  const warnings = [];
  const add = (type, message, parts, names) => {
    if (parts.length) warnings.push({ type, message, parts: uniq(parts), names: uniq(names) });
  };

  // Word
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, WORD_COMMENTS)) {
      const found = attrValues(safeText(pkg, e, warnings), COMMENT_AUTHOR_RE);
      if (found.length) {
        parts.push(e.name);
        pushAll(names, found);
      }
    }
    add('comment-authors', 'Comments name their authors; metaset changes them only when asked to.', parts, names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, WORD_TEXT_PARTS)) {
      const found = attrValues(safeText(pkg, e, warnings), TRACK_RE);
      if (found.length) {
        parts.push(e.name);
        pushAll(names, found);
      }
    }
    add('tracked-change-authors', 'Tracked changes name their authors; metaset can put another name on them, but it does not accept or reject them.', parts, names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, WORD_PEOPLE)) {
      parts.push(e.name);
      pushAll(names, attrValues(safeText(pkg, e, warnings), new RegExp(`\\s(?:[\\w.-]+:)?author\\s*=\\s*${QUOTED}`, 'g')));
    }
    add('people', 'word/people.xml lists the people who commented or edited, with their account IDs.', parts, names);
  }
  {
    // Restrict Editing exceptions: the people who may edit a range of a
    // protected document (w:permStart w:ed, an account or e-mail address).
    // A part that can't be read is already named by the tracked changes.
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, WORD_TEXT_PARTS)) {
      const t = partText(e)?.text ?? '';
      const found = t.includes('permStart') ? attrValues(t, PERM_ED_RE).filter(filled) : [];
      if (found.length) {
        parts.push(e.name);
        pushAll(names, found);
      }
    }
    add('people', 'Word lets the people it names edit parts of the document when editing is restricted.', parts, names);
  }

  // Excel
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, XL_COMMENTS)) {
      const t = safeText(pkg, e, warnings);
      // "tc={GUID}" is not a name: it links a note to its threaded comment,
      // whose author is in xl/persons (listed below).
      const found = [...t.matchAll(/<(?:[\w.-]+:)?author>([^<]*)<\/(?:[\w.-]+:)?author>/g)].map((m) => unescapeXml(m[1])).filter((n) => !/^tc=/.test(n));
      parts.push(e.name);
      pushAll(names, found);
    }
    add('comment-authors', 'Cell comments (notes) name their authors; metaset changes them only when asked to.', parts, names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^xl\/persons\/[^/]+\.xml$/i)) {
      parts.push(e.name);
      pushAll(names, attrValues(safeText(pkg, e, warnings), new RegExp(`\\sdisplayName\\s*=\\s*${QUOTED}`, 'g')));
    }
    const threaded = xmlParts(pkg, /^xl\/threadedComments\//i).map((e) => e.name);
    add('people', 'The workbook lists the people in threaded comments (xl/persons).', [...parts, ...threaded], names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^xl\/revisions\//i)) {
      parts.push(e.name);
      for (const tag of safeText(pkg, e, warnings).match(revisionTagRe()) ?? []) names.push(revisionName(tag));
    }
    add('tracked-change-authors', 'Shared-workbook revision history names the people who made changes.', parts, names);
  }
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, WORKBOOK_PARTS)) {
      const t = safeText(pkg, e, warnings);
      if (!t.includes('customWorkbookView')) continue;
      const found = (t.match(personalViewRe()) ?? []).map(relAttrs).filter(isPersonalView).map((a) => personalViewPerson(a.name));
      if (!found.length) continue;
      parts.push(e.name);
      pushAll(names, found);
    }
    add('people', 'A shared workbook keeps a personal view for each person who opened it, named after them.', parts, names);
  }

  // PowerPoint
  {
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, /^ppt\/(commentAuthors|authors)\.xml$/i)) {
      parts.push(e.name);
      pushAll(names, attrValues(safeText(pkg, e, warnings), new RegExp(`<(?:[\\w.-]+:)?(?:cmAuthor|author)\\b[^<>]*?\\sname\\s*=\\s*${QUOTED}`, 'g')));
    }
    const comments = xmlParts(pkg, /^ppt\/comments\//i).map((e) => e.name);
    add('comment-authors', 'Slide comments name their authors; metaset changes them only when asked to.', [...parts, ...comments], names);
  }
  {
    // The change history PowerPoint keeps for a deck edited online or
    // together: each change names its author and account ID.
    const parts = [];
    const names = [];
    for (const e of xmlParts(pkg, CHANGES_PARTS)) {
      parts.push(e.name);
      pushAll(names, attrValues(safeText(pkg, e, warnings), new RegExp(`<(?:[\\w.-]+:)?chgData\\b[^<>]*?\\sname\\s*=\\s*${QUOTED}`, 'g')).filter(filled));
    }
    add('change-history', 'PowerPoint keeps a history of who changed which slides, with their account IDs; Remove everything leaves it out.', parts, names);
  }

  // Anything
  pushAll(warnings, embeddedWarnings(pkg, depth, warnings));
  const thumbs = pkg.zip.entries.filter((e) => /^docProps\/thumbnail\./i.test(e.name)).map((e) => e.name);
  if (thumbs.length) warnings.push({ type: 'thumbnail', message: 'The package has a thumbnail picture of the first page.', parts: thumbs, names: [] });
  const customXml = customXmlItems(pkg);
  if (customXml.length) {
    const bound = customXml.filter((it) => it.bound).map((it) => it.name);
    warnings.push({
      type: 'custom-xml',
      message: `customXml parts (SharePoint and other add-ins) can hold more properties; "Remove everything" leaves out those no content control shows, except the bibliography sources${bound.length ? ` (${bound.length} of ${customXml.length} stay)` : ''}.`,
      parts: customXml.map((it) => it.name),
      names: [],
      bound,
      sources: customXml.filter((it) => it.sources).map((it) => it.name),
    });
  }
  void kind;
  return warnings;
}

// ---------------------------------------------------------------- embedded documents, local links

// Documents inside documents (the spreadsheet behind a chart, an embedded
// slide deck) are cleaned two levels deep: the outer file's embeddings and
// theirs. Deeper ones are copied as they are and reported.
export const EMBED_DEPTH = 2;
const EMBED_PARTS = /^(?:word|xl|ppt)\/embeddings\//i;
// How many embedded documents, and parts of each, a note about their
// unreadable parts lists.
const EMBED_LIST = 3;
// What else makes the copy clean an embedded document, and the option that
// keeps each as it is (see embeddedNeedsCleaning).
const KEEP_OPTIONS = [['image-camera-data', 'keepImageMeta'], ['saved-folder', 'keepSavedFolder'], ['reserved-by', 'keepReservedBy'], ['refreshed-by', 'keepRefreshedBy'], ['printer', 'keepPrinter']];
const RELS_PARTS = /(?:^|\/)_rels\/[^/]*\.rels$/i;
const relationshipRe = () => tagRe('Relationship'); // tagRe is defined further down
const isOle = (d) => d.length >= 8 && d[0] === 0xd0 && d[1] === 0xcf && d[2] === 0x11 && d[3] === 0xe0;
const isZipData = (d) => d.length >= 4 && d[0] === 0x50 && d[1] === 0x4b;
const filled = (v) => v != null && v !== '';
// The name "Remove everything" puts on the comments and tracked changes of
// an embedded document, as Word does when it removes personal information.
// It names no one, so the notes don't list it.
const NO_NAME = 'Author';
const realNames = (names) => (names ?? []).filter((n) => filled(n) && n !== NO_NAME);
const PEOPLE_KINDS = ['comment-authors', 'tracked-change-authors', 'people'];

// Anything in docProps that can name a person, a company or a date, or
// Word's copy of a title in app.xml (stale when core.xml has no title).
const hasProps = (m) => Object.values(m.core).some(filled) || APP_PERSONAL.some((k) => filled(m.app[k])) || Object.keys(m.custom).length > 0 || (m.titleCopies ?? []).length > 0;

// Does an embedded package (its readOfficeMetadata result) need rewriting?
// people: the names in its comments, tracked changes and list of people go
// too, and its custom XML parts and change history (with "Remove everything").
function embeddedNeedsCleaning(m, { keepImageMeta, shorten, removeThumbnail, keepSavedFolder, keepReservedBy, keepRefreshedBy, keepPrinter, people }) {
  return hasProps(m) || m.warnings.some((w) => (w.type === 'embedded-documents' && (w.count > 0 || (people && w.keptNames?.length)))
    || (people && PEOPLE_KINDS.includes(w.type) && realNames(w.names).length)
    || (people && (w.type === 'custom-xml' || w.type === 'embedded-custom-xml') && w.parts.length > (w.bound?.length ?? 0))
    || (people && w.type === 'change-history')
    || (w.type === 'image-camera-data' && !keepImageMeta)
    || (w.type === 'saved-folder' && !keepSavedFolder)
    || (w.type === 'reserved-by' && !keepReservedBy)
    || (w.type === 'refreshed-by' && !keepRefreshedBy)
    || (w.type === 'printer' && !keepPrinter)
    || ((w.type === 'local-file-links' || w.type === 'connection-logins') && shorten)
    || (w.type === 'thumbnail' && removeThumbnail));
}

const relAttrs = (tag) => {
  const out = {};
  for (const m of tag.matchAll(ATTR_RE)) out[m[3]] = unescapeXml(m[5] ?? m[6]);
  return out;
};

// A Word mail merge keeps its data source in word/settings.xml as text too:
// <w:connectString> and the ODSO copy <w:udl> ("...;Data Source=C:\Users\
// jdoe\Documents\list.xlsx;..."), and <w:query> ("SELECT * FROM C:\...\
// list.docx" for a Word or text list). A path there runs to the next ; ` or
// quote, or to the end of the value. A drive as Cygwin mounts it
// (/cygdrive/c/...) counts, but not after a word or a dot, as in a web
// address (example.com/cygdrive/...).
const MERGE_PARTS = /^word\/settings\.xml$/i;
const mergeTagRe = () => tagRe('connectString|query|udl'); // tagRe is defined further down
// The connection string and its ODSO copy can also keep who signed in, as
// an Excel data connection does (see connLogins); the query is SQL.
const MERGE_CONN_RE = /^<(?:[\w.-]+:)?(?:connectString|udl)[\s/>]/;
const MERGE_PATH = /(?<![\w.])(?:file:\/*)?(?:[A-Za-z]:[\\/]|\\\\|\/(?:Users|home|Volumes|private|mnt|media|tmp|var|cygdrive\/[A-Za-z])\/)[^;`"'<>|\r\n]*/g;
// Document variables (<w:docVars><w:docVar w:name w:val>, also in
// settings.xml) are shown by no dialog, only to macros and DOCVARIABLE
// fields; templates and document management systems keep paths there (the
// folder a document was filed in, the template it came from). A path there
// is found and shortened as in a mail merge's connection string.
const docVarRe = () => tagRe('docVar'); // tagRe is defined further down
const mergePaths = (v) => (v.match(MERGE_PATH) ?? []).map((p) => p.trimEnd()).filter(Boolean);
const shortenMergePaths = (v) => v.replace(MERGE_PATH, (p) => {
  const t = p.trimEnd();
  return t ? shortTarget(t) + p.slice(t.length) : p;
});

// An Excel data import keeps its source in xl/connections.xml as text, not
// as a relationship: textPr sourceFile (From Text/CSV), the odcFile and
// sourceFile of a connection (an .odc data source), webPr url (a web query
// on a file), the dbPr connection string and command ("...;Data
// Source=C:\Users\jdoe\Documents\Orders.accdb;...") and the olapPr
// localConnection, the offline cube file (.cub) an OLAP PivotTable falls back
// on. The first three are a path as a whole, the others hold paths among
// other text. A Power Query connection ("Data Source=$Workbook$") names no file.
// A table imported in the Power Pivot window keeps its connection string in
// the x15 extension alone: x15:oledbPr or x15:dataFeedPr connection.
const CONN_PARTS = /^xl\/connections\.xml$/i;
const connStartRe = () => tagRe('connection|dbPr|olapPr|textPr|webPr|oledbPr|dataFeedPr'); // tagRe is defined further down
// Those start tags and the end tags of connections, in document order.
const connTagRe = () => new RegExp(`${connStartRe().source}|</(?:[\\w.-]+:)?connection\\s*>`, 'g');
const CONN_PATH_ATTRS = new Set(['sourceFile', 'odcFile', 'url']);
const CONN_TEXT_ATTRS = new Set(['connection', 'command', 'localConnection']);
const connPaths = (k, v) => {
  if (CONN_PATH_ATTRS.has(k)) return v && isLocalTarget(v) ? [v] : [];
  return CONN_TEXT_ATTRS.has(k) ? mergePaths(v) : [];
};
const shortenConnPaths = (k, v) => {
  if (CONN_PATH_ATTRS.has(k)) return v && isLocalTarget(v) ? shortTarget(v) : v;
  return CONN_TEXT_ATTRS.has(k) ? shortenMergePaths(v) : v;
};

// A connection string can also keep who connected and from where: the
// computer's name (Workstation ID=, WSID=), the user name (User ID=, UID=,
// User Name=) and, when "Save password" was ticked, the password itself
// (Password=, PWD=, an Access database's Jet OLEDB:Database Password=). An
// ODBC source reached through OLE DB has its own string inside Extended
// Properties="...". Keys are case-insensitive, with spaces around '=';
// values can be in single or double quotes (a doubled quote stands for one)
// or, for ODBC, in braces, and a ';' in them is part of the value. Access
// writes User ID=Admin into every connection: its built-in user, no one's name.
const CONN_LOGIN_ATTRS = new Set(['connection', 'localConnection']);
const LOGIN_KEYS = {
  'workstation id': 'computer', wsid: 'computer',
  'user id': 'user', uid: 'user', 'user name': 'user', user: 'user', username: 'user',
  password: 'password', pwd: 'password', 'jet oledb:database password': 'password',
};
// The key=value pairs of a connection string, in order, as { raw, key,
// value, inner, at }; joined with ';' the raws give the string back as it
// was. inner: where a quoted value's text starts and ends in raw; at: where
// the value starts in it.
function connPairs(s) {
  const out = [];
  let i = 0;
  for (;;) {
    const start = i;
    let key = '';
    let value = null;
    let inner = null;
    let at = null;
    while (i < s.length && s[i] !== ';') {
      if (s[i] === '=') {
        if (s[i + 1] !== '=') break;
        i++; // '==' is an '=' in the key
      }
      key += s[i++];
    }
    if (s[i] === '=') {
      i++;
      while (/\s/.test(s[i] ?? '')) i++;
      const close = { '"': '"', "'": "'", '{': '}' }[s[i]];
      const from = close ? ++i : i;
      at = from - start;
      if (close) {
        value = '';
        while (i < s.length) {
          if (s[i] === close) {
            if (s[i + 1] !== close) break;
            i++; // a doubled quote is one
          }
          value += s[i++];
        }
        inner = [from - start, i - start];
      }
      while (i < s.length && s[i] !== ';') i++;
      if (!close) value = s.slice(from, i).trim();
    }
    out.push({ raw: s.slice(start, i), key: key.trim().toLowerCase().replace(/\s+/g, ' '), value, inner, at });
    if (i >= s.length) return out;
    i++;
  }
}
const loginKind = (p) => {
  const kind = LOGIN_KEYS[p.key];
  return kind && p.value && !(kind === 'user' && /^admin$/i.test(p.value)) ? kind : null;
};
// An ODBC string inside a quoted Extended Properties="...". One that starts
// with an address with a sign-in is [address, rest]: the address up to the
// first ';' after its '@', and the ODBC pairs after that ';' (null if none),
// which can keep a user name or password of their own.
const innerConn = (p) => p.key === 'extended properties' && p.inner;
const innerUrl = (v) => {
  const m = CONN_URL_LOGIN.exec(v);
  if (!m) return null;
  const semi = v.indexOf(';', m[0].length);
  return semi < 0 ? [v, null] : [v.slice(0, semi), v.slice(semi + 1)];
};
// [{ kind, value }] for the logins a connection string keeps, an address
// with a sign-in as a value (Data Source=https://user:password@host/) too.
const connLogins = (s) => connPairs(s).flatMap((p) => {
  const kind = loginKind(p);
  if (kind) return [{ kind, value: p.value }];
  if (!innerConn(p)) return urlLogins(p.value ?? '', CONN_URL_LOGIN);
  const u = innerUrl(p.value);
  return u ? [...urlLogins(u[0], CONN_URL_LOGIN), ...(u[1] === null ? [] : connLogins(u[1]))] : connLogins(p.value);
});
const withoutInnerLogins = (v) => {
  const u = innerUrl(v);
  if (!u) return withoutConnLogins(v);
  const rest = u[1] === null ? null : withoutConnLogins(u[1]);
  const url = urlLogins(u[0], CONN_URL_LOGIN).length ? u[0].replace(CONN_URL_LOGIN, '$1') : u[0];
  return url + (rest === null || (rest === '' && u[1] !== '') ? '' : `;${rest}`);
};
// The string without those pairs, and without the user:password@ of an
// address; every other byte stays. A quote inside a quoted value, such as
// Extended Properties="...", is doubled again once its logins are out.
const withoutConnLogins = (s) => {
  const kept = connPairs(s).filter((p) => !loginKind(p)).map((p) => {
    const inner = innerConn(p) ? withoutInnerLogins(p.value)
      : urlLogins(p.value ?? '', CONN_URL_LOGIN).length ? p.value.replace(CONN_URL_LOGIN, '$1') : p.value;
    if (inner === p.value) return p.raw;
    if (!p.inner) return p.raw.slice(0, p.at) + inner + p.raw.slice(p.at + p.value.length);
    const close = { '"': '"', "'": "'", '{': '}' }[p.raw[p.inner[0] - 1]];
    return p.raw.slice(0, p.inner[0]) + inner.replaceAll(close, close + close) + p.raw.slice(p.inner[1]);
  });
  return kept.join(';');
};
// An address in sourceFile, odcFile or webPr url can keep a sign-in too, as
// https://user:password@host/ (or user@ alone): the part before the last '@'
// that comes ahead of the path. A scheme can have more than one part, as in
// jdbc:mysql://user:password@host/.
const URL_LOGIN = /^(\s*[A-Za-z][\w+.-]*(?::[A-Za-z][\w+.-]*)*:\/\/)([^/?#\\\s]*)@/;
// Inside a connection string a ';' followed by key= ends the address, as in
// jdbc:sqlserver://host:1433;user=jdoe@contoso.com;password=..., where the
// '@' belongs to a pair after it and the address keeps no sign-in.
const CONN_URL_LOGIN = /^(\s*[A-Za-z][\w+.-]*(?::[A-Za-z][\w+.-]*)*:\/\/)([^/?#\\\s;]*(?:;[^/?#\\\s;=]*)*)@/;
const decodeUserinfo = (s) => {
  try { return decodeURIComponent(s); } catch { return s; }
};
const urlLogins = (v, re = URL_LOGIN) => {
  const m = re.exec(v);
  if (!m) return [];
  const i = m[2].indexOf(':');
  const user = decodeUserinfo(i < 0 ? m[2] : m[2].slice(0, i));
  const password = i < 0 ? '' : m[2].slice(i + 1);
  return [user && { kind: 'user', value: user }, password && { kind: 'password', value: password }].filter(Boolean);
};
// The logins of a connection's attribute, and its value without them.
const connAttrLogins = (k, v) => (CONN_LOGIN_ATTRS.has(k) ? connLogins(v) : CONN_PATH_ATTRS.has(k) ? urlLogins(v) : []);
const withoutConnAttrLogins = (k, v) => {
  if (CONN_LOGIN_ATTRS.has(k)) return withoutConnLogins(v);
  return CONN_PATH_ATTRS.has(k) && urlLogins(v).length ? v.replace(URL_LOGIN, '$1') : v;
};

// A cell formula that links to another program's document by DDE, such as
// =WINWORD|'C:\Users\jdoe\Documents\Report.docx'!OLE_LINK1, keeps the
// document's path in an external link part as text, not as a relationship:
// <ddeLink ddeService="WINWORD" ddeTopic="C:\Users\jdoe\...\Report.docx">.
// Only a topic that is a path as a whole counts ("System" stays).
const DDE_PARTS = /^xl\/externalLinks\/[^/]+\.xml$/i;
const ddeTagRe = () => tagRe('ddeLink'); // tagRe is defined further down
const ddePath = (tag) => {
  const v = relAttrs(tag).ddeTopic;
  return v && isLocalTarget(v) ? v : null;
};
const shortenDdeLinks = (t) => (t.includes('ddeLink') ? t.replace(ddeTagRe(), (tag) => editTagAttrs(tag, (k, v) => (k === 'ddeTopic' && ddePath(tag) ? shortTarget(v, false) : undefined))) : t);

// Word and PowerPoint keep a copy of every hyperlink in docProps/app.xml,
// six variants per link (four numbers, the address and the place in it):
// <HLinks><vt:vector><vt:variant><vt:lpwstr>C:\Users\jdoe\...</vt:lpwstr>.
// A local address there is shortened with the link itself.
const APP_PARTS = /^docProps\/app\.xml$/i;
const HLINKS_RE = /<((?:[\w.-]+:)?)HLinks(?=[\s>])[^>]*>[\s\S]*?<\/\1HLinks\s*>/g;
const HLINK_TEXT_RE = /<((?:[\w.-]+:)?(?:lpwstr|lpstr|bstr))>([^<]*)<\/\1\s*>/g;
const hlinkPaths = (t) => {
  if (!t.includes('HLinks')) return [];
  const out = [];
  for (const [block] of t.matchAll(HLINKS_RE)) {
    for (const m of block.matchAll(HLINK_TEXT_RE)) {
      const v = unescapeXml(m[2]);
      if (v && isLocalTarget(v)) out.push(v);
    }
  }
  return out;
};
const shortenHLinks = (t) => (t.includes('HLinks') ? t.replace(HLINKS_RE, (block) => block.replace(HLINK_TEXT_RE, (m, tag, s) => {
  const v = unescapeXml(s);
  return v && isLocalTarget(v) ? `<${tag}>${escText(shortTarget(v))}</${tag}>` : m;
})) : t);

// A Word field that links to a file keeps the path in its field code, as
// text: INCLUDEPICTURE, INCLUDETEXT (INCLUDE), LINK (Paste Link from Excel),
// HYPERLINK, DDE / DDEAUTO, IMPORT and RD. A complex field's code is the text
// of the w:instrText runs between its begin and separate (or end) w:fldChar,
// often split over several runs; a simple field has it in w:fldSimple
// w:instr. Paths are written with every backslash doubled, in quotes or not.
const FIELD_PARTS = WORD_TEXT_PARTS;
const LINK_FIELD = /^(\s*(?:INCLUDEPICTURE|INCLUDETEXT|INCLUDE|LINK|HYPERLINK|DDEAUTO|DDE|IMPORT|RD)(?=\s))(.*)$/is;
const FIELD_ARG = /"([^"]*)"|(\S+)/g;
const fieldArgPath = (q, u) => {
  const v = q ?? u;
  if (u != null && /^\\[^\\]/.test(u)) return null; // a switch (\d, \* MERGEFORMAT)
  const p = v.replace(/\\\\/g, '\\');
  return p && isLocalTarget(p) ? p : null;
};
const fieldPaths = (instr) => {
  const m = LINK_FIELD.exec(instr);
  return m ? [...m[2].matchAll(FIELD_ARG)].map((a) => fieldArgPath(a[1], a[2])).filter(Boolean) : [];
};
const shortenField = (instr) => {
  const m = LINK_FIELD.exec(instr);
  if (!m) return instr;
  return m[1] + m[2].replace(FIELD_ARG, (s, q, u) => {
    const p = fieldArgPath(q, u);
    if (!p) return s;
    const short = shortTarget(p);
    return q != null ? `"${short}"` : short;
  });
};
// A field deleted while tracking changes keeps its code in w:delInstrText.
const FIELD_RUN_RE = /<(?:[\w.-]+:)?fldChar\b(?:[^<>"']|"[^"]*"|'[^']*')*?fldCharType\s*=\s*["'](begin|separate|end)["'](?:[^<>"']|"[^"]*"|'[^']*')*>|<((?:[\w.-]+:)?)(instrText|delInstrText)\b((?:[^<>"']|"[^"]*"|'[^']*')*?)(?:\/>|>([^<]*)<\/\2\3>)/g;
const HAS_FIELDS = /instrText|delInstrText|fldSimple/;
const fldSimpleRe = () => tagRe('fldSimple'); // tagRe is defined further down
// The complex fields of a part, as [{ code, runs }] for the code in
// w:instrText and [{ code, runs }] for the code in w:delInstrText, each run
// { index, length, prefix, name, attrs }. A field edited while tracking
// changes holds both: its code (w:instrText) and the parts taken out of it
// (w:delInstrText), which are no part of that code. Such a field's
// w:delInstrText entry also has `old`, the code before the edit (the
// w:instrText runs outside w:ins and the w:delInstrText runs, in order), as
// { code, live, spans }: live, the code after it; spans, run -> [start, end]
// of its text in old.code.
function complexFields(t) {
  return complexFieldRuns(t).flatMap((f) => {
    const out = ['instrText', 'delInstrText'].map((name) => {
      const runs = f.runs.filter((r) => r.name === name);
      return { code: runs.map((r) => r.code).join(''), runs };
    });
    const [live, deleted] = out;
    if (live.runs.length && deleted.runs.length) {
      const spans = new Map();
      let code = '';
      for (const r of f.runs) {
        if (r.name === 'instrText' && r.inserted) continue;
        spans.set(r, [code.length, code.length + r.code.length]);
        code += r.code;
      }
      deleted.old = { code, live: live.code, spans };
    }
    return out.filter((x) => x.runs.length);
  });
}
// [start, end] of each tracked insertion (w:ins) in a part.
const INS_RE = /<((?:[\w.-]+:)?)ins\b(?:[^<>"'/]|"[^"]*"|'[^']*'|\/(?!>))*>[\s\S]*?<\/\1ins\s*>/g;
const insertions = (t) => (t.includes('ins') ? [...t.matchAll(INS_RE)].map((m) => [m.index, m.index + m[0].length]) : []);
function complexFieldRuns(t) {
  const fields = [];
  const open = [];
  const ins = insertions(t);
  for (const m of t.matchAll(FIELD_RUN_RE)) {
    if (m[1] === 'begin') {
      const f = { runs: [], done: false };
      fields.push(f);
      open.push(f);
    } else if (m[1]) {
      const f = open.at(-1);
      if (f) f.done = true;
      if (m[1] === 'end') open.pop();
    } else {
      const f = open.at(-1);
      if (!f || f.done) continue;
      f.runs.push({ index: m.index, length: m[0].length, prefix: m[2], name: m[3], attrs: m[4], code: unescapeXml(m[5] ?? ''), inserted: ins.some(([a, b]) => m.index > a && m.index < b) });
    }
  }
  return fields;
}
// The folder part of each local path in a field code, as [start, end] in
// the code: the path up to its last \\, / or colon. A file name keeps no
// folder.
function fieldFolders(code) {
  const m = LINK_FIELD.exec(code);
  if (!m) return [];
  const out = [];
  for (const a of m[2].matchAll(FIELD_ARG)) {
    if (!fieldArgPath(a[1], a[2])) continue;
    const v = (a[1] ?? a[2]).split('#')[0];
    const start = m[1].length + a.index + (a[1] != null ? 1 : 0);
    const end = Math.max(v.lastIndexOf('\\'), v.lastIndexOf('/'), v.lastIndexOf(':')) + 1;
    if (end > 0) out.push([start, start + end]);
  }
  return out;
}
const folderOf = (p) => p.slice(0, Math.max(p.lastIndexOf('\\'), p.lastIndexOf('/'), p.lastIndexOf(':')) + 1).toLowerCase();
// The code an edited field had before, when one of its paths was in a
// folder the code it has now does not name.
const oldFolders = (old) => {
  const now = new Set(fieldPaths(old.live).map(folderOf));
  return fieldPaths(old.code).some((p) => !now.has(folderOf(p)));
};
// The field codes of a part, as text.
function fieldCodes(t) {
  if (!HAS_FIELDS.test(t)) return [];
  const out = complexFields(t).flatMap((f) => (f.old && oldFolders(f.old) ? [f.code, f.old.code] : [f.code]));
  for (const tag of t.match(fldSimpleRe()) ?? []) out.push(relAttrs(tag).instr ?? '');
  return out;
}
// The part with the local paths in its link fields shortened to the file
// name. A changed complex field gets its whole code in its first w:instrText
// run (w:delInstrText for a deleted one); the others stay, empty. The
// w:delInstrText runs of an edited field lose what was a folder in the
// code before the edit and keep the rest.
function shortenFieldCodes(t) {
  if (!HAS_FIELDS.test(t)) return t;
  const edits = [];
  const runText = (r, s) => {
    const attrs = /\sxml:space\s*=/.test(r.attrs) ? r.attrs : `${r.attrs} xml:space="preserve"`;
    return `<${r.prefix}${r.name}${attrs}>${escText(s)}</${r.prefix}${r.name}>`;
  };
  for (const f of complexFields(t)) {
    if (f.old) {
      const folders = fieldFolders(f.old.code);
      if (!folders.length) continue;
      for (const r of f.runs) {
        const [start] = f.old.spans.get(r);
        const kept = r.code.split('').filter((c, i) => !folders.some(([a, b]) => start + i >= a && start + i < b)).join('');
        if (kept !== r.code) edits.push({ ...r, text: runText(r, kept) });
      }
      continue;
    }
    const now = shortenField(f.code);
    if (now === f.code || !f.runs.length) continue;
    f.runs.forEach((r, i) => edits.push({ ...r, text: runText(r, i === 0 ? now : '') }));
  }
  let out = t;
  for (const e of edits.sort((a, b) => b.index - a.index)) out = out.slice(0, e.index) + e.text + out.slice(e.index + e.length);
  return out.replace(fldSimpleRe(), (tag) => editTagAttrs(tag, (k, v) => {
    if (k !== 'instr') return undefined;
    const s = shortenField(v);
    return s === v ? undefined : s;
  }));
}

// An Excel HYPERLINK formula keeps its address in the formula text, not as
// a relationship: <f>HYPERLINK("C:\Users\jdoe\Documents\Report.docx",
// "Report")</f> shows only "Report" in the cell. The same goes for a
// defined name (<definedName>) whose formula is a HYPERLINK. A string
// literal doubles its quotes. Only the address, the first argument, counts,
// when it is a local path as a whole, or the part in brackets of a place in
// another workbook, "[C:\Users\jdoe\Book2.xlsx]Sheet1!A1", which keeps its
// brackets and the place after them.
const FORMULA_PARTS = /^xl\/(?:workbook|(?:worksheets|macrosheets|dialogsheets)\/[^/]+)\.xml$/i;
const formulaRe = () => /<((?:[\w.-]+:)?)(f|definedName)(?=[\s>])((?:[^<>"']|"[^"]*"|'[^']*')*)>([^<]*)<\/\1\2\s*>/g;
const HYPERLINK_ARG = /((?<![\w.])HYPERLINK\(\s*)"((?:[^"]|"")*)"/gi;
const BOOK_PLACE = /^\[([^\]]*)\](.*)$/s;
const hyperlinkPath = (v) => {
  if (/[\r\n]/.test(v)) return null;
  const p = BOOK_PLACE.exec(v)?.[1] ?? v;
  return p && isLocalTarget(p) ? p : null;
};
const shortHyperlink = (v) => {
  const b = BOOK_PLACE.exec(v);
  return b ? `[${shortTarget(b[1], false)}]${b[2]}` : shortTarget(v);
};
// As { target, file }: file when it is the workbook of a place in
// brackets, shortened as a file with no '#' part.
const formulaPaths = (t) => {
  if (!/HYPERLINK/i.test(t)) return [];
  const out = [];
  for (const m of t.matchAll(formulaRe())) {
    for (const a of unescapeXml(m[4]).matchAll(HYPERLINK_ARG)) {
      const v = a[2].replace(/""/g, '"');
      const p = hyperlinkPath(v);
      if (p) out.push(BOOK_PLACE.test(v) ? { target: p, file: true } : { target: p });
    }
  }
  return out;
};
const shortenFormulas = (t) => (/HYPERLINK/i.test(t) ? t.replace(formulaRe(), (m, prefix, name, attrs, body) => {
  const f = unescapeXml(body);
  const now = f.replace(HYPERLINK_ARG, (s, head, q) => {
    const v = q.replace(/""/g, '"');
    return hyperlinkPath(v) ? `${head}"${shortHyperlink(v).replace(/"/g, '""')}"` : s;
  });
  return now === f ? m : `<${prefix}${name}${attrs}>${escText(now)}</${prefix}${name}>`;
}) : t);

// A chart that reads its data from another workbook keeps that workbook's
// path in its formulas: the series and title references (c:f, c15:f in a
// c15:datalabelsRange, c15:sqref in a c15:fullRef), as in
// 'C:\Users\jdoe\Documents\[Book.xlsx]Sheet1'!$A$1:$A$3, with '' for a
// quote in a name, and the pivot table it is drawn from (c:pivotSource's
// c:name), as in [C:\Users\jdoe\Book.xlsx]Sheet1!PivotTable1. Only a
// workbook with its folder counts: [1]Sheet1!A1 (a numbered external link)
// and [Book.xlsx]Sheet1!A1 stay. The copy keeps [Book.xlsx], the sheet and
// the range, and any quotes, so the formula still reads; a workbook that
// would shorten to "." keeps the last part of its path (shortBook). A name
// defined in the workbook has no brackets: 'C:\Users\jdoe\Book.xlsx'!MyName,
// or without quotes C:\Users\jdoe\Book.xlsx!MyName, becomes 'Book.xlsx'!MyName.
// The c:name may come after other elements of c:pivotSource. Office writes
// chart parts straight under charts/, never in a folder below it.
const CHART_PARTS = /^(?:xl|word|ppt)\/charts\/[^/]+\.xml$/i;
const chartFormulaRe = () => /<((?:[\w.-]+:)?)(f|sqref)(?=[\s>])((?:[^<>"']|"[^"]*"|'[^']*')*)>([^<]*)<\/\1\2\s*>/g;
const chartPivotRe = () => /(<(?:[\w.-]+:)?pivotSource(?=[\s>])(?:[^<>"']|"[^"]*"|'[^']*')*(?:\/>\s*|(?<!\/)>(?:(?!<\/?(?:[\w.-]+:)?pivotSource(?=[\s>/])|<(?:[\w.-]+:)?name(?=[\s>/]))[\s\S])*)<((?:[\w.-]+:)?)name(?=[\s>])(?:[^<>"']|"[^"]*"|'[^']*')*>)([^<]*)(<\/\2name\s*>)/g;
// A quoted name, a workbook in brackets, or a workbook path without quotes
// (a drive, a share or file:), which counts only before the ! of a defined
// name. The path takes its whole run of characters, so a run with no ! after
// it is passed over once, not again from each place inside it.
const CHART_REF = /'((?:[^']|'')*)'|\[([^[\]]*)\]|(?<![^\s(,;=+\-*/^&<>{}])((?:[A-Za-z]:[\\/]|\\\\|file:)[^\s'"![\](),;{}]*)/gi;
const BOOK_IN_REF = /^(.*)\[([^[\]]+)\]([^[\]]*)$/s;
// Each workbook path in a formula, as { path, start, end, now }: now is
// the text in place of start..end in the copy.
const chartRefs = (f) => {
  if (!/[[!]/.test(f) || /[\r\n]/.test(f)) return [];
  const out = [];
  for (const m of f.matchAll(CHART_REF)) {
    if (m[3] != null) {
      if (f[m.index + m[0].length] === '!' && isLocalTarget(m[3])) out.push({ path: m[3], start: m.index, end: m.index + m[0].length, now: `'${shortBook(m[3]).replace(/'/g, "''")}'` });
    } else if (m[1] != null) {
      const name = m[1].replace(/''/g, "'");
      const b = BOOK_IN_REF.exec(name);
      if (!b) {
        // A workbook path alone, before the ! of a name it defines.
        if (f[m.index + m[0].length] === '!' && !/[[\]]/.test(name) && /[\\/:]/.test(name) && isLocalTarget(name)) {
          out.push({ path: name, start: m.index, end: m.index + m[0].length, now: `'${shortBook(name).replace(/'/g, "''")}'` });
        }
        continue;
      }
      const path = b[1] + b[2];
      if (!(b[1] || /[\\/:]/.test(b[2])) || !isLocalTarget(path)) continue;
      out.push({ path, start: m.index, end: m.index + m[0].length, now: `'${`[${shortBook(path)}]${b[3]}`.replace(/'/g, "''")}'` });
    } else if (/[\\/:]/.test(m[2]) && isLocalTarget(m[2])) {
      out.push({ path: m[2], start: m.index, end: m.index + m[0].length, now: `[${shortBook(m[2])}]` });
    }
  }
  return out;
};
// One pass and one join: a formula can hold a hundred thousand paths.
const shortChartRefs = (f) => {
  const refs = chartRefs(f);
  if (!refs.length) return f;
  const out = [];
  let at = 0;
  for (const r of refs) {
    out.push(f.slice(at, r.start), r.now);
    at = r.end;
  }
  out.push(f.slice(at));
  return out.join('');
};
const chartPaths = (t) => {
  if (!/[[!]/.test(t)) return [];
  const out = [];
  for (const m of t.matchAll(chartFormulaRe())) out.push(...chartRefs(unescapeXml(m[4])).map((r) => r.path));
  for (const m of t.matchAll(chartPivotRe())) out.push(...chartRefs(unescapeXml(m[3])).map((r) => r.path));
  return out;
};
const shortenChartPaths = (t) => {
  if (!/[[!]/.test(t)) return t;
  const edit = (body) => {
    const f = unescapeXml(body);
    const now = shortChartRefs(f);
    return now === f ? body : escText(now);
  };
  return t
    .replace(chartFormulaRe(), (m, prefix, name, attrs, body) => {
      const now = edit(body);
      return now === body ? m : `<${prefix}${name}${attrs}>${now}</${prefix}${name}>`;
    })
    .replace(chartPivotRe(), (m, head, prefix, body, tail) => {
      const now = edit(body);
      return now === body ? m : `${head}${now}${tail}`;
    });
};

// A picture can keep the path of the file it was inserted from in its own
// properties, where no app shows it unless someone opens the alt text: the
// name, description (alt text) or title of a DrawingML picture (wp:docPr,
// pic:cNvPr, p:cNvPr, xdr:cNvPr), the src, o:href and o:title of a VML
// picture (v:imagedata; Word writes o:href="file:///C:\Users\jdoe\AppData\
// Local\Temp\msohtmlclip1\01\clip_image001.png" for a pasted picture), and the
// alt, title or href of a v:shape. Office for Mac 2011 wrote classic Mac paths
// ("Macintosh HD:Users:jdoe:Desktop:photo.jpg"). Only a value that is a
// path as a whole counts, and alt text is ordinary text, so the test is
// stricter than for links: no line breaks, a file: URL needs its //, and a
// colon path needs a top folder such as Users.
const PICTURE_PARTS = /^(?:word\/|xl\/drawings\/|ppt\/)(?:[^/]+\/)*[^/]+\.(?:xml|vml)$/i;
const pictureTagRe = () => tagRe('docPr|cNvPr|imagedata|shape'); // tagRe is defined further down
const PICTURE_ATTRS = new Set(['name', 'descr', 'title', 'src', 'href', 'alt']);
const MAC_PICTURE_PATH = /^(?:file:\/\/(?:localhost)?\/*)?[^:\\/\r\n]+:(?:Users|Volumes|Shared|private):[^:\\/\r\n]+:[^\\/\r\n]*$/i;
const isPicturePath = (v) => !/[\r\n]/.test(v)
  && ((LOCAL_TARGET.test(v) && !/^file:(?!\/\/)/i.test(v)) || MAC_PICTURE_PATH.test(unpercent(v)));
const picturePaths = (t) => {
  if (!/docPr|cNvPr|imagedata|<(?:[\w.-]+:)?shape\b/.test(t)) return [];
  const out = [];
  for (const tag of t.match(pictureTagRe()) ?? []) {
    for (const [k, v] of Object.entries(relAttrs(tag))) if (PICTURE_ATTRS.has(k) && v && isPicturePath(v)) out.push(v);
  }
  return out;
};
const shortenPicturePaths = (t) => {
  if (!/docPr|cNvPr|imagedata|<(?:[\w.-]+:)?shape\b/.test(t)) return t;
  return t.replace(pictureTagRe(), (tag) => editTagAttrs(tag, (k, v) => (PICTURE_ATTRS.has(k) && v && isPicturePath(v) ? shortTarget(v, false) : undefined)));
};

// Each login once, the first of those with the same kind and value, in
// the order found. A lookup per kind, not a search of the list for each
// one: a long connection string can hold tens of thousands.
const onceEach = (found) => {
  const seen = new Map();
  return found.filter((l) => {
    const values = seen.get(l.kind) ?? seen.set(l.kind, new Set()).get(l.kind);
    if (values.has(l.value)) return false;
    values.add(l.value);
    return true;
  });
};

// [{ part, target }] for the local external links in the package's rels
// parts, the mail merge paths and document variables in word/settings.xml,
// the data sources in xl/connections.xml, the DDE links in xl/externalLinks,
// Excel HYPERLINK formulas, the workbooks chart formulas read, the link
// fields in Word's text parts and the paths pictures keep (with picture:
// true). A DDE topic, the workbook of a place in brackets and a chart's
// workbook have file: true (see linkKind). logins gets the computer and
// user names and saved passwords of each connection string there, as
// { part, found } (see connLogins).
function localLinks(pkg, warnings, logins = []) {
  const out = [];
  const macroRels = new Map(); // -> [part, 'vba' | 'sheet'], kept on pkg.macroRels
  for (const e of pkg.zip.entries) {
    if (APP_PARTS.test(e.name)) {
      // Copies of links the rels parts hold too: not counted twice in the note.
      for (const target of hlinkPaths(safeText(pkg, e, warnings))) out.push({ part: e.name, target, copy: true });
      continue;
    }
    const fields = FIELD_PARTS.test(e.name);
    // A workbook or worksheet (formulas) is no Word or picture part.
    const formulas = FORMULA_PARTS.test(e.name);
    const pictures = PICTURE_PARTS.test(e.name);
    const charts = CHART_PARTS.test(e.name);
    if (fields || formulas || pictures || charts) {
      const t = safeText(pkg, e, warnings);
      // A chart's workbook counts once in each chart, however many series read it.
      if (charts) for (const target of uniq(chartPaths(t))) out.push({ part: e.name, target, file: true, book: true });
      if (fields) {
        for (const c of fieldCodes(t)) {
          for (const target of fieldPaths(c)) out.push({ part: e.name, target });
        }
      }
      if (formulas) {
        for (const l of formulaPaths(t)) out.push({ part: e.name, ...l });
      } else if (fields || pictures) {
        // Word repeats a drawing in mc:Choice and mc:Fallback, and a picture often
        // keeps the same path in more than one property: each path counts once.
        for (const target of uniq(picturePaths(t))) out.push({ part: e.name, target, picture: true });
      }
    }
    if (CONN_PARTS.test(e.name)) {
      // The logins of one connection, in its attributes, its dbPr, olapPr or
      // webPr and the x15:connection of its extLst, count as one connection.
      let depth = 0;
      let found = [];
      const flush = () => {
        const once = onceEach(found);
        if (once.length) logins.push({ part: e.name, found: once });
        found = [];
      };
      for (const tag of safeText(pkg, e, warnings).match(connTagRe()) ?? []) {
        if (tag.startsWith('</')) {
          if (depth > 0 && --depth === 0) flush();
          continue;
        }
        const outer = depth === 0;
        if (/^<(?:[\w.-]+:)?connection(?=[\s/>])/.test(tag) && !tag.endsWith('/>')) depth++;
        for (const [k, v] of Object.entries(relAttrs(tag))) {
          // A password that looks like a path is no link, and never shown.
          for (const target of connPaths(k, withoutConnAttrLogins(k, v))) out.push({ part: e.name, target });
          found.push(...connAttrLogins(k, v));
        }
        if (outer && depth === 0) flush(); // an empty <connection/>, or a tag outside one
      }
      flush(); // a connection left open
      continue;
    }
    if (DDE_PARTS.test(e.name)) {
      for (const tag of safeText(pkg, e, warnings).match(ddeTagRe()) ?? []) {
        const target = ddePath(tag);
        if (target) out.push({ part: e.name, target, file: true });
      }
      continue;
    }
    if (MERGE_PARTS.test(e.name)) {
      const t = safeText(pkg, e, warnings);
      const tags = [
        ...(t.includes('mailMerge') ? t.match(mergeTagRe()) ?? [] : []),
        ...(t.includes('docVar') ? t.match(docVarRe()) ?? [] : []),
      ];
      const found = [];
      for (const tag of tags) {
        const v = relAttrs(tag).val ?? '';
        const conn = MERGE_CONN_RE.test(tag);
        for (const target of mergePaths(conn ? withoutConnLogins(v) : v)) out.push({ part: e.name, target });
        if (conn) found.push(...connLogins(v));
      }
      // Both copies of the string make one data source.
      const once = onceEach(found);
      if (once.length) logins.push({ part: e.name, found: once, merge: true });
      continue;
    }
    if (!RELS_PARTS.test(e.name)) continue;
    // A rels part describes the part beside its _rels folder.
    const dir = e.name.slice(0, e.name.search(/_rels\/[^/]*$/i));
    for (const tag of safeText(pkg, e, warnings).match(relationshipRe()) ?? []) {
      const a = relAttrs(tag);
      if (a.TargetMode === 'External') {
        if (a.Target && isLocalTarget(a.Target)) out.push({ part: e.name, target: a.Target });
        continue;
      }
      // The parts macros live in, for macroWarnings, from this same read.
      const kind = a.Target ? macroRelKind(tag, a.Type) : null;
      const key = kind && `${kind} ${dir}${a.Target}`; // each target resolved once
      if (kind && !macroRels.has(key)) macroRels.set(key, [internalPart(dir, a.Target), kind]);
    }
  }
  pkg.macroRels = macroRels;
  return out;
}

function embeddedWarnings(pkg, depth, warnings) {
  const out = [];
  const docs = [];
  const names = [];
  const keptDocs = [];
  const keptNames = [];
  let keptHistory = false; // a change history among them (PowerPoint's)
  const others = [];
  // Custom XML parts inside embedded documents: those content controls
  // show (bound) stay, the others go with "Remove everything".
  const xmlDocs = [];
  const xmlItems = [];
  const xmlBound = [];
  const xmlSources = [];
  const logins = [];
  // Embedded documents with parts they could not read: { file, parts (the
  // first EMBED_LIST), count }, and apart those whose only such parts are
  // their core or app properties, which the copy writes anew. unreadKeep:
  // the keep* options (besides keepEmbeddedMeta) that can stop the copy
  // from cleaning one of the latter, so a note can tell.
  const unread = [];
  const unreadProps = [];
  const unreadKeep = new Set();
  let unreadMore = 0;
  let unreadPropsMore = 0;
  // Embedded documents with macros: { file, parts (the note keeps the first
  // EMBED_LIST), count }, also those embedded in them; the copy keeps the macros, except
  // that Remove everything shortens the local links of macro sheets in a
  // sheet folder (shortened), as the macros note of the document says.
  // A package can hold one name twice: such a file is listed once, with the
  // parts of each copy (addMacroDoc).
  const macroDocs = [];
  const addMacroDoc = (f) => {
    const had = macroDocs.find((x) => x.file === f.file);
    if (!had) return macroDocs.push(f);
    had.parts = uniq([...had.parts, ...f.parts]);
    had.count = Math.max(had.count, f.count, had.parts.length);
  };
  let macroMore = 0;
  let macroSheets = 0;
  const macroShortened = [];
  const links = localLinks(pkg, warnings, logins).map((l) => ({ ...l, shown: showTarget(l.target) }));
  let ole = 0;
  for (const e of pkg.zip.entries) {
    if (!EMBED_PARTS.test(e.name) || e.name.endsWith('/')) continue; // not a folder entry
    // The first bytes say what it is; only Office packages are unpacked whole.
    const head = e.head(8);
    if (isOle(head)) {
      ole++;
      others.push(e.name);
      continue;
    }
    let m = null;
    if (isZipData(head) && depth < EMBED_DEPTH) {
      try {
        m = readOfficeMetadata(e.read(), { depth: depth + 1 });
      } catch (err) {
        if (err instanceof ZipLimitError) throw err;
        m = null; // not an Office package
      }
    }
    if (!m) {
      others.push(e.name);
      continue;
    }
    const w = Object.fromEntries(m.warnings.map((x) => [x.type, x]));
    // The copy cleans it as with "Remove everything" (see writeOfficeMetadata
    // and embeddedNeedsCleaning): always, or (keep) unless all these are set.
    const always = hasProps(m) || w['embedded-documents']?.count;
    const keep = always ? [] : KEEP_OPTIONS.filter(([type]) => w[type]).map(([, option]) => option);
    const cleaned = always || keep.length > 0;
    if (cleaned) {
      docs.push(e.name);
      names.push(m.core.creator, m.core.lastModifiedBy, ...(w['embedded-documents']?.names ?? []), ...(w['reserved-by']?.names ?? []), ...(w['refreshed-by']?.names ?? []));
    }
    // Names in the embedded document's comments, tracked changes and list of
    // people (and in documents embedded in it): only "Remove everything"
    // changes them, to "Author". It leaves a change history out.
    const inner = PEOPLE_KINDS.flatMap((t) => m.warnings.filter((x) => x.type === t).flatMap((x) => realNames(x.names)));
    inner.push(...realNames(w['change-history']?.names));
    inner.push(...(w['embedded-documents']?.keptNames ?? []));
    if (inner.length || w['change-history'] || w['embedded-documents']?.keptCount) {
      keptDocs.push(e.name);
      keptNames.push(...inner);
      if (w['change-history'] || w['embedded-documents']?.keptHistory) keptHistory = true;
    }
    for (const x of [w['custom-xml'], w['embedded-custom-xml']].filter(Boolean)) {
      xmlDocs.push(e.name, ...(x.docs ?? []).map((d) => `${e.name} > ${d}`));
      xmlItems.push(...x.parts.map((p) => `${e.name} > ${p}`));
      xmlBound.push(...(x.bound ?? []).map((p) => `${e.name} > ${p}`));
      xmlSources.push(...(x.sources ?? []).map((p) => `${e.name} > ${p}`));
    }
    for (const p of w['embedded-files']?.parts ?? []) others.push(`${e.name} > ${p}`);
    ole += w['embedded-files']?.ole ?? 0;
    for (const l of w['local-file-links']?.links ?? []) links.push({ ...l, part: `${e.name} > ${l.part}` });
    for (const l of w['connection-logins']?.logins ?? []) logins.push({ ...l, part: `${e.name} > ${l.part}`, embedded: true });
    if (w.macros) {
      addMacroDoc({ file: e.name, parts: w.macros.parts, count: w.macros.parts.length });
      macroSheets += w.macros.sheets?.length ?? 0;
      macroShortened.push(...(w.macros.shortened ?? []).map((p) => `${e.name} > ${p}`));
    }
    const deeperMacros = w['embedded-macros'];
    if (deeperMacros) {
      for (const f of deeperMacros.files) addMacroDoc({ ...f, file: `${e.name} > ${f.file}` });
      macroMore += deeperMacros.fileCount - deeperMacros.files.length;
      macroSheets += deeperMacros.sheets;
      macroShortened.push(...deeperMacros.shortened.map((p) => `${e.name} > ${p}`));
    }
    // Its broken parts (already once each), and those of documents embedded
    // in it. Core and app properties alone are written anew when it is cleaned.
    const own = m.warnings.filter((x) => x.type === 'unreadable-part' && !x.embedded);
    if (own.length) {
      const parts = uniq(own.flatMap((x) => x.parts ?? []));
      const f = { file: e.name, parts: parts.slice(0, EMBED_LIST), count: parts.length };
      if (cleaned && own.every((x) => x.props === 'core' || x.props === 'app')) {
        unreadProps.push(f);
        for (const k of keep) unreadKeep.add(k);
      } else unread.push(f);
    }
    // One deeper down is cleaned when this one is: this one then has an
    // embedded document to clean, so is cleaned whatever the options.
    const deeper = m.warnings.find((x) => x.type === 'unreadable-part' && x.embedded);
    if (deeper) {
      for (const f of deeper.files) unread.push({ ...f, file: `${e.name} > ${f.file}` });
      for (const f of deeper.propsFiles) unreadProps.push({ ...f, file: `${e.name} > ${f.file}` });
      for (const k of deeper.propsKeep ?? []) unreadKeep.add(k);
      unreadMore += deeper.fileCount - deeper.files.length;
      unreadPropsMore += deeper.propsFileCount - deeper.propsFiles.length;
    }
  }
  const kept = uniq(keptNames);
  if (docs.length || keptDocs.length) {
    const keptText = keptDocs.length
      ? `comments, tracked changes${keptHistory ? ', a list of people or a change history' : ' or a list of people'} in ${keptDocs.length === 1 ? '1 embedded document' : `${keptDocs.length} embedded documents`}${kept.length ? ` name ${kept.join(', ')}` : ''}; "Remove everything" puts "${NO_NAME}" in their place${keptHistory ? ' and leaves the change history out' : ''}, and other saves keep them.`
      : '';
    out.push({
      type: 'embedded-documents',
      message: docs.length
        ? `${docs.length === 1 ? '1 embedded document keeps its' : `${docs.length} embedded documents keep their`} own metadata, which can include an author, a company and dates (the spreadsheet behind a chart, for example); metaset leaves ${docs.length === 1 ? 'it' : 'them'} out of the new copy.${keptText ? ` Also, ${keptText}` : ''}`
        : keptText.replace(/^c/, 'C'),
      parts: uniq([...docs, ...keptDocs]),
      names: uniq(names),
      count: docs.length,
      ...(keptDocs.length ? { keptNames: kept, keptCount: keptDocs.length, ...(keptHistory ? { keptHistory: true } : {}) } : {}),
      ...(docs.length ? { dropped: true } : {}),
    });
  }
  if (xmlItems.length) {
    const docsWith = uniq(xmlDocs.filter((d) => xmlItems.some((p) => p.startsWith(`${d} > customXml/`))));
    out.push({
      type: 'embedded-custom-xml',
      message: `${xmlItems.length === 1 ? '1 customXml part in an embedded document' : `${xmlItems.length} customXml parts in embedded documents`} (SharePoint and other add-ins) can hold more properties; "Remove everything" leaves out those no content control shows, except the bibliography sources${!xmlBound.length ? '' : xmlItems.length === 1 ? ' (it stays)' : xmlBound.length === 1 ? ' (1 stays)' : ` (${xmlBound.length} stay)`}.`,
      parts: xmlItems,
      names: [],
      bound: xmlBound,
      sources: xmlSources,
      count: xmlItems.length - xmlBound.length,
      docs: docsWith,
    });
  }
  if (others.length) {
    out.push({
      type: 'embedded-files',
      message: `Embedded files carry their own metadata, which metaset does not change.${ole ? ` ${ole === 1 ? '1 is an OLE object' : `${ole} are OLE objects`} (.bin), which can name the original author.` : ''}`,
      parts: others,
      names: [],
      ole,
    });
  }
  if (links.length) {
    const targets = uniq(links.map((l) => l.shown)).sort();
    const shownElsewhere = new Set(links.filter((l) => !l.copy).map((l) => l.shown));
    const counted = links.filter((l) => !l.copy || !shownElsewhere.has(l.shown));
    const n = counted.length;
    const pictures = counted.filter((l) => l.picture).length;
    // What the links (not the pictures) point to: files, folders or both.
    const pointTo = uniq(counted.filter((l) => !l.picture).map(linkPoints)).sort();
    const what = [
      n > pictures && (n - pictures === 1 ? `1 link points to ${pointsTo(pointTo)}` : `${n - pictures} links point to ${pointsTo(pointTo, true)}`),
      pictures && `${pictures === 1 ? '1 picture keeps the path of the file it was' : `${pictures} pictures keep the paths of the files they were`} inserted from`,
    ].filter(Boolean).join(' and ');
    // What each link becomes: a file name, a folder's last part or ".".
    const shortTo = uniq(links.map(linkKind)).sort();
    out.push({
      type: 'local-file-links',
      message: `${what} on the computer this was made on (${targets.slice(0, 3).join(', ')}${targets.length > 3 ? ', ...' : ''}); "Remove everything" shortens ${n === 1 ? 'it' : 'them'} ${shortenedTo(shortTo)}.`,
      parts: uniq(links.map((l) => l.part)),
      names: [],
      count: n,
      pictures,
      targets,
      shortTo,
      pointTo,
      links,
    });
  }
  // The note names the computers and users and says that a password is
  // there, never what it is.
  if (logins.length) {
    const found = logins.flatMap((l) => l.found);
    const of = (kind) => uniq(found.filter((l) => l.kind === kind).map((l) => l.value));
    const computers = of('computer');
    const users = of('user');
    const passwords = found.filter((l) => l.kind === 'password').length;
    const count = logins.length;
    const embedded = logins.filter((l) => l.embedded).length;
    const mailMerge = !embedded && logins.every((l) => l.merge);
    const what = [
      computers.length && `the computer name (${computers.join(', ')})`,
      users.length && `the user name (${users.join(', ')})`,
      passwords && 'a saved password',
    ].filter(Boolean).join(', ');
    out.push({
      type: 'connection-logins',
      message: `${mailMerge ? 'The mail merge data source keeps' : count === 1 ? 'A data connection keeps' : `${count} data connections keep`} ${what}; "Remove everything" takes ${found.length > 1 ? 'them' : 'it'} out of the connection.`,
      parts: uniq(logins.map((l) => l.part)),
      names: [...computers, ...users],
      computers,
      users,
      passwords,
      count,
      mailMerge,
      embedded,
      // For the note of a file this one is embedded in; a password's value
      // stays out.
      logins: logins.map((l) => ({ ...l, found: l.found.map((f) => (f.kind === 'password' ? { kind: f.kind } : f)) })),
    });
  }
  // One note for all embedded documents with macros, naming the first few.
  if (macroDocs.length) {
    const files = macroDocs.slice(0, EMBED_LIST).map((f) => ({ ...f, parts: f.parts.slice(0, EMBED_LIST) }));
    const fileCount = macroDocs.length + macroMore;
    const listed = files.map((f) => `${f.file} (${f.parts.join(', ')}${f.count > f.parts.length ? ', ...' : ''})`);
    const where = macroShortened.length === macroSheets ? 'their macro sheets' : `${macroShortened.slice(0, EMBED_LIST).join(', ')}${macroShortened.length > EMBED_LIST ? ', ...' : ''}`;
    const links = macroShortened.length ? `, except that Remove everything shortens the paths of links to local files in ${where}, as in other sheets` : '';
    out.push({
      type: 'embedded-macros',
      message: `${fileCount === 1 ? '1 embedded document has' : `${fileCount} embedded documents have`} macros: ${listed.join('; ')}${fileCount > listed.length ? '; ...' : ''}; metaset keeps them${links}.`,
      parts: files.map((f) => f.file),
      names: [],
      files,
      fileCount,
      count: fileCount,
      sheets: macroSheets,
      shortened: macroShortened,
    });
  }
  // One note for all of them, naming the first few: a file can embed
  // hundreds of copies of a broken workbook.
  if (unread.length || unreadProps.length) {
    const files = unread.slice(0, EMBED_LIST);
    const propsFiles = unreadProps.slice(0, EMBED_LIST);
    const fileCount = unread.length + unreadMore;
    const propsFileCount = unreadProps.length + unreadPropsMore;
    const listed = [...files, ...propsFiles].map((f) => `${f.file} (${f.parts.join(', ')}${f.count > f.parts.length ? ', ...' : ''})`);
    out.push({
      type: 'unreadable-part',
      message: `could not read parts of ${fileCount + propsFileCount === 1 ? '1 embedded document' : `${fileCount + propsFileCount} embedded documents`}: ${listed.join('; ')}${fileCount + propsFileCount > listed.length ? '; ...' : ''}`,
      parts: [...files, ...propsFiles].map((f) => f.file),
      embedded: true,
      files,
      fileCount,
      propsFiles,
      propsFileCount,
      propsKeep: [...unreadKeep],
    });
  }
  return out;
}

// ---------------------------------------------------------------- pictures

// Pictures in the document (JPEG, PNG, JPEG 2000, WebP, GIF, TIFF, SVG by their bytes,
// whatever the name): word/media, xl/media, ppt/media, theme/media in .thmx, and deeper ones.
const MEDIA_PARTS = /(?:^|\/)media\/[^/]+$/i;

// Is a media part a picture? Its first bytes say so, without unpacking a
// video or sound file (which can be larger than the read limits allow).
const isPicture = (e) => pictureType(e.head(12)) !== null;

// EXIF, XMP, Photoshop data, comments and PNG text inside media parts.
// re: which parts hold pictures (OpenDocument keeps them in Pictures/).
export function mediaWarnings(pkg, re = MEDIA_PARTS) {
  const parts = [];
  const kinds = new Set();
  const big = [];
  const broken = [];
  const kept = []; // pictures whose data stays after cleaning (a JPEG 2000 one)
  const keptKinds = new Set();
  let linked = 0; // pictures with a link to a local file (SVG)
  let linkOnly = 0; // of those, the ones with nothing else
  const linkKinds = new Set(); // what their links become (shortKind)
  for (const e of pkg.zip.entries) {
    if (!re.test(e.name) || !isPicture(e)) continue;
    if (isBigTiff(e.head(12))) {
      big.push(e.name);
      continue;
    }
    let found;
    try {
      const data = e.read();
      found = fileMetadata(data);
      if (found.includes('local links')) for (const k of svgLinkKinds(data)) linkKinds.add(k);
      // A TIFF that does not walk reports nothing, but is not known to be clean.
      if (!found.length && isUnreadableTiff(data)) broken.push(e.name);
      // What cleaning leaves: a JPEG 2000 picture keeps metadata that sits
      // inside another box, and all of it when it has a fragment table.
      // One that loses its top-level boxes and keeps deeper ones is in both
      // notes: what goes still marks an embedded document for cleaning.
      if (found.length) {
        const out = stripFile(data);
        const left = out ? fileMetadata(out) : found;
        if (left.length) {
          kept.push(e.name);
          for (const k of left) keptKinds.add(k);
          if (!out) continue;
        }
      }
    } catch (err) {
      if (err instanceof ZipLimitError) throw err;
      continue; // unreadable: the writer copies it as it is
    }
    if (!found.length) continue;
    parts.push(e.name);
    for (const k of found) kinds.add(k);
    if (found.includes('local links')) {
      linked += 1;
      if (found.length === 1) linkOnly += 1;
    }
  }
  // A BigTIFF is copied as it is: metaset does not walk its 64-bit offsets.
  // So is a TIFF whose directories do not walk; Remove everything keeps it
  // too, as it keeps every other picture it can't read.
  const keptNotes = [];
  if (big.length) keptNotes.push({
    type: 'image-bigtiff',
    message: `${big.length === 1 ? '1 picture is a BigTIFF, which metaset does not clean; it is' : `${big.length} pictures are BigTIFFs, which metaset does not clean; they are`} copied as ${big.length === 1 ? 'it is' : 'they are'}, with any metadata inside, so check ${big.length === 1 ? 'it' : 'them'} in an image editor`,
    parts: big,
    names: [],
    count: big.length,
  });
  if (broken.length) keptNotes.push({
    type: 'image-unreadable-tiff',
    message: `${broken.length === 1 ? '1 TIFF picture could not be read, so any names or camera data in it were kept; check it' : `${broken.length} TIFF pictures could not be read, so any names or camera data in them were kept; check them`} in an image editor`,
    parts: broken,
    names: [],
    count: broken.length,
  });
  if (kept.length) keptNotes.push({
    type: 'image-kept-data',
    message: `${kept.length === 1 ? '1 picture keeps' : `${kept.length} pictures keep`} camera or editing data (${[...keptKinds].sort().join(', ')}) that metaset can't take out without rewriting the picture; ${kept.length === 1 ? 'it is' : 'they are'} copied with it, so check ${kept.length === 1 ? 'it' : 'them'} in an image editor`,
    parts: kept,
    names: [],
    count: kept.length,
    kinds: [...keptKinds].sort(),
  });
  if (!parts.length) return keptNotes;
  const list = [...kinds].sort();
  // A link to a local file (SVG) is no camera data, and it is shortened to
  // the file name (a folder's to its name or "."), not left out: it gets its
  // own sentence.
  const data = parts.length - linkOnly;
  const dataKinds = list.filter((k) => k !== 'local links');
  // What the links become: a file name, a folder's last part or ".".
  const shortTo = [...linkKinds].sort();
  const message = [
    data && `${data === 1 ? '1 picture carries' : `${data} pictures carry`} camera or editing data inside the picture file (${dataKinds.join(', ')}); metaset leaves it out of the new copy.`,
    linked && `${linked === 1 ? `1 picture links to ${pointsTo(shortTo)}` : `${linked} pictures link to ${pointsTo(shortTo, true)}`} on the computer ${linked === 1 ? 'it was' : 'they were'} made on; metaset shortens ${linked === 1 ? 'the link' : 'the links'} ${shortenedTo(shortTo)}${shortTo.includes('dot') ? ',' : ''} in the new copy.`,
  ].filter(Boolean).join(' ');
  return [{
    type: 'image-camera-data',
    message,
    parts: uniq(parts),
    names: [],
    count: parts.length,
    kinds: list,
    linked,
    linkOnly,
    shortTo,
    dropped: true,
  }, ...keptNotes];
}

// Pictures in parts matching `re` without their camera data, into
// `replaced` (name as `keyOf` gives it -> bytes: lower-case in Office, whose
// part names ignore case; OpenDocument passes the name itself); parts already
// in `removed` or `replaced` are skipped, and so are those that carry none or can't be read.
export function cleanPictures(pkg, re, removed, replaced, keyOf = (name) => name.toLowerCase()) {
  for (const e of pkg.zip.entries) {
    const key = keyOf(e.name);
    if (!re.test(e.name) || removed.has(key) || replaced.has(key) || !isPicture(e)) continue;
    let out = null;
    try {
      out = stripFile(e.read());
    } catch (err) {
      if (err instanceof ZipLimitError) throw err;
      out = null; // unreadable: copied as it is
    }
    if (out) replaced.set(key, out);
  }
}

// ---------------------------------------------------------------- the folder a workbook was saved in

// Excel (2013 and later, Windows and Mac) writes the folder it last saved
// the workbook in to xl/workbook.xml, as <x15ac:absPath url="C:\Users\jdoe\
// Documents\"/>, usually alone in an mc:AlternateContent. It names the
// author's account and folders, and Excel does not need it to open the file.
const WORKBOOK_PARTS = /^xl\/[^/]+\.xml$/i;
const ATTRS = '(?:[^<>"\']|"[^<"]*"|\'[^<\']*\')*';
const ABS_PATH = `<(?:[\\w.-]+:)?absPath(?=[\\s/>])${ATTRS}?(?:/>|>[^<]*</(?:[\\w.-]+:)?absPath\\s*>)`;
const absPathRe = () => new RegExp(ABS_PATH, 'g');
// An mc:AlternateContent that holds only the absPath, in one mc:Choice.
const absPathWrapperRe = () => new RegExp(`<((?:[\\w.-]+:)?)AlternateContent(?=[\\s/>])${ATTRS}>\\s*<\\1Choice(?=[\\s/>])${ATTRS}>\\s*${ABS_PATH}\\s*</\\1Choice\\s*>\\s*</\\1AlternateContent\\s*>`, 'g');

function savedFolderWarnings(pkg, warnings) {
  const parts = [];
  const folders = [];
  for (const e of xmlParts(pkg, WORKBOOK_PARTS)) {
    const t = safeText(pkg, e, warnings);
    if (!t.includes('absPath')) continue;
    const found = (t.match(absPathRe()) ?? []).map((tag) => relAttrs(tag).url).filter(filled);
    if (!found.length) continue;
    parts.push(e.name);
    pushAll(folders, found);
  }
  if (!parts.length) return [];
  const list = uniq(folders);
  return [{
    type: 'saved-folder',
    message: `The workbook names the folder it was last saved in (${list.join(', ')}); metaset leaves it out of the new copy.`,
    parts,
    names: [],
    folders: list,
    count: list.length,
    dropped: true,
  }];
}

// The workbook text without the absPath (and its wrapper), or null if it has none.
function withoutSavedFolder(text) {
  if (!text.includes('absPath')) return null;
  const out = text.replace(absPathWrapperRe(), '').replace(absPathRe(), '');
  return out === text ? null : out;
}

// ---------------------------------------------------------------- the name on a workbook's reservation

// "Password to modify" and "Read-only recommended" (Save As > General
// Options) make Excel write <fileSharing userName="Jane Doe" .../> to
// xl/workbook.xml: the name of whoever set them, which Excel shows as
// "reserved by" when the file is opened. The attribute is optional; the
// password and the recommendation work without it.
const fileSharingRe = () => tagRe('fileSharing');

function reservedByWarnings(pkg, warnings) {
  const parts = [];
  const names = [];
  for (const e of xmlParts(pkg, WORKBOOK_PARTS)) {
    const t = safeText(pkg, e, warnings);
    if (!t.includes('fileSharing')) continue;
    const found = (t.match(fileSharingRe()) ?? []).map((tag) => relAttrs(tag).userName).filter(filled);
    if (!found.length) continue;
    parts.push(e.name);
    pushAll(names, found);
  }
  if (!parts.length) return [];
  const list = uniq(names);
  return [{
    type: 'reserved-by',
    message: `The workbook names the person who set its password to modify or read-only recommendation (${list.join(', ')}); metaset leaves the name out of the new copy.`,
    parts,
    names: list,
    count: list.length,
    dropped: true,
  }];
}

// The workbook text without the fileSharing userName, or null if it has none.
function withoutReservedBy(text) {
  if (!text.includes('fileSharing')) return null;
  const out = text.replace(fileSharingRe(), (tag) => editTagAttrs(tag, (k) => (k === 'userName' ? null : undefined)));
  return out === text ? null : out;
}

// A pivot table's cache (xl/pivotCache/pivotCacheDefinition1.xml) names
// whoever refreshed it last: <pivotCacheDefinition refreshedBy="Jane Doe"
// .../>. The attribute is optional, and Excel writes it again at the next
// refresh; the cached data and the refresh date stay.
const PIVOT_PARTS = /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i;
const pivotCacheRe = () => tagRe('pivotCacheDefinition');

function refreshedByWarnings(pkg, warnings) {
  const parts = [];
  const names = [];
  for (const e of xmlParts(pkg, PIVOT_PARTS)) {
    const t = safeText(pkg, e, warnings);
    if (!t.includes('refreshedBy')) continue;
    const found = (t.match(pivotCacheRe()) ?? []).map((tag) => relAttrs(tag).refreshedBy).filter(filled);
    if (!found.length) continue;
    parts.push(e.name);
    pushAll(names, found);
  }
  if (!parts.length) return [];
  const list = uniq(names);
  return [{
    type: 'refreshed-by',
    message: `${parts.length === 1 ? 'A pivot table names' : `${parts.length} pivot tables name`} the person who last refreshed ${parts.length === 1 ? 'it' : 'them'} (${list.join(', ')}); metaset leaves the name out of the new copy.`,
    parts,
    names: list,
    count: parts.length,
    dropped: true,
  }];
}

// The pivot cache text without refreshedBy, or null if it has none.
function withoutRefreshedBy(text) {
  if (!text.includes('refreshedBy')) return null;
  const out = text.replace(pivotCacheRe(), (tag) => editTagAttrs(tag, (k) => (k === 'refreshedBy' ? null : undefined)));
  return out === text ? null : out;
}

// ---------------------------------------------------------------- the printer a sheet was set up for

// Excel and PowerPoint on Windows keep the print setup of each sheet or
// deck in xl/printerSettings/*.bin (ppt/printerSettings/*.bin): a Windows
// DEVMODE. It starts with the printer's name, 32 UTF-16 characters, often
// a network name such as \\PRINT01\Finance-3rd-floor, and after the public
// fields it can carry the driver's private data, where some drivers keep
// the user name for job accounting or secure print. The name and that data
// go; paper size, orientation, copies and the rest of the setup stay, and
// every reference to the part stays valid. Excel picks the printer anew
// when the name matches none it knows.
const PRINTER_PARTS = /^(?:xl|ppt|word)\/printerSettings\/[^/]+\.bin$/i;
const DM_NAME_BYTES = 64; // dmDeviceName, WCHAR[32]
const DM_MIN_SIZE = 72; // up to dmFields

// { name, size, extra } for a DEVMODEW, or null when the bytes are not one.
// Driver data cut off at the end counts as far as it goes.
function devmode(d) {
  if (d.length < DM_MIN_SIZE) return null;
  const size = d[68] | (d[69] << 8);
  const extra = Math.min(d[70] | (d[71] << 8), d.length - size);
  if (size < DM_MIN_SIZE || size > d.length) return null;
  let name = '';
  for (let i = 0; i < DM_NAME_BYTES; i += 2) {
    const c = d[i] | (d[i + 1] << 8);
    if (c === 0) break;
    if (c < 0x20 || (c >= 0xd800 && c <= 0xdfff)) return null; // not text: not a DEVMODE
    name += String.fromCharCode(c);
  }
  return { name, size, extra };
}

// The macros of an Office file: the VBA project of a macro-enabled file
// (word/vbaProject.bin, and the same in xl/ and ppt/), and the Excel 4.0
// macro sheets of a workbook (xl/macrosheets/). Their code and comments can
// name whoever wrote them, and they keep the folders of the files and
// templates they refer to. A part counts by that name, by the relationship
// that links it (from the main part, as Office writes it, or any other) or by
// its own content type in [Content_Types].xml, so a project at another name
// or folder counts too; each part is listed once. A Default content type
// counts for no part: Office gives every .bin the VBA type that way, OLE
// objects and print setups included. The copy keeps them as they are; a note
// says so, as for the macros of an OpenDocument file. The one change: a macro
// sheet in a sheet folder (FORMULA_PARTS) is a sheet, so Remove everything
// (shortenLocalLinks) shortens the local paths of its HYPERLINK formulas as
// in other sheets; the note says so only for those (shortened), not for one
// found elsewhere by its relationship or content type.
const VBA_PARTS = /^(?:word|xl|ppt)\/vbaProject\.bin$/i;
const MACRO_SHEET_PARTS = /^xl\/macrosheets\/[^/]+\.xml$/i;
const VBA_REL = /^http:\/\/schemas\.microsoft\.com\/office\/2006\/relationships\/vbaProject$/i;
const MACRO_SHEET_REL = /^http:\/\/schemas\.microsoft\.com\/office\/2006\/relationships\/xl(?:Intl)?Macrosheet$/i;
const VBA_TYPE = /^application\/vnd\.ms-office\.vbaProject$/i;
const MACRO_SHEET_TYPE = /^application\/vnd\.ms-excel\.(?:intl)?macrosheet\+xml$/i;

// 'vba', 'sheet' or null for a relationship's Type (or an Override's
// ContentType); the tag's own text is checked first, which is cheaper.
function macroRelKind(tag, type) {
  if (!/vbaProject|Macrosheet/i.test(tag) || !type) return null;
  if (VBA_REL.test(type) || VBA_TYPE.test(type)) return 'vba';
  if (MACRO_SHEET_REL.test(type) || MACRO_SHEET_TYPE.test(type)) return 'sheet';
  return null;
}

// The part an internal relationship target (or an Override's PartName)
// names: backslashes count as slashes, a #fragment or ?query is no part of
// the name, and a target without a leading / is relative to dir.
function internalPart(dir, target) {
  const t = target.replace(/\\/g, '/').replace(/[?#].*$/s, '');
  return resolveTarget(t.startsWith('/') ? t : `${dir}${t}`);
}

// Runs after localLinks (from findPeople), which keeps the macro
// relationships of the rels parts in pkg.macroRels, so no rels part is read twice.
function macroWarnings(pkg) {
  const found = new Map(); // lower-case part name -> 'vba' | 'sheet'
  const add = (name, kind) => {
    const e = pkg.get(name);
    if (e && !e.name.endsWith('/') && !found.has(e.name.toLowerCase())) found.set(e.name.toLowerCase(), kind);
  };
  for (const e of pkg.zip.entries) {
    if (VBA_PARTS.test(e.name)) add(e.name, 'vba');
    else if (MACRO_SHEET_PARTS.test(e.name)) add(e.name, 'sheet');
  }
  for (const [name, kind] of pkg.macroRels?.values() ?? []) add(name, kind);
  const ct = partText(pkg.get('[Content_Types].xml'))?.text ?? '';
  if (/vbaProject|macrosheet/i.test(ct)) {
    for (const tag of ct.match(tagRe('Override')) ?? []) {
      if (!/vbaProject|macrosheet/i.test(tag)) continue;
      const a = relAttrs(tag);
      const kind = macroRelKind(tag, a.ContentType);
      if (kind && a.PartName) add(internalPart('', a.PartName), kind);
    }
  }
  if (!found.size) return [];
  const parts = pkg.zip.entries.filter((e) => found.has(e.name.toLowerCase()) && pkg.get(e.name) === e).map((e) => e.name);
  const vba = parts.filter((p) => found.get(p.toLowerCase()) === 'vba');
  const sheets = parts.filter((p) => found.get(p.toLowerCase()) === 'sheet');
  const sheetText = sheets.length === 1 ? 'an Excel 4.0 macro sheet' : 'Excel 4.0 macro sheets';
  const what = vba.length && sheets.length ? `VBA and ${sheetText}` : vba.length ? 'VBA' : sheetText;
  const shortened = sheets.filter((p) => FORMULA_PARTS.test(p));
  const where = shortened.length === sheets.length ? 'macro sheets' : shortened.join(', ');
  const links = shortened.length ? `, except that Remove everything shortens the paths of links to local files in ${where}, as in other sheets` : '';
  return [{ type: 'macros', message: `The file has macros (${what}); metaset keeps them${links}.`, parts, vba, sheets, shortened, names: [], count: parts.length }];
}

function printerWarnings(pkg) {
  const parts = [];
  const printers = [];
  for (const e of pkg.zip.entries) {
    if (!PRINTER_PARTS.test(e.name)) continue;
    const dm = devmode(e.read());
    if (!dm || (!dm.name && !dm.extra)) continue;
    parts.push(e.name);
    printers.push(dm.name);
  }
  if (!parts.length) return [];
  const list = uniq(printers);
  return [{
    type: 'printer',
    message: `The print setup names the printer it was last set up for${list.length ? ` (${list.join(', ')})` : ''}; metaset leaves the printer's name and its driver's private data out of the new copy.`,
    parts,
    names: [],
    printers: list,
    count: parts.length,
    dropped: true,
  }];
}

// ---------------------------------------------------------------- the macOS text system's generator

// TextEdit, textutil and other apps that save Word files through the macOS
// text system add docProps/meta.xml, outside the content types, with
// <generator>CocoaOOXMLWriter/2685.7</generator>: the writer and its build,
// which can tell the macOS release. Word does not read it.
const COCOA_META = /^docProps\/meta\.xml$/i;
const generatorRe = () => /<((?:[\w.-]+:)?)generator(?=[\s>])[^>]*>([^<]*)<\/\1generator\s*>/g;

function generatorWarnings(pkg, warnings) {
  const parts = [];
  const found = [];
  for (const e of xmlParts(pkg, COCOA_META)) {
    const t = safeText(pkg, e, warnings);
    const names = [...t.matchAll(generatorRe())].map((m) => unescapeXml(m[2]).trim()).filter(filled);
    if (!names.length) continue;
    parts.push(e.name);
    pushAll(found, names);
  }
  if (!parts.length) return [];
  const list = uniq(found);
  return [{
    type: 'app-generator',
    message: `The file names the macOS text system that wrote it (${list.join(', ')}); metaset leaves it out when you remove everything or change Made with.`,
    parts,
    names: [],
    generators: list,
    count: list.length,
  }];
}

// The part's text without its generator elements, or null if it has none.
function withoutGenerator(text) {
  const out = text.replace(generatorRe(), '');
  return out === text ? null : out;
}

// The DEVMODE without the printer's name and the driver's private data, or
// null if it has neither (or is not a DEVMODE).
function withoutPrinter(d) {
  const dm = devmode(d);
  if (!dm || (!dm.name && !dm.extra)) return null;
  const out = d.slice(0, dm.size);
  out.fill(0, 0, DM_NAME_BYTES);
  out[70] = 0;
  out[71] = 0;
  return out;
}

// ---------------------------------------------------------------- public: read

/**
 * Read the metadata of a DOCX/XLSX/PPTX (and their template/macro variants).
 * Returns { kind, core, app, custom, hasCore, hasApp, hasCustom, parts, warnings }.
 * (depth: internal, how deep this package is embedded in another.)
 */
export function readOfficeMetadata(bytes, { depth = 0 } = {}) {
  const pkg = openPackage(bytes);
  const { rels } = packageRels(pkg);
  const corePart = findPropsPart(pkg, rels, 'core');
  const appPart = findPropsPart(pkg, rels, 'app');
  const customPart = findPropsPart(pkg, rels, 'custom');
  const warnings = [];
  const load = (part, props) => {
    if (!part.name) return null;
    try {
      return pkg.xml(part.name);
    } catch (err) {
      warnings.push({ type: 'unreadable-part', message: `could not read ${part.name}: ${err.message}`, parts: [part.name], props });
      return null;
    }
  };
  const { core, raw, warnings: coreWarnings } = readCore(load(corePart, 'core'));
  pushAll(warnings, coreWarnings);
  const appRoot = load(appPart, 'app');
  const app = readApp(appRoot);
  const custom = readCustom(load(customPart, 'custom'));
  const kind = detectKind(pkg);
  pushAll(warnings, findPeople(pkg, kind, depth));
  pushAll(warnings, mediaWarnings(pkg));
  pushAll(warnings, savedFolderWarnings(pkg, warnings));
  pushAll(warnings, reservedByWarnings(pkg, warnings));
  pushAll(warnings, refreshedByWarnings(pkg, warnings));
  pushAll(warnings, printerWarnings(pkg));
  pushAll(warnings, generatorWarnings(pkg, warnings));
  pushAll(warnings, macroWarnings(pkg));
  return {
    kind,
    core,
    coreRaw: raw,
    app,
    custom,
    titleCopies: kind === 'docx' ? titleCopies(appRoot) : [],
    hasCore: corePart.name != null,
    hasApp: appPart.name != null,
    hasCustom: customPart.name != null,
    parts: { core: corePart.name, app: appPart.name, custom: customPart.name },
    warnings: oneNotePerPart(warnings),
  };
}

// ---------------------------------------------------------------- names in content parts

// Start tags named one of `names` (any prefix); a '>' inside a quoted
// attribute value does not end the tag.
const tagRe = (names) => new RegExp(`<(?:[\\w.-]+:)?(?:${names})(?=[\\s/>])(?:[^<>"']|"[^<"]*"|'[^<']*')*>`, 'g');
const ATTR_RE = /(\s)((?:[\w.-]+:)?([\w.-]+))(\s*=\s*)(?:"([^"]*)"|'([^']*)')/g;

// The attributes of a start tag, edited: fn(localName, value) returns the new
// value, undefined to keep it, or null to drop the attribute.
function editTagAttrs(tag, fn) {
  return tag.replace(ATTR_RE, (m, sp, qname, local, eq, dq, sq) => {
    if (qname.startsWith('xmlns')) return m;
    const v = fn(local, unescapeXml(dq ?? sq));
    if (v === undefined) return m;
    return v === null ? '' : `${sp}${qname}${eq}"${escAttr(v)}"`;
  });
}

// Initials as Word and PowerPoint make them: the first letter of each word.
const initialsOf = (name) => name.split(/\s+/).filter(Boolean).map((w) => [...w][0]).join('').toUpperCase().slice(0, 9);

const TRACK_TAG_RE = tagRe(TRACK_TAGS);
const WORD_COMMENT_RE = tagRe('comment');

/**
 * Put `commentName` on comments and `trackName` on tracked changes in the
 * texts of the parts that hold them. edit(re, fn) applies fn(text) to every
 * part whose name matches re. Returns nothing; the caller collects the texts.
 */
//
// everyone: every name goes, also in Excel's shared-workbook revision
// history and in word/people.xml entries no comment or change names (for an
// embedded document, with "Remove everything").
function renamePeople(pkg, edit, { commentName, trackName, kind, everyone = false }) {
  const renamed = new Map(); // old name -> the new names it got (for people lists)
  const rename = (old, now) => {
    if (old) {
      if (!renamed.has(old)) renamed.set(old, []);
      if (!renamed.get(old).includes(now)) renamed.get(old).push(now);
    }
    return now;
  };
  if (commentName) {
    const initials = initialsOf(commentName);
    // Word: w:comment w:author / w:initials in comments.xml (commentsExtended,
    // commentsIds and commentsExtensible hold no names).
    edit(WORD_COMMENTS, (t) => t.replace(WORD_COMMENT_RE, (tag) => editTagAttrs(tag, (k, v) => {
      if (k === 'author') return rename(v, commentName);
      if (k === 'initials') return initials;
      return undefined;
    })));
    // Excel: <authors><author>; a note's text often starts with "Name:" in bold.
    edit(XL_COMMENTS, (t) => {
      const olds = [];
      t = t.replace(/(<(?:[\w.-]+:)?author>)([^<]*)(<\/(?:[\w.-]+:)?author>)/g, (m, a, v, b) => {
        const old = unescapeXml(v);
        if (/^tc=/.test(old)) return m; // links a note to its threaded comment
        olds.push(old);
        return `${a}${escText(rename(old, commentName))}${b}`;
      });
      return t.replace(/(<(?:[\w.-]+:)?t(?:\s[^<>]*)?>)([^<]*)(<\/(?:[\w.-]+:)?t>)/g, (m, a, v, b) => {
        const s = unescapeXml(v);
        return olds.some((o) => s === `${o}:`) ? `${a}${escText(`${commentName}:`)}${b}` : m;
      });
    });
    // Excel threaded comments: the people list.
    edit(/^xl\/persons\/[^/]+\.xml$/i, (t) => t.replace(tagRe('person'), (tag) => editTagAttrs(tag, (k, v) => {
      if (k === 'displayName') return rename(v, commentName);
      if (k === 'userId') return commentName;
      if (k === 'providerId') return 'None';
      return undefined;
    })));
    // PowerPoint: legacy comment authors and modern authors. PowerPoint 2013
    // and later keep a legacy author's account in a p15:presenceInfo inside
    // the cmAuthor; every author gets the new name, so every account goes.
    edit(/^ppt\/(commentAuthors|authors)\.xml$/i, (t) => t.replace(tagRe('cmAuthor|author|presenceInfo'), (tag) => editTagAttrs(tag, (k, v) => {
      if (k === 'name') return rename(v, commentName);
      if (k === 'initials') return initials;
      if (k === 'userId') return commentName;
      if (k === 'providerId') return 'None';
      return undefined;
    })));
  }
  if (trackName && kind !== 'xlsx' && kind !== 'pptx') {
    // Word: w:author on w:ins, w:del, w:rPrChange... The changes stay tracked.
    edit(WORD_TEXT_PARTS, (t) => t.replace(TRACK_TAG_RE, (tag) => editTagAttrs(tag, (k, v) => (k === 'author' ? rename(v, trackName) : undefined))));
  }
  if (trackName && everyone) {
    // Excel's shared-workbook revision history: who saved each revision
    // (header userName), the list of users (userInfo name) and who changed
    // a comment (rcmt author). Other names there (a defined name) stay.
    edit(/^xl\/revisions\/[^/]+\.xml$/i, (t) => t.replace(revisionTagRe(), (tag) => editTagAttrs(tag, (k) => (k === REVISION_WHO[revisionLocal(tag)] ? trackName : undefined))));
    // Its personal views: the person's part of each name. The views and
    // their guids stay, so every sheet's customSheetView still matches.
    edit(WORKBOOK_PARTS, (t) => (t.includes('customWorkbookView') ? t.replace(personalViewRe(), (tag) => (isPersonalView(relAttrs(tag))
      ? editTagAttrs(tag, (k, v) => (k === 'name' ? personalViewRenamed(v, trackName) : undefined))
      : tag)) : t));
    // Word's editing exceptions: the person each range names. The ranges
    // stay, so the document stays protected as it was.
    if (kind !== 'xlsx' && kind !== 'pptx') {
      edit(WORD_TEXT_PARTS, (t) => (t.includes('permStart') ? t.replace(tagRe('permStart'), (tag) => editTagAttrs(tag, (k, v) => (k === 'ed' && filled(v) ? trackName : undefined))) : t));
    }
  }
  // word/people.xml: the renamed people get the new name and lose their
  // account details (presenceInfo); two entries with the same name become one.
  if (renamed.size || (everyone && (commentName || trackName))) {
    edit(WORD_PEOPLE, (t) => {
      const seen = new Set();
      return t.replace(/<((?:[\w.-]+:)?)person(?=[\s/>])((?:[^<>"']|"[^<"]*"|'[^<']*')*?)(\/>|>((?:[^<]|<(?!\/?\1person[\s/>]))*?)<\/\1person>)/g, (m, prefix, attrs) => {
        const author = /\s(?:[\w.-]+:)?author\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(attrs);
        const old = author ? unescapeXml(author[1] ?? author[2]) : null;
        if (everyone && old != null && !renamed.has(old)) renamed.set(old, [commentName ?? trackName]);
        if (old == null || !renamed.has(old)) {
          if (old != null) seen.add(old);
          return m;
        }
        // One entry per new name (comments and tracked changes may differ).
        return renamed.get(old).filter((now) => !seen.has(now)).map((now) => {
          seen.add(now);
          return `<${prefix}person${editTagAttrs(attrs, (k) => (k === 'author' ? now : undefined))}/>`;
        }).join('');
      });
    });
  }
}

// ---------------------------------------------------------------- public: write

const isRemove = (v) => v === null || v === '';
const has = (o, k) => o && Object.prototype.hasOwnProperty.call(o, k) && o[k] !== undefined;

// Word writes dcterms:created and dcterms:modified with the seconds set to
// 00 (2026-11-27T09:57:00Z). dates = 'minute' writes them that way;
// anything else keeps the seconds.
export function styleW3cdtf(iso, dates) {
  return dates === 'minute' && /:\d{2}Z$/.test(iso) ? `${iso.slice(0, -3)}00Z` : iso;
}

function buildCore(current, changes, removeAll, dates) {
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
      if (key !== 'lastPrinted') {
        attrs.push(['xsi:type', 'dcterms:W3CDTF']);
        v = styleW3cdtf(v, dates);
      }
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

// order: the app's own order of app.xml fields (Excel's, for the Excel
// preset). A new field then goes before the first field that comes after it
// in that order, and a field not in the list just before AppVersion.
// Without an order a new field goes at the end.
function editApp(root, changes, removeAll, order = null) {
  const prefix = prefixOf(root.name);
  const q = (n) => (prefix ? `${prefix}:${n}` : n);
  // A plain field in any namespace too: the reader shows it by its name.
  const find = (key) => elements(root).filter((c) => localName(c.name) === key && ([NS.ep, NS.epStrict].includes(nsOf(c)) || !elements(c).length));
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
    // A whole number in Office's schema: Word calls the file damaged otherwise.
    if (key === 'TotalTime' && !fitsVt('int', String(v))) throw new OfficeError(`TotalTime: not a whole number: ${v}`);
    const existing = find(key);
    if (existing.some((c) => elements(c).length)) throw new OfficeError(`app.${key} is a structured field and cannot be set as text`);
    // An existing field keeps its place (so the file keeps its app's order);
    // a new one goes at the end.
    const node = el(q(key), [], [cleanText(v)], root);
    const at = existing.length ? root.children.indexOf(existing[0]) : -1;
    drop(key);
    if (at >= 0) root.children.splice(Math.min(at, root.children.length), 0, node);
    else if (order) {
      const rank = (name) => (order.includes(name) ? order.indexOf(name) : order.indexOf('AppVersion') - 0.5);
      const next = root.children.find((c) => typeof c === 'object' && rank(localName(c.name)) > rank(key));
      if (next) root.children.splice(root.children.indexOf(next), 0, node);
      else root.children.push(node);
    } else root.children.push(node);
  }
  // No leftover whitespace-only text between elements.
  root.children = root.children.filter((c) => typeof c === 'object' || c.trim());
  return root;
}

// Word (2007 and later, Windows and Mac) keeps a copy of the document title
// in app.xml, under the heading pair "Title" (in the app's language):
// <TitlesOfParts><vt:vector><vt:lpstr>The title</vt:lpstr>. The copy follows
// dc:title: entries equal to the old title get the new one, or are emptied
// as Word leaves them when there is no title. Returns whether any changed.
function retitleParts(root, oldTitle, newTitle) {
  let changed = false;
  for (const top of elements(root).filter((c) => localName(c.name) === 'TitlesOfParts')) {
    for (const vector of elements(top)) {
      for (const item of elements(vector)) {
        if (!['lpstr', 'lpwstr', 'bstr'].includes(localName(item.name)) || textOf(item).trim() !== oldTitle) continue;
        item.children = newTitle ? [newTitle] : [];
        changed = true;
      }
    }
  }
  return changed;
}

// The TitlesOfParts entries that Word's "Title" heading pair counts, as
// { items, start, count, n }, or null; n is the count the pair gives. HeadingPairs is a vector of (name,
// count) pairs, and each count says how many TitlesOfParts entries belong to
// that name, in order. Word names the Title pair in the app's language
// ("Titel" in German Word), so the pair is found by its name in any of those
// languages; when no pair has such a name, the first pair counts only if it
// holds one entry, as Word's Title pair does (a first pair of headings holds
// as many as the document has).
const PART_STRINGS = ['lpstr', 'lpwstr', 'bstr'];
const PART_COUNTS = ['i4', 'i2', 'i1', 'i8', 'int', 'ui4', 'ui2', 'ui1', 'ui8', 'uint'];
const TITLE_NAMES = /^(title|titel|titre|título|titolo|tytuł|název|cím|otsikko|tittel|titulo|название|标题|標題|タイトル|제목)$/i;
const childNamed = (el, name) => (el ? elements(el).find((c) => localName(c.name) === name) ?? null : null);
function titlePartsRange(root) {
  const vector = childNamed(childNamed(root, 'HeadingPairs'), 'vector');
  const items = elements(childNamed(childNamed(root, 'TitlesOfParts'), 'vector') ?? { children: [] });
  if (!vector || !items.length) return null;
  const variants = elements(vector);
  const pairs = [];
  for (let i = 0; i + 1 < variants.length; i += 2) {
    const name = elements(variants[i])[0];
    const count = elements(variants[i + 1])[0];
    const n = count && PART_COUNTS.includes(localName(count.name)) ? Number(textOf(count).trim()) : NaN;
    pairs.push({
      name: name && PART_STRINGS.includes(localName(name.name)) ? textOf(name).trim() : null,
      n: Number.isInteger(n) && n >= 0 ? n : null,
    });
  }
  const range = (k) => {
    let start = 0;
    for (const pair of pairs.slice(0, k)) {
      if (pair.n == null) return null;
      start += pair.n;
    }
    return { items, start, n: pairs[k].n, count: Math.min(pairs[k].n, Math.max(0, items.length - start)) };
  };
  const k = pairs.findIndex((pair) => pair.n != null && TITLE_NAMES.test(pair.name ?? ''));
  if (k >= 0) return range(k);
  return pairs[0]?.n === 1 ? range(0) : null;
}

// The non-empty text of the entries under Word's Title heading pair: the
// copy of the title, which can be stale when another app changed dc:title.
// A pair that counts more than one entry holds headings (see setTitleParts):
// they are not a copy of the title, and a normal save keeps them.
function titleCopies(root) {
  const r = root ? titlePartsRange(root) : null;
  if (!r || r.n !== 1) return [];
  return r.items.slice(r.start, r.start + r.count)
    .filter((item) => PART_STRINGS.includes(localName(item.name)))
    .map((item) => textOf(item).trim()).filter(Boolean);
}

// Sets every entry under Word's Title heading pair to the title, or empties
// it when there is none, as Word does on each save, whatever it held: a copy
// left over from an older title does not match the current dc:title.
// Word's Title pair counts one entry; a pair found by its name that counts
// more is a pair of headings in that language ("标题" is both), so on a
// normal save its entries stay. Remove everything empties them all the same.
// Returns whether any changed.
function setTitleParts(root, title, removeAll = false) {
  const r = titlePartsRange(root);
  if (!r || (!removeAll && r.n !== 1)) return false;
  let changed = false;
  for (const item of r.items.slice(r.start, r.start + r.count)) {
    if (!PART_STRINGS.includes(localName(item.name))) continue;
    if (textOf(item).trim() === title.trim()) continue;
    item.children = title ? [title] : [];
    changed = true;
  }
  return changed;
}

function newCustomRoot() {
  return el('Properties', [['xmlns', NS.custom], ['xmlns:vt', NS.vt]], []);
}

const FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';

// A typed property keeps its type only while the new value fits it: Word
// and Excel say a file with "abc" as a number or "yes" as a yes/no is
// damaged. Anything else is written as text.
const INT_RANGE = { i4: 2n ** 31n, int: 2n ** 31n, i8: 2n ** 63n };
function fitsVt(type, v) {
  const t = v.trim();
  if (type in INT_RANGE) return /^[+-]?\d+$/.test(t) && BigInt(t) >= -INT_RANGE[type] && BigInt(t) < INT_RANGE[type];
  // As XML Schema writes a number: no 0x1F, 0b101 or 0o17; decimal takes no exponent.
  if (type === 'r8' || type === 'r4') return /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(t) && Number.isFinite(Number(t));
  if (type === 'decimal') return /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(t);
  if (type === 'bool') return /^(?:true|false|1|0)$/.test(t);
  if (type === 'filetime') return toW3cdtf(t) != null;
  return true;
}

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
      const keepType = ['lpwstr', 'lpstr', 'bstr', 'i4', 'i8', 'int', 'r8', 'r4', 'bool', 'filetime', 'decimal'].includes(typeName) && fitsVt(typeName, text);
      const t = keepType && typed ? typed.name : `${vtPrefix}:lpwstr`;
      p.children = [el(t, [], [typeName === 'filetime' && keepType ? (toW3cdtf(text) ?? text) : text], p)];
    } else {
      const pids = props().map((p) => parseInt(attr(p, 'pid'), 10)).filter((x) => x >= 2);
      const pid = String(pids.reduce((m, x) => Math.max(m, x + 1), 2));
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
 * options = {
 *   removeAll,   // start core, app personal fields and custom.xml empty; also leaves
 *                // out PowerPoint's change history and the customXml parts no Word
 *                // content control is bound to (in embedded documents only when
 *                // the outer file is saved with removeAll)
 *   dates,       // 'minute': created and modified with the seconds set to 00, as Word
 *                // writes them; both are rewritten in that style even if unchanged
 *   zip,         // the zip headers of the parts this rewrites, as Office writes them:
 *                // { versionMadeBy, flags, dosEpoch, growthHint: { partName: padding } }
 *                // (dosEpoch: the time 1980-01-01 00:00; always deflated)
 *   appOrder,    // the app's order of app.xml fields, for fields added to app.xml
 *
 *   // Opt-in fixes for what readOfficeMetadata().warnings reports (off by default):
 *   commentAuthors,       // a name: put on every comment (Word w:author and w:initials,
 *                         // Excel <author> and the "Name:" a note starts with, Excel
 *                         // persons, PowerPoint comment authors) and on their entries
 *                         // in word/people.xml, whose account details are dropped
 *   trackedChangeAuthors, // a name: put on Word's tracked changes (w:ins, w:del, ...).
 *                         // They stay tracked: nothing is accepted or rejected.
 *   removeThumbnail,      // drop docProps/thumbnail.* with its relationship and content type
 *
 *   keepEmbeddedMeta,     // keep the docProps of embedded Office documents (word/embeddings,
 *                         // xl/embeddings, ppt/embeddings). By default each embedded
 *                         // package that has any is saved as with removeAll: no author,
 *                         // company, dates or custom properties, whatever the outer
 *                         // save sets (so no old name survives). Two levels deep
 *                         // (EMBED_DEPTH); OLE objects (.bin) are copied as they are.
 *                         // With removeAll the names in their comments, tracked changes,
 *                         // list of people and Excel revision history become "Author".
 *   shortenLocalLinks,    // external links (rels TargetMode="External") to local paths
 *                         // (file:, C:\, \\server, /Users/...) and the paths of a Word
 *                         // mail merge data source in word/settings.xml and of Excel
 *                         // data connections in xl/connections.xml and DDE links in
 *                         // xl/externalLinks, and the paths a
 *                         // picture keeps in its name, alt text or title, become the
 *                         // file name alone; default: on with removeAll, off otherwise.
 *                         // The computer and user names and saved passwords in those
 *                         // data connections and in the mail merge go with it.
 *   keepImageMeta,        // keep EXIF, XMP, Photoshop data and comments in JPEG media
 *                         // parts and text and EXIF chunks in PNG ones (by default
 *                         // they are taken out, as in PDF images; the picture is the same)
 *   keepSavedFolder,      // keep Excel's x15ac:absPath, the folder the workbook was last
 *                         // saved in (by default it is taken out of xl/workbook.xml)
 *   keepReservedBy,       // keep Excel's fileSharing userName, the person who set the
 *                         // password to modify (by default it is taken out of xl/workbook.xml)
 *   keepRefreshedBy,      // keep the refreshedBy name in Excel's pivot caches, the person
 *                         // who refreshed a pivot table last (by default it is taken out)
 *   keepPrinter,          // keep the printer's name and the driver's private data in
 *                         // xl/printerSettings and ppt/printerSettings (by default they go;
 *                         // the rest of the print setup stays)
 * }
 * Only the parts these change are rewritten; every other part is copied byte for byte.
 */
export function writeOfficeMetadata(bytes, changes = {}, options = {}) {
  const removeAll = !!(options.removeAll ?? changes.removeAll);
  const nameOption = (key) => {
    const v = options[key];
    if (v == null || v === false) return null;
    const name = typeof v === 'string' ? cleanText(v).trim() : '';
    if (!name) throw new OfficeError(`${key}: the name to put in place of the old ones`);
    return name;
  };
  const depth = options.depth ?? 0; // internal: how deep this package is embedded
  // Did the reader choose "Remove everything"? An embedded package is always
  // written with removeAll; outerRemoveAll (internal) says whether the
  // outer file was. Then the names in an embedded document's comments,
  // tracked changes and list of people become "Author".
  const everything = depth === 0 ? removeAll : !!options.outerRemoveAll;
  const anonymous = depth > 0 && everything;
  const commentName = anonymous ? NO_NAME : nameOption('commentAuthors');
  const trackName = anonymous ? NO_NAME : nameOption('trackedChangeAuthors');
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

  // core.xml. One that holds a field twice loses the earlier copies even when
  // nothing in it changes: the page showed only the last copy, and the copy
  // keeps only that one. Everything else in the part stays as it was.
  const dates = removeAll ? undefined : options.dates;
  let readCurrent = null;
  if (parts.core.name) {
    try {
      readCurrent = readCore(pkg.xml(parts.core.name));
    } catch {
      readCurrent = null; // unreadable: kept as it is, or started over below
    }
  }
  if (removeAll || touches(changes.core) || dates === 'minute') {
    const current = readCurrent?.core ?? {};
    const root = buildCore(current, changes.core, removeAll, dates);
    const name = parts.core.name ?? DEFAULT_PART.core;
    if (parts.core.name || root.children.length) {
      replaced.set(name.toLowerCase(), toXmlBytes(root));
      if (!parts.core.name) added.push(name);
      linkPart('core', name);
    }
  } else if (readCurrent?.twins) {
    const src = pkg.get(parts.core.name).read();
    const text = decodeXmlBytes(src);
    const spans = rootChildSpans(text);
    if (spans) {
      const last = new Map();
      for (const s of spans) if (localName(s.name) in CORE_PREFIX) last.set(localName(s.name), s);
      let after = text;
      for (const s of [...spans].reverse()) {
        if (localName(s.name) in CORE_PREFIX && last.get(localName(s.name)) !== s) after = after.slice(0, s.start) + after.slice(s.end);
      }
      replaced.set(parts.core.name.toLowerCase(), encodeLike(src, after));
    }
  }

  // Word's copy of the title in app.xml: [old title, new title] when the title
  // changes; titleAfter, the title the saved docx has ('' for none), or null
  // when it cannot be told (core.xml unreadable and kept as it is).
  let titleSwap = null;
  let titleAfter = null;
  if (detectKind(pkg) === 'docx' && parts.app.name) {
    let oldTitle = '';
    let readable = true;
    if (parts.core.name) {
      try {
        oldTitle = readCore(pkg.xml(parts.core.name)).core.title ?? '';
      } catch {
        readable = false; // unreadable: nothing to follow; a rewrite starts over
      }
    }
    const v = changes.core?.title;
    const given = v === undefined || isRemove(v) ? '' : cleanText(v);
    const newTitle = removeAll || has(changes.core, 'title') || !readable ? given : oldTitle;
    if (oldTitle && newTitle.trim() !== oldTitle) titleSwap = [oldTitle, newTitle];
    if (readable || removeAll || touches(changes.core) || dates === 'minute') titleAfter = newTitle;
  }

  // app.xml
  if (removeAll || touches(changes.app) || titleSwap || titleAfter != null) {
    let root = null;
    if (parts.app.name) {
      try {
        root = pkg.xml(parts.app.name);
      } catch {
        root = null; // unreadable: start over
      }
    }
    const existed = !!parts.app.name;
    root = editApp(root ?? newAppRoot(), changes.app, removeAll, options.appOrder ?? null);
    let retitled = titleSwap ? retitleParts(root, ...titleSwap) : false;
    // On every save, as Word does: the entries under the Title pair hold the
    // title the saved file has, whatever they held before.
    if (titleAfter != null && existed && setTitleParts(root, titleAfter, removeAll)) retitled = true;
    const name = parts.app.name ?? DEFAULT_PART.app;
    if ((removeAll || touches(changes.app) || retitled) && (existed || elements(root).length)) {
      replaced.set(name.toLowerCase(), toXmlBytes(root));
      if (!existed) added.push(name);
      linkPart('app', name);
    }
  }

  // custom.xml. With no relationship to a custom properties part the reader
  // falls back to docProps/custom.xml, so a leftover one there goes with the
  // part the relationship named, or the copy would show its properties.
  const unlinkCustom = () => {
    unlinkPart('custom', parts.custom.name);
    const leftover = pkg.get(DEFAULT_PART.custom);
    if (leftover && leftover.name.toLowerCase() !== parts.custom.name?.toLowerCase()) unlinkPart('custom', leftover.name);
  };
  if (removeAll) {
    if (parts.custom.name || parts.custom.rel) unlinkCustom();
    if (touches(changes.custom)) {
      const root = editCustom(newCustomRoot(), Object.fromEntries(Object.entries(changes.custom).filter(([, v]) => !isRemove(v))));
      if (elements(root).length) {
        const name = DEFAULT_PART.custom;
        removed.delete(name.toLowerCase());
        replaced.set(name.toLowerCase(), toXmlBytes(root));
        // Always docProps/custom.xml, whatever the old part was called: added
        // unless the package has one (then rewritten in place).
        if (!pkg.get(name)) added.push(name);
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
    } else if (parts.custom.name || parts.custom.rel) unlinkCustom();
  }

  // Parts that go whole, with their own relationship parts, their content
  // types and the relationships that point at them (or have type typeRe).
  const dropParts = (names, typeRe = null) => {
    const gone = new Set(names.map((n) => n.toLowerCase()));
    if (!gone.size) return;
    const root = ct();
    const n = root.children.length;
    root.children = root.children.filter((o) => typeof o !== 'object' || !gone.has((attr(o, 'PartName') ?? '').replace(/^\//, '').toLowerCase()));
    if (root.children.length !== n) ctChanged = true;
    for (const name of gone) {
      removed.add(name);
      const slash = name.lastIndexOf('/');
      removed.add(`${name.slice(0, slash + 1)}_rels/${name.slice(slash + 1)}.rels`);
    }
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!RELS_PARTS.test(e.name) || key === '_rels/.rels' || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const base = e.name.replace(/_rels\/[^/]*\.rels$/i, '');
      const { src, text: before } = part;
      // A <Relationship ...></Relationship> pair goes whole.
      const after = before.replace(new RegExp(`${relationshipRe().source}(?:\\s*</(?:[\\w.-]+:)?Relationship\\s*>)?`, 'g'), (tag) => {
        const a = relAttrs(tag);
        if (a.TargetMode === 'External') return tag;
        const target = a.Target?.startsWith('/') ? a.Target : `${base}${a.Target ?? ''}`;
        return typeRe?.test(a.Type ?? '') || gone.has(resolveTarget(target).toLowerCase()) ? '' : tag;
      });
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
  };

  // PowerPoint's change history: with "Remove everything" the parts go
  // (in an embedded deck too, but not when only its docProps are cleaned).
  if (everything) dropParts(pkg.zip.entries.filter((e) => CHANGES_PARTS.test(e.name)).map((e) => e.name), CHANGES_REL);

  // Custom XML parts, with "Remove everything" (also in an embedded
  // document): each with its properties, except those content controls show
  // and the bibliography sources.
  if (everything) {
    dropParts(customXmlItems(pkg).filter((it) => !it.bound).flatMap((it) => [it.name, ...(it.props ? [it.props] : [])]));
  }

  // Names on comments and tracked changes: only the attributes change, the
  // rest of each part's text stays as it was.
  if (commentName || trackName) {
    const texts = new Map(); // lower-case part name -> text
    const edit = (re, fn) => {
      for (const e of pkg.zip.entries) {
        const key = e.name.toLowerCase();
        if (!re.test(e.name) || removed.has(key) || replaced.has(key)) continue;
        const before = texts.get(key) ?? partText(e)?.text;
        if (before == null) continue; // unreadable: copied as it is
        const after = fn(before);
        if (after !== before) texts.set(key, after);
      }
    };
    renamePeople(pkg, edit, { commentName, trackName, kind: detectKind(pkg), everyone: anonymous });
    for (const [key, text] of texts) {
      const head = pkg.get(key).read().subarray(0, 2);
      const utf16 = (head[0] === 0xff && head[1] === 0xfe) || (head[0] === 0xfe && head[1] === 0xff);
      replaced.set(key, utf8.encode(utf16 ? text.replace(/^(<\?xml[^>]*?encoding\s*=\s*)(["'])[^"']*\2/, '$1$2UTF-8$2') : text));
    }
  }

  // The thumbnail: the part, its relationship, its content type.
  if (options.removeThumbnail) {
    const thumbs = pkg.zip.entries.filter((e) => /^docProps\/thumbnail\.[^/]+$/i.test(e.name)).map((e) => e.name);
    for (const name of thumbs) unlinkPart('thumbnail', name);
    if (!thumbs.length && relsTree && elements(relsTree).some((r) => REL.thumbnail.includes(attr(r, 'Type')))) unlinkPart('thumbnail', null);
    // A Default content type only the thumbnail used goes too.
    for (const name of thumbs) {
      const ext = name.slice(name.lastIndexOf('.') + 1).toLowerCase();
      const used = pkg.zip.entries.some((e) => !removed.has(e.name.toLowerCase()) && e.name.toLowerCase().endsWith(`.${ext}`));
      if (used) continue;
      const root = ct();
      const n = root.children.length;
      root.children = root.children.filter((d) => typeof d !== 'object' || localName(d.name) !== 'Default' || (attr(d, 'Extension') ?? '').toLowerCase() !== ext);
      if (root.children.length !== n) ctChanged = true;
    }
  }

  // Camera data inside pictures: only pictures that carry some are rewritten.
  if (!options.keepImageMeta) cleanPictures(pkg, MEDIA_PARTS, removed, replaced);

  // The folder Excel last saved the workbook in, the name on its
  // reservation and the name on each pivot cache's last refresh: only that
  // element and those attributes go.
  const partFixes = [
    [WORKBOOK_PARTS, options.keepSavedFolder, withoutSavedFolder],
    [WORKBOOK_PARTS, options.keepReservedBy, withoutReservedBy],
    [PIVOT_PARTS, options.keepRefreshedBy, withoutRefreshedBy],
    // The macOS text system's name and build: with removeAll, or once Made with changes.
    [COCOA_META, !removeAll && !has(changes.app, 'Application'), withoutGenerator],
  ].filter(([, keep]) => !keep);
  if (partFixes.length) {
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      const fns = partFixes.filter(([re]) => re.test(e.name));
      if (!fns.length || removed.has(key)) continue;
      // Go on from a text changed above (an embedded workbook's personal
      // views are renamed in xl/workbook.xml, which also holds the folder).
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src } = part;
      let { text } = part;
      let changed = false;
      for (const [, , fn] of fns) {
        const after = fn(text);
        if (after != null) {
          text = after;
          changed = true;
        }
      }
      if (changed) replaced.set(key, encodeLike(src, text));
    }
  }

  // The printer's name and its driver's private data in the print setup.
  if (!options.keepPrinter) {
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!PRINTER_PARTS.test(e.name) || removed.has(key) || replaced.has(key)) continue;
      const src = partText(e)?.src;
      const out = src ? withoutPrinter(src) : null;
      if (out) replaced.set(key, out);
    }
  }

  if (relsChanged) replaced.set('_rels/.rels', toXmlBytes(relsTree));
  if (ctChanged) replaced.set('[content_types].xml', toXmlBytes(ctRoot));
  if (relsChanged && !relsRoot) added.push('_rels/.rels');

  // Embedded Office documents: cleaned as with removeAll, when they carry anything.
  const shorten = options.shortenLocalLinks ?? removeAll;
  if (!options.keepEmbeddedMeta && depth < EMBED_DEPTH) {
    const innerZip = options.zip ? { ...options.zip, growthHint: undefined } : undefined;
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!EMBED_PARTS.test(e.name) || removed.has(key) || replaced.has(key) || !isZipData(e.head(4))) continue;
      try {
        const d = e.read();
        const m = readOfficeMetadata(d, { depth: depth + 1 });
        if (!embeddedNeedsCleaning(m, { keepImageMeta: !!options.keepImageMeta, shorten, removeThumbnail: !!options.removeThumbnail, keepSavedFolder: !!options.keepSavedFolder, keepReservedBy: !!options.keepReservedBy, keepRefreshedBy: !!options.keepRefreshedBy, keepPrinter: !!options.keepPrinter, people: everything })) continue;
        replaced.set(key, writeOfficeMetadata(d, {}, {
          removeAll: true, keepImageMeta: options.keepImageMeta, keepSavedFolder: options.keepSavedFolder, keepReservedBy: options.keepReservedBy, keepRefreshedBy: options.keepRefreshedBy, keepPrinter: options.keepPrinter, shortenLocalLinks: shorten, removeThumbnail: options.removeThumbnail, zip: innerZip, depth: depth + 1, outerRemoveAll: everything,
        }));
      } catch (err) {
        if (err instanceof ZipLimitError) throw err;
        // not an Office package, or broken: copied as it is
      }
    }
  }

  // Local links: only the Target values change, the rest of each rels part stays.
  if (shorten) {
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!RELS_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = before.replace(relationshipRe(), (tag) => {
        const a = relAttrs(tag);
        if (a.TargetMode !== 'External' || !a.Target || !isLocalTarget(a.Target)) return tag;
        return editTagAttrs(tag, (k, v) => (k === 'Target' ? shortTarget(v) : undefined));
      });
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // The mail merge data source and the document variables in
    // word/settings.xml: only the paths, and the computer and user names
    // and saved passwords in the merge's connection string, change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!MERGE_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      if (!before.includes('mailMerge') && !before.includes('docVar')) continue;
      const shortenVal = (tag) => editTagAttrs(tag, (k, v) => {
        if (k !== 'val') return undefined;
        const s = shortenMergePaths(v);
        return s === v ? undefined : s;
      });
      const mergeVal = (tag) => (MERGE_CONN_RE.test(tag) ? editTagAttrs(tag, (k, v) => {
        if (k !== 'val') return undefined;
        const s = shortenMergePaths(withoutConnLogins(v));
        return s === v ? undefined : s;
      }) : shortenVal(tag));
      let after = before.includes('mailMerge') ? before.replace(mergeTagRe(), mergeVal) : before;
      if (after.includes('docVar')) after = after.replace(docVarRe(), shortenVal);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // Excel HYPERLINK formulas in cells and defined names: only the paths change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!FORMULA_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = shortenFormulas(before);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // Word link fields (INCLUDEPICTURE, LINK...): only the paths change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!FIELD_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = shortenFieldCodes(before);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // The copies of the links in app.xml (HLinks): only the paths change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!APP_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = shortenHLinks(before);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // Pictures that keep the path they were inserted from: only those values change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!PICTURE_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = shortenPicturePaths(before);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // Workbook paths in chart formulas and pivot sources: only those values change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!CHART_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = shortenChartPaths(before);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // Excel data connections in xl/connections.xml: only the paths, and
    // the computer and user names and saved passwords in them, change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!CONN_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = before.replace(connStartRe(), (tag) => editTagAttrs(tag, (k, v) => {
        const s = shortenConnPaths(k, withoutConnAttrLogins(k, v));
        return s === v ? undefined : s;
      }));
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
    // DDE links in Excel's external link parts: only the topic paths change.
    for (const e of pkg.zip.entries) {
      const key = e.name.toLowerCase();
      if (!DDE_PARTS.test(e.name) || removed.has(key)) continue;
      const part = partText(e, replaced.get(key));
      if (!part) continue;
      const { src, text: before } = part;
      const after = shortenDdeLinks(before);
      if (after !== before) replaced.set(key, encodeLike(src, after));
    }
  }

  // Assemble: [Content_Types].xml first, then the original order, new parts last.
  // With options.zip every rewritten part gets the headers Office writes.
  const zip = options.zip;
  const hints = new Map(Object.entries(zip?.growthHint ?? {}).map(([k, v]) => [k.toLowerCase(), v]));
  const written = (name, data, time, date) => {
    if (!zip) return { name, data, time, date };
    const pad = hints.get(name.toLowerCase());
    return {
      name, data, method: 8, versionMadeBy: zip.versionMadeBy, flags: zip.flags,
      ...(zip.dosEpoch ? DOS_EPOCH : { time, date }),
      ...(pad ? { localExtra: growthHint(pad) } : {}),
    };
  };
  const items = [];
  const seen = new Set();
  const emit = (e) => {
    const key = e.name.toLowerCase();
    if (removed.has(key)) return;
    if (replaced.has(key)) {
      if (seen.has(key)) return; // duplicate names: only one survives, rewritten
      seen.add(key);
      items.push(written(e.name, replaced.get(key), e.time, e.date));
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
    items.push(written(name, replaced.get(key)));
  }
  return writeZip(items, pkg.bytes);
}

/** The text of every XML part, for "is the old value still anywhere?" checks. */
export function packageTexts(bytes) {
  const pkg = openPackage(bytes);
  return pkg.zip.entries.map((e) => ({ name: e.name, text: decodeXmlBytes(e.read()) }));
}
