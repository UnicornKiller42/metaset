// OpenDocument (ODT, ODS, ODP, ODG) metadata: meta.xml, plus what else in the
// package can name someone: the printer in settings.xml, the thumbnail,
// camera data in pictures, and the names on comments and tracked changes.
//
// Writing rebuilds the ZIP as the Office writer does: parts metaset does not
// change are copied byte for byte, meta.xml is edited as an XML tree and
// written again, and `mimetype` stays the first entry, stored uncompressed,
// as ODF requires. Values use the keys of the Office fields where they mean
// the same (creator is meta:initial-creator, the author; lastModifiedBy is
// dc:creator, who saved last), so the page treats both alike.

import { readZip, writeZip, ZipLimitError } from './zip.js';
import { parseIsoDate } from './text.js';
import {
  OfficeError, parseXml, serializeXml, decodeXmlBytes, encodeLike, unescapeXml, escText, cleanText, mediaWarnings, cleanPictures,
} from './office.js';
import { isLocalTarget, pointsTo, showTarget, linkKind, linkPoints, shortTarget, shortenedTo, unpercent } from './local-paths.js';

export { OfficeError };

const NS = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  meta: 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0',
  dc: 'http://purl.org/dc/elements/1.1/',
  xlink: 'http://www.w3.org/1999/xlink',
};
// The types metaset works with. Any other OpenDocument type (a database,
// a chart, a formula...) has no kind, and the page refuses it.
const MIME_KIND = [
  [/^application\/vnd\.oasis\.opendocument\.text(?:-template|-master|-master-template)?$/, 'odt'],
  [/^application\/vnd\.oasis\.opendocument\.spreadsheet(?:-template)?$/, 'ods'],
  [/^application\/vnd\.oasis\.opendocument\.presentation(?:-template)?$/, 'odp'],
  [/^application\/vnd\.oasis\.opendocument\.graphics(?:-template)?$/, 'odg'],
];

// Field key -> [prefix, local name] of its element in office:meta.
const FIELDS = {
  creator: ['meta', 'initial-creator'],
  lastModifiedBy: ['dc', 'creator'],
  printedBy: ['meta', 'printed-by'],
  Application: ['meta', 'generator'],
  created: ['meta', 'creation-date'],
  modified: ['dc', 'date'],
  lastPrinted: ['meta', 'print-date'],
  title: ['dc', 'title'],
  subject: ['dc', 'subject'],
  description: ['dc', 'description'],
  revision: ['meta', 'editing-cycles'],
  editingDuration: ['meta', 'editing-duration'],
};
const DATES = new Set(['created', 'modified', 'lastPrinted']);
const CUSTOM = 'custom: ';
// What "Remove everything" keeps in office:meta: the page and word counts.
const KEEP_ON_REMOVE = new Set(['document-statistic']);

const PICTURE_PARTS = /(?:^|\/)Pictures\/[^/]+$/i;
const THUMBNAILS = /^Thumbnails\/[^/]+$/i;
const NAME_PARTS = /^(?:content|styles)\.xml$/i;
const SIGNATURES = /^META-INF\/documentsignatures\.xml$/i;
// Embedded objects (a chart, a formula, another document), each a folder
// such as "Object 1/" with its own meta.xml and content, also one inside
// another (Object 1/Object 1/). Macros, dialogs, the UI configuration,
// pictures and thumbnails are not objects, at any depth: a Basic module named
// Meta is Basic/Standard/Meta.xml. With a readable manifest, a folder it
// lists with an OpenDocument media type is an object and one it lists with
// another type is not; these patterns decide the rest (see objectFolder).
const OBJECT_DIR = /(?:(?!(?:META-INF|Basic|Scripts|Dialogs|Configurations2|Pictures|Thumbnails)\/)[^/]+\/)+/.source;
const OBJECT_META = new RegExp(`^(${OBJECT_DIR})meta\\.xml$`, 'i');
const OBJECT_NAME_PARTS = new RegExp(`^(${OBJECT_DIR})(?:content|styles)\\.xml$`, 'i');
// settings.xml, and that of each embedded object, also one inside another
// (Object 1/Object 1/): each can name the printer.
const SETTINGS_PARTS = /^(?:(?!META-INF\/)[^/]+\/)*settings\.xml$/;
const MACRO_PARTS = /^(?:Basic|Scripts)\//;
const MANIFEST = 'META-INF/manifest.xml';

const utf8 = new TextEncoder();
const localName = (name) => name.slice(name.indexOf(':') + 1);
const elements = (el) => el.children.filter((c) => typeof c === 'object');
const textOf = (el) => el.children.map((c) => (typeof c === 'string' ? c : textOf(c))).join('');
const attrLocal = (el, local) => el.attrs.find(([k]) => localName(k) === local && k !== 'xmlns')?.[1];
const uniq = (a) => [...new Set(a.filter((x) => x != null && x !== ''))];
const isRemove = (v) => v === null || v === '';
const NO_NAME = 'Author';

function toBytes(b) {
  if (b instanceof Uint8Array) return b;
  if (b instanceof ArrayBuffer) return new Uint8Array(b);
  if (ArrayBuffer.isView(b)) return new Uint8Array(b.buffer, b.byteOffset, b.byteLength);
  throw new TypeError('expected bytes (Uint8Array or ArrayBuffer)');
}

// ---------------------------------------------------------------- package

function openOdf(bytes) {
  const b = toBytes(bytes);
  if (b.length >= 8 && b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) {
    throw new OfficeError('this is an OLE compound file: a password-protected Office file or an old .doc/.xls/.ppt, which metaset does not handle');
  }
  if (b.length < 4 || b[0] !== 0x50 || b[1] !== 0x4b) throw new OfficeError('not an OpenDocument file (not a ZIP archive)');
  const zip = readZip(b);
  const byName = new Map();
  for (const e of zip.entries) if (!byName.has(e.name)) byName.set(e.name, e);
  const pkg = { bytes: b, zip, get: (name) => byName.get(name) ?? null };
  const mt = pkg.get('mimetype');
  let mimetype = null;
  try {
    mimetype = mt ? new TextDecoder().decode(mt.read()).trim() : null;
  } catch (err) {
    if (err instanceof ZipLimitError) throw err;
  }
  const manifest = pkg.get(MANIFEST);
  if (!ODF_TYPE.test(mimetype ?? '') && !manifest) {
    throw new OfficeError('not an OpenDocument file (no mimetype or manifest)');
  }
  pkg.mimetype = mimetype;
  pkg.manifest = manifest ? readText(manifest) : null;
  // The package's type: its mimetype entry, or without one the manifest's
  // entry for the package itself ("/").
  pkg.type = ODF_TYPE.test(mimetype ?? '') ? mimetype : rootType(pkg.manifest ?? '') ?? mimetype;
  pkg.kind = MIME_KIND.find(([re]) => re.test(pkg.type ?? ''))?.[1] ?? null;
  pkg.encrypted = encryptedParts(pkg.manifest ?? '');
  pkg.objectDirs = objectDirs(pkg.manifest);
  return pkg;
}

function readText(e) {
  try {
    return decodeXmlBytes(e.read());
  } catch (err) {
    if (err instanceof ZipLimitError) throw err;
    return null;
  }
}

// A start tag (any prefix) named `local`; a '>' inside a quoted value does
// not end it. Group 1: the prefix with its colon, group 2: the attributes.
const ATTRS = '((?:[^<>"\']|"[^"]*"|\'[^\']*\')*?)';
const startTag = (local) => `<((?:[\\w.-]+:)?)${local}(?=[\\s/>])${ATTRS}`;
// The whole element: self-closing or with its content up to the matching
// end tag (these elements do not nest).
const elementRe = (local) => new RegExp(`${startTag(local)}(?:/>|>([\\s\\S]*?)</\\1${local}\\s*>)`, 'g');
const FILE_ENTRY = elementRe('file-entry');
const fullPath = (attrs) => /(?:^|\s)(?:[\w.-]+:)?full-path\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(attrs);

const ODF_TYPE = /^application\/vnd\.oasis\.opendocument\./;
const mediaType = (attrs) => /(?:^|\s)(?:[\w.-]+:)?media-type\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(attrs);

// The media type the manifest gives the package itself, or null.
function rootType(manifest) {
  for (const m of manifest.matchAll(FILE_ENTRY)) {
    const p = fullPath(m[2]);
    if (!p || unescapeXml(p[1] ?? p[2]) !== '/') continue;
    const t = mediaType(m[2]);
    const v = t ? unescapeXml(t[1] ?? t[2]).trim() : '';
    return ODF_TYPE.test(v) ? v : null;
  }
  return null;
}

// The folders the manifest lists, at any depth: a full-path ending in "/"
// with an OpenDocument media type (in any case) is an embedded object, one
// with another media type, or an empty one as OpenDocument gives a folder
// that holds no document, is not. Backslashes count as "/", and a
// percent-escaped path also counts in its unescaped form (a malformed escape
// leaves it as written). Null without a manifest, or with one that can't be
// read or lists no parts at all.
function objectDirs(manifest) {
  if (manifest == null) return null;
  const objects = new Set();
  const others = new Set();
  let entries = 0;
  for (const m of manifest.matchAll(FILE_ENTRY)) {
    entries++;
    const p = fullPath(m[2]);
    const t = mediaType(m[2]);
    if (!p || !t) continue;
    const path = unescapeXml(p[1] ?? p[2]).replace(/\\/g, '/').replace(/^\.\//, '');
    if (path === '/' || !path.endsWith('/')) continue;
    const type = unescapeXml(t[1] ?? t[2]).trim();
    const set = ODF_TYPE.test(type.toLowerCase()) ? objects : others;
    set.add(path);
    if (path.includes('%')) {
      try {
        set.add(decodeURIComponent(path));
      } catch {
        // A malformed escape: only the form as written counts.
      }
    }
  }
  return entries ? { objects, others } : null;
}

// The object folder a meta.xml, content.xml or styles.xml belongs to, or null.
// A folder the manifest lists with an OpenDocument media type counts, one it
// lists with another or an empty type doesn't. Any other folder counts, as in
// a file without a readable manifest, unless it is META-INF or holds macros,
// dialogs, the UI configuration or pictures: a manifest may list an object's
// files but not its folder, or write the folder in another form.
function objectFolder(pkg, name, fallback, file) {
  const dirs = pkg.objectDirs;
  if (dirs) {
    const m = /^(.+\/)([^/]+)$/.exec(name);
    if (!m || !file.test(m[2])) return null;
    if (dirs.objects.has(m[1])) return m[1];
    if (dirs.others.has(m[1])) return null;
  }
  return fallback.exec(name)?.[1] ?? null;
}
const objectMetaDir = (pkg, name) => objectFolder(pkg, name, OBJECT_META, /^meta\.xml$/i);
const objectNameDir = (pkg, name) => objectFolder(pkg, name, OBJECT_NAME_PARTS, /^(?:content|styles)\.xml$/i);

// Parts the manifest lists with encryption data: password-protected.
function encryptedParts(manifest) {
  const out = new Set();
  for (const m of manifest.matchAll(FILE_ENTRY)) {
    const p = fullPath(m[2]);
    if (p && /encryption-data/.test(m[3] ?? '')) out.add(unescapeXml(p[1] ?? p[2]));
  }
  return out;
}

// ---------------------------------------------------------------- meta.xml

function officeMeta(root) {
  return elements(root).find((c) => localName(c.name) === 'meta') ?? null;
}

function readMeta(root) {
  const values = {};
  const extra = [];
  const warnings = [];
  const meta = root && officeMeta(root);
  if (!meta) return { values, extra, warnings };
  const keywords = [];
  for (const el of elements(meta)) {
    const local = localName(el.name);
    const key = Object.keys(FIELDS).find((k) => FIELDS[k][1] === local);
    if (key) {
      const v = textOf(el).trim();
      if (!v || key in values) continue;
      values[key] = v;
      if (DATES.has(key) && !parseIsoDate(v)) warnings.push({ type: 'bad-date', message: `meta.xml: ${local} is not a date: ${v}`, field: key, value: v });
    } else if (local === 'keyword') {
      const v = textOf(el).trim();
      if (v) keywords.push(v);
    } else if (local === 'user-defined') {
      const name = attrLocal(el, 'name');
      const v = textOf(el);
      if (name && v !== '' && !(CUSTOM + name in values)) values[CUSTOM + name] = v;
    } else if (local === 'template') {
      const href = attrLocal(el, 'href');
      if (href) values.Template = href;
      const title = attrLocal(el, 'title');
      if (title) extra.push(['Template name', title]);
    } else if (local === 'auto-reload') {
      const href = attrLocal(el, 'href');
      if (href) extra.push(['Reload from', href]);
    }
  }
  if (keywords.length) {
    values.keywords = keywords.join(', ');
    for (const k of keywords) extra.push(['Keyword', k]);
  }
  return { values, extra, warnings };
}

function prefixFor(root, uri, fallback) {
  const a = root.attrs.find(([k, v]) => k.startsWith('xmlns:') && v === uri);
  if (a) return a[0].slice(6);
  if (!root.attrs.some(([k]) => k === `xmlns:${fallback}`)) root.attrs.push([`xmlns:${fallback}`, uri]);
  return fallback;
}

function newMetaRoot(version) {
  return {
    name: 'office:document-meta',
    attrs: [['xmlns:office', NS.office], ['xmlns:xlink', NS.xlink], ['xmlns:dc', NS.dc], ['xmlns:meta', NS.meta], ['office:version', version]],
    children: [{ name: 'office:meta', attrs: [], children: [], parent: null }],
    parent: null,
  };
}

// The date as LibreOffice writes it: the clock time, without a zone.
function odfDate(key, v) {
  const s = String(v).trim();
  const p = parseIsoDate(s);
  if (!p || !/T\d{2}:\d{2}/.test(s)) throw new OfficeError(`${key}: not a date: ${v}`);
  const pad = (n, w = 2) => String(n).padStart(w, '0');
  return `${pad(p.y, 4)}-${pad(p.mo)}-${pad(p.d)}T${pad(p.h)}:${pad(p.mi)}:${pad(p.s)}`;
}

const DURATION = /^-?P(?!$)(?:\d+Y)?(?:\d+M)?(?:\d+D)?(?:T(?=\d)(?:\d+H)?(?:\d+M)?(?:\d+(?:\.\d+)?S)?)?$/;

// The digits as typed, without leading zeros: Number would round a long
// one and write one of 22 digits or more as 1.2e+23, which no schema takes.
const wholeNumber = (s) => s.trim().replace(/^0+(?=\d)/, '');

function fieldValue(key, v) {
  const s = cleanText(v);
  if (DATES.has(key)) return odfDate(key, s);
  if (key === 'revision') {
    if (!/^\s*\d+\s*$/.test(s)) throw new OfficeError(`revision: not a whole number: ${v}`);
    return wholeNumber(s);
  }
  if (key === 'editingDuration') {
    const t = s.trim();
    if (/^\d+$/.test(t)) return `PT${wholeNumber(t)}M`; // minutes, as Office counts them
    if (!DURATION.test(t)) throw new OfficeError(`editingDuration: not a duration such as PT1H30M: ${v}`);
    return t;
  }
  return s;
}

// A float and a date as XML Schema writes them (xsd:double, xsd:date or
// xsd:dateTime): JavaScript also reads 0x1F as a number and a date with a
// space or without seconds as a date, which LibreOffice can't read.
const XSD_DOUBLE = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const XSD_DATE = /^-?\d{4,}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})?$/;

// A user-defined field keeps its type while the new value fits it.
function fitsType(type, v) {
  if (!type || type === 'string') return true;
  if (type === 'float' || type === 'percentage' || type === 'currency') return XSD_DOUBLE.test(v.trim());
  if (type === 'boolean') return v === 'true' || v === 'false';
  if (type === 'date') return XSD_DATE.test(v.trim()) && !!parseIsoDate(v.trim());
  if (type === 'time') return DURATION.test(v.trim());
  return false;
}

function editMeta(root, changes, removeAll) {
  const meta = officeMeta(root) ?? (() => {
    const m = { name: `${prefixFor(root, NS.office, 'office')}:meta`, attrs: [], children: [], parent: root };
    root.children.push(m);
    return m;
  })();
  if (removeAll) meta.children = meta.children.filter((c) => typeof c === 'object' && KEEP_ON_REMOVE.has(localName(c.name)));
  const p = (uri, fallback) => prefixFor(root, uri, fallback);
  const make = (prefix, local, attrs, text) => ({ name: `${p(NS[prefix], prefix)}:${local}`, attrs, children: text == null ? [] : [text], parent: meta });
  const drop = (test) => {
    meta.children = meta.children.filter((c) => typeof c !== 'object' || !test(c));
  };
  // A new element goes before the statistics, where LibreOffice keeps it.
  const add = (el) => {
    const i = meta.children.findIndex((c) => typeof c === 'object' && localName(c.name) === 'document-statistic');
    if (i < 0) meta.children.push(el);
    else meta.children.splice(i, 0, el);
  };
  for (const [key, v] of Object.entries(changes ?? {})) {
    if (v === undefined) continue;
    if (key in FIELDS) {
      const [prefix, local] = FIELDS[key];
      const same = (c) => localName(c.name) === local;
      if (isRemove(v)) {
        drop(same);
        continue;
      }
      const value = fieldValue(key, v);
      const first = elements(meta).find(same);
      if (first) {
        first.children = [value];
        drop((c) => same(c) && c !== first);
      } else add(make(prefix, local, [], value));
    } else if (key === 'keywords') {
      const words = isRemove(v) ? [] : cleanText(v).split(',').map((w) => w.trim()).filter(Boolean);
      const at = meta.children.findIndex((c) => typeof c === 'object' && localName(c.name) === 'keyword');
      drop((c) => localName(c.name) === 'keyword');
      const els = words.map((w) => make('meta', 'keyword', [], w));
      if (at >= 0) meta.children.splice(Math.min(at, meta.children.length), 0, ...els);
      else for (const el of els) add(el);
    } else if (key === 'Template') {
      const isTemplate = (c) => localName(c.name) === 'template';
      if (isRemove(v)) {
        drop(isTemplate);
        continue;
      }
      const x = p(NS.xlink, 'xlink');
      const attrs = [[`${x}:type`, 'simple'], [`${x}:actuate`, 'onRequest'], [`${x}:href`, cleanText(v)]];
      const first = elements(meta).find(isTemplate);
      // The old template's title and date belong to the old template.
      if (first) {
        first.attrs = attrs;
        drop((c) => isTemplate(c) && c !== first);
      } else add(make('meta', 'template', attrs, null));
    } else if (key.startsWith(CUSTOM)) {
      const name = key.slice(CUSTOM.length);
      const same = (c) => localName(c.name) === 'user-defined' && attrLocal(c, 'name') === name;
      if (isRemove(v)) {
        drop(same);
        continue;
      }
      const value = cleanText(v);
      const first = elements(meta).find(same);
      const m = p(NS.meta, 'meta');
      if (first) {
        first.children = [value];
        const typeAttr = first.attrs.find(([k]) => localName(k) === 'value-type');
        if (typeAttr && !fitsType(typeAttr[1], value)) typeAttr[1] = 'string';
        drop((c) => same(c) && c !== first);
      } else add(make('meta', 'user-defined', [[`${m}:name`, name], [`${m}:value-type`, 'string']], value));
    } else {
      throw new OfficeError(`meta.xml: unknown field ${key}`);
    }
  }
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8"?>\n';

// ---------------------------------------------------------------- names, printer

// office:annotation (officeooo:annotation in Impress) and office:change-info
// each name their author in dc:creator; comments may add the initials.
const ANNOTATION = elementRe('annotation');
const CHANGE_INFO = elementRe('change-info');
const CREATOR = /<((?:[\w.-]+:)?)creator>([^<]*)<\/\1creator\s*>/g;
const INITIALS = /<((?:[\w.-]+:)?)(?:creator|sender)-initials(?=[\s/>])[^>]*?(?:\/>|>[^<]*<\/\1(?:creator|sender)-initials\s*>)/g;

function blockNames(text, block) {
  const names = [];
  for (const m of text.matchAll(block)) for (const c of (m[3] ?? '').matchAll(CREATOR)) names.push(unescapeXml(c[2]).trim());
  return names;
}

function renameBlocks(text, block, name) {
  return text.replace(block, (whole) => whole.replace(CREATOR, (_, prefix) => `<${prefix}creator>${escText(name)}</${prefix}creator>`).replace(INITIALS, ''));
}

// The printer's name and the driver's setup data LibreOffice keeps, and
// the fax printer Writer keeps (PrintFaxName). LibreOffice writes each of
// them empty when no printer was set up: an empty one names nothing, so it
// stays and is not reported.
const PRINTER_ITEMS = new Set(['PrinterName', 'PrinterSetup']);
const FAX_ITEM = 'PrintFaxName';
const CONFIG_ITEM = elementRe('config-item');
const configName = (attrs) => /(?:^|\s)(?:[\w.-]+:)?name\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(attrs);
// Does this config-item go: its name (attributes) and its value.
const isPrinterItem = (attrs, value) => {
  const n = configName(attrs);
  const name = n && (n[1] ?? n[2]);
  return (PRINTER_ITEMS.has(name) || name === FAX_ITEM) && !!value?.trim();
};

function printerItems(text) {
  const printers = [];
  let found = false;
  for (const m of text.matchAll(CONFIG_ITEM)) {
    if (!isPrinterItem(m[2], m[3])) continue;
    found = true;
    const n = configName(m[2]);
    if (['PrinterName', FAX_ITEM].includes(n[1] ?? n[2]) && m[3]?.trim()) printers.push(unescapeXml(m[3].trim()));
  }
  return { found, printers: uniq(printers) };
}

// The data source and table of a Writer mail merge.
function mergeSources(text) {
  const out = [];
  for (const m of text.matchAll(CONFIG_ITEM)) {
    const n = configName(m[2]);
    if ((n && (n[1] ?? n[2])) === 'CurrentDatabaseDataSource' && m[3]?.trim()) out.push(unescapeXml(m[3].trim()));
  }
  return uniq(out);
}

// Fields in the text that show the author or the sender (name, initials,
// address, e-mail...), and the document fields that show who wrote it,
// saved it last or printed it last (text:initial-creator, text:creator,
// text:printed-by) as meta.xml had it: what they show is part of the text,
// and stays there when meta.xml goes. A creator in the Dublin Core
// namespace is the name on a comment or tracked change, not a field.
const AUTHOR_FIELD = /<((?:[\w.-]+:)?)(author-name|author-initials|sender-[\w-]+|initial-creator|creator|printed-by)(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*?(?:\/>|>([^<]*)<\/\1\2\s*>)/g;
const DC_PREFIXES = (text) => new Set([...text.matchAll(/xmlns:([\w.-]+)\s*=\s*["']http:\/\/purl\.org\/dc\/elements\/1\.1\/["']/g)].map((m) => `${m[1]}:`));
function authorFields(text) {
  const dc = DC_PREFIXES(text);
  return [...text.matchAll(AUTHOR_FIELD)].filter((m) => m[2] !== 'creator' || (m[1] && !dc.has(m[1])));
}

// Links to files on the author's computer or network in content.xml and
// styles.xml (and those of embedded objects): hyperlinks, linked pictures,
// objects and plug-ins, linked sections, the sources of linked sheets
// and cell ranges, click actions ("Go to document", an event-listener) and
// the areas of image maps, linked sounds (presentation:sound on a slide
// transition or a click, anim:audio in an animation), bullet pictures
// (text:list-level-style-image), the concordance file of an alphabetical
// index (text:alphabetical-index-auto-mark-file), the database file a form, a database field or a
// database range is bound to (form:connection-resource) and the document a
// DDE link reads from. Their xlink:href (dde-topic) is reported and "Remove everything" shortens it
// to the file name, as for Office links. Links
// inside the package (Pictures/..., ./Object 1), macros and web links stay.
const LINK_TAG = /<(?:[\w.-]+:)?(a|image|object|object-ole|plugin|floating-frame|section-source|table-source|cell-range-source|background-image|fill-image|event-listener|area-rectangle|area-circle|area-polygon|connection-resource|sound|audio|list-level-style-image|alphabetical-index-auto-mark-file)(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*>/g;
// A DDE link names the document it reads from as text, in office:dde-topic:
// a Writer DDE field's declaration (text:dde-connection-decl), a section
// linked by DDE (text:section-source-dde) and a Calc DDE link
// (office:dde-source). Only a topic that is a path as a whole counts
// ("System" and a file name alone stay), as for an Excel ddeLink.
const DDE_TAG = /<(?:[\w.-]+:)?(?:dde-connection-decl|section-source-dde|dde-source)(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const DDE_TOPIC_ATTR = /^(?:[\w.-]+:)?dde-topic$/;
// A Writer database field (text:database-display and the like) and a Calc
// database range or pivot table source (table:database-source-sql, -table,
// -query) name their data source in database-name: mostly a registered
// name (Bibliography), but a database file that is not registered goes
// there as its path. Only a path counts, as for a DDE topic.
const DB_TAG = /<(?:[\w.-]+:)?database-(?:display|next|row-select|row-number|name|source-sql|source-table|source-query)(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const DB_NAME_ATTR = /^(?:[\w.-]+:)?database-name$/;
// Each with the text a part must have for it to be looked at.
const NAMED_FILES = [[DDE_TAG, DDE_TOPIC_ATTR, 'dde-topic'], [DB_TAG, DB_NAME_ATTR, 'database-name']];
// A Calc cell that reads by DDE names the document again in its formula,
// of:=DDE("soffice";"C:\...\Q4.ods";"Sheet1.A1"): the second argument, a
// string, is the topic, reported and shortened as in the DDE link. So is
// the address in HYPERLINK("file:///C:/.../Q4.ods#Sheet1.A1";"Q4"), the
// first argument, which keeps its '#' part. Formulas are a cell's
// (table:formula), a named expression's (table:expression), a validity or
// old-style conditional format condition (table:condition, style:condition)
// and that of a conditional format (calcext:value on calcext:condition).
const ANY_TAG = /<[\w.-]+(?::[\w.-]+)?(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const FORMULA_ATTR = /^(?:[\w.-]+:)?(?:formula|expression|condition)$/;
const CONDITION_ATTR = /^(?:[\w.-]+:)?(?:formula|expression|condition|value)$/;
const formulaAttr = (tag) => (/^<(?:[\w.-]+:)?condition(?=[\s/>])/.test(tag) ? CONDITION_ATTR : FORMULA_ATTR);
const DDE_CALL = /((?<![\w.])DDE\(\s*"(?:[^"]|"")*"\s*[;,]\s*)"((?:[^"]|"")*)"/gi;
const HYPERLINK_CALL = /((?<![\w.])HYPERLINK\(\s*)"((?:[^"]|"")*)"/gi;
const hasLinkCall = (text) => /(?:DDE|HYPERLINK)\s*\(/i.test(text);
const callPaths = (f, call) => [...f.matchAll(call)].map((m) => m[2].replace(/""/g, '"')).filter((v) => v && !/[\r\n]/.test(v) && isLocalTarget(v));
const formulaPaths = (f) => [...callPaths(f, DDE_CALL), ...callPaths(f, HYPERLINK_CALL)];
// The same as links: a DDE topic names a file (file: true, see linkKind).
const formulaLinks = (f) => [
  ...callPaths(f, DDE_CALL).map((target) => ({ target, picture: false, file: true })),
  ...callPaths(f, HYPERLINK_CALL).map((target) => ({ target, picture: false })),
];
// Pictures: draw:image, and in styles a background (style:background-image)
// or fill bitmap (draw:fill-image) linked instead of embedded, and a bullet
// picture (text:list-level-style-image). A '#' in their path is part of a
// file name, as in that of a sound or a concordance file (FILE_TAGS).
const PICTURE_TAGS = new Set(['image', 'background-image', 'fill-image', 'list-level-style-image']);
const FILE_TAGS = new Set(['sound', 'audio', 'alphabetical-index-auto-mark-file']);
const HREF_ATTR = /^(?:[\w.-]+:)?href$/;
// The attributes of a tag one after another, each with its value, so that
// text in a value that looks like an attribute (a cell's string value with
// formula='DDE(...)' in it, say) is not taken for one; rewriting that text
// would end the value early and break the XML.
const ATTR = /(\s)([\w.-]+(?::[\w.-]+)?)(\s*=\s*)(?:"([^"]*)"|'([^']*)')/g;
const attrsNamed = (tag, name) => [...tag.matchAll(ATTR)].filter((a) => name.test(a[2]));
const editAttrs = (tag, name, edit) => tag.replace(ATTR, (whole, ...a) => (name.test(a[1]) ? edit(whole, ...a) : whole));
const escAttr = (s) => escText(s).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
const linkParts = (pkg, name) => NAME_PARTS.test(name) || objectNameDir(pkg, name) != null;
// A relative href that names a file or folder in the package, resolved
// from the folder of the part it is in (./Object 1, Pictures/x.png, or
// ../Pictures/x.png from Object 1/content.xml), is the embedded file, not a
// link on the author's computer, even with a folder named Users in its
// path. One that climbs out of the package (../../x.wav) is not in it.
function inPackage(pkg, part) {
  if (!pkg.paths) {
    pkg.paths = new Set();
    for (const e of pkg.zip.entries) {
      const names = e.name.split('/');
      for (let i = 1; i <= names.length; i++) pkg.paths.add(names.slice(0, i).join('/'));
    }
  }
  const dir = part.slice(0, part.lastIndexOf('/') + 1);
  return (v) => !/^(?:[a-z][a-z0-9+.-]*:|[\\/~])/i.test(v) && [v, unpercent(v)].some((t) => {
    const out = [];
    for (const n of `${dir}${t}`.split('/')) {
      if (n === '..') {
        if (!out.length) return false;
        out.pop();
      } else if (n && n !== '.') out.push(n);
    }
    return out.length > 0 && pkg.paths.has(out.join('/'));
  });
}
function localHrefs(text, inPkg = () => false) {
  const out = [];
  for (const m of text.matchAll(LINK_TAG)) {
    for (const a of attrsNamed(m[0], HREF_ATTR)) {
      const v = unescapeXml(a[4] ?? a[5]);
      if (v && isLocalTarget(v) && !inPkg(v)) out.push({ target: v, picture: PICTURE_TAGS.has(m[1]), ...(FILE_TAGS.has(m[1]) ? { file: true } : {}) });
    }
  }
  for (const [tags, attr, mark] of NAMED_FILES) {
    if (!text.includes(mark)) continue;
    for (const m of text.matchAll(tags)) {
      for (const a of attrsNamed(m[0], attr)) {
        const v = unescapeXml(a[4] ?? a[5]);
        if (v && isLocalTarget(v)) out.push({ target: v, picture: false, file: true });
      }
    }
  }
  if (hasLinkCall(text)) {
    for (const m of text.matchAll(ANY_TAG)) {
      for (const a of attrsNamed(m[0], formulaAttr(m[0]))) {
        out.push(...formulaLinks(unescapeXml(a[4] ?? a[5])));
      }
    }
  }
  return out;
}
const shortenHrefs = (text, inPkg = () => false) => {
  const out = text.replace(LINK_TAG, (tag, local) => editAttrs(tag, HREF_ATTR, (whole, sp, qname, eq, dq, sq) => {
    const v = unescapeXml(dq ?? sq);
    return v && isLocalTarget(v) && !inPkg(v) ? `${sp}${qname}${eq}"${escAttr(shortTarget(v, !PICTURE_TAGS.has(local) && !FILE_TAGS.has(local)))}"` : whole;
  }));
  // A DDE topic or a database is a file and no more: a '#' there is part of its name.
  const dde = NAMED_FILES.reduce((t, [tags, attr, mark]) => (!t.includes(mark) ? t : t.replace(tags, (tag) => editAttrs(tag, attr, (whole, sp, qname, eq, dq, sq) => {
    const v = unescapeXml(dq ?? sq);
    return v && isLocalTarget(v) ? `${sp}${qname}${eq}"${escAttr(shortTarget(v, false))}"` : whole;
  }))), out);
  if (!hasLinkCall(dde)) return dde;
  // A DDE topic has no '#' part; a HYPERLINK address keeps its own.
  const shorten = (fragment) => (call, head, q) => {
    const v = q.replace(/""/g, '"');
    return v && !/[\r\n]/.test(v) && isLocalTarget(v) ? `${head}"${shortTarget(v, fragment).replace(/"/g, '""')}"` : call;
  };
  return dde.replace(ANY_TAG, (tag) => editAttrs(tag, formulaAttr(tag), (whole, sp, qname, eq, dq, sq) => {
    const f = unescapeXml(dq ?? sq);
    if (!formulaPaths(f).length) return whole;
    const next = f.replace(DDE_CALL, shorten(false)).replace(HYPERLINK_CALL, shorten(true));
    return `${sp}${qname}${eq}"${escAttr(next)}"`;
  }));
};

const withoutPrinter = (text) => text.replace(CONFIG_ITEM, (whole, _p, attrs, value) => (isPrinterItem(attrs, value) ? '' : whole));

// ---------------------------------------------------------------- read

export function readOdfMetadata(bytes) {
  const pkg = openOdf(bytes);
  const warnings = [];
  const readable = (e) => e && !pkg.encrypted.has(e.name);

  let root = null;
  const metaEntry = pkg.get('meta.xml');
  if (readable(metaEntry)) {
    try {
      root = parseXml(decodeXmlBytes(metaEntry.read()));
    } catch (err) {
      if (err instanceof ZipLimitError) throw err;
      warnings.push({ type: 'unreadable-part', message: `could not read meta.xml: ${err.message}`, parts: ['meta.xml'], props: 'core' });
    }
  } else if (metaEntry) {
    warnings.push({ type: 'unreadable-part', message: 'meta.xml is encrypted', parts: ['meta.xml'], props: 'core' });
  }
  const { values, extra, warnings: metaWarnings } = readMeta(root);
  warnings.push(...metaWarnings);

  // Comments and tracked changes: in the body and in headers and footers.
  const people = { 'comment-authors': { parts: [], names: [] }, 'tracked-change-authors': { parts: [], names: [] } };
  for (const e of pkg.zip.entries) {
    if (!NAME_PARTS.test(e.name) || !readable(e)) continue;
    const text = readText(e);
    if (text == null) {
      warnings.push({ type: 'unreadable-part', message: `could not read ${e.name}`, parts: [e.name] });
      continue;
    }
    for (const [type, block] of [['comment-authors', ANNOTATION], ['tracked-change-authors', CHANGE_INFO]]) {
      const names = blockNames(text, block);
      if (!names.length) continue;
      people[type].parts.push(e.name);
      people[type].names.push(...names);
    }
  }
  const PEOPLE_MESSAGE = {
    'comment-authors': 'Comments name their authors; metaset changes them when asked to or when removing everything.',
    'tracked-change-authors': 'Tracked changes name their authors; metaset can put another name on them, but it does not accept or reject them.',
  };
  for (const [type, { parts, names }] of Object.entries(people)) {
    if (parts.length) warnings.push({ type, message: PEOPLE_MESSAGE[type], parts: uniq(parts), names: uniq(names) });
  }

  // Author and sender fields in the text.
  {
    let count = 0;
    const names = [];
    const parts = [];
    for (const e of pkg.zip.entries) {
      if (!NAME_PARTS.test(e.name) || !readable(e)) continue;
      const found = authorFields(readText(e) ?? '');
      if (!found.length) continue;
      count += found.length;
      parts.push(e.name);
      names.push(...found.map((m) => unescapeXml(m[3] ?? '').trim()));
    }
    if (count) warnings.push({ type: 'odf-author-fields', message: 'Fields in the text show the author, who saved or printed the file last, or the sender; they are part of the text, so metaset keeps them.', parts, names: uniq(names), count });
  }

  // Embedded objects: their own metadata and the names on their comments.
  {
    const dirs = new Map(); // folder -> { meta, names }
    const dir = (d) => dirs.get(d) ?? dirs.set(d, { meta: false, names: [] }).get(d);
    for (const e of pkg.zip.entries) {
      const m = objectMetaDir(pkg, e.name);
      if (m && readable(e)) {
        let root = null;
        try {
          root = parseXml(decodeXmlBytes(e.read()));
        } catch (err) {
          if (err instanceof ZipLimitError) throw err;
        }
        const r = readMeta(root);
        const d = dir(m);
        d.meta = !root || Object.keys(r.values).length > 0 || r.extra.length > 0;
        d.names.push(...['creator', 'lastModifiedBy', 'printedBy'].map((k) => r.values[k]));
      }
      const c = objectNameDir(pkg, e.name);
      if (c && readable(e)) {
        const text = readText(e) ?? '';
        dir(c).names.push(...blockNames(text, ANNOTATION), ...blockNames(text, CHANGE_INFO));
      }
    }
    const named = [...dirs].map(([d, v]) => [d, v.meta, uniq(v.names).filter((n) => n !== NO_NAME)]).filter(([, meta, names]) => meta || names.length);
    if (named.length) {
      warnings.push({
        type: 'odf-objects',
        message: 'Embedded objects keep their own metadata and names; "Remove everything" leaves them out.',
        parts: named.map(([d]) => d),
        names: uniq(named.flatMap(([, , names]) => names)),
        count: named.length,
      });
    }
  }

  // Links to local files.
  {
    const links = [];
    for (const e of pkg.zip.entries) {
      if (!linkParts(pkg, e.name) || !readable(e)) continue;
      for (const l of localHrefs(readText(e) ?? '', inPackage(pkg, e.name))) links.push({ part: e.name, ...l, shown: showTarget(l.target) });
    }
    if (links.length) {
      const targets = uniq(links.map((l) => l.shown)).sort();
      const n = links.length;
      const pictures = links.filter((l) => l.picture).length;
      // What the links (not the pictures) point to: files, folders or both.
      const pointTo = uniq(links.filter((l) => !l.picture).map(linkPoints)).sort();
      const what = [
        n > pictures && (n - pictures === 1 ? `1 link points to ${pointsTo(pointTo)}` : `${n - pictures} links point to ${pointsTo(pointTo, true)}`),
        pictures && `${pictures === 1 ? '1 picture keeps the path of the file it was' : `${pictures} pictures keep the paths of the files they were`} inserted from`,
      ].filter(Boolean).join(' and ');
      // What each link becomes: a file name, a folder's last part or ".".
      const shortTo = uniq(links.map(linkKind)).sort();
      warnings.push({
        type: 'local-file-links',
        message: `${what} on the computer this was made on (${targets.slice(0, 3).join(', ')}${targets.length > 3 ? ', ...' : ''}); "Remove everything" shortens ${n === 1 ? 'it' : 'them'} ${shortenedTo(shortTo)}.`,
        parts: uniq(links.map((l) => l.part)),
        names: [],
        count: n,
        pictures,
        shortTo,
        pointTo,
        targets,
        links,
      });
    }
  }

  const macros = pkg.zip.entries.filter((e) => MACRO_PARTS.test(e.name) && !e.name.endsWith('/')).map((e) => e.name);
  if (macros.length) warnings.push({ type: 'odf-macros', message: 'The file has macros (Basic or scripts); metaset keeps them.', parts: macros, names: [], count: macros.length });

  {
    const parts = [];
    const printers = [];
    for (const e of pkg.zip.entries) {
      if (!SETTINGS_PARTS.test(e.name) || !readable(e)) continue;
      const text = readText(e);
      const p = text == null ? { found: false } : printerItems(text);
      if (!p.found) continue;
      parts.push(e.name);
      printers.push(...p.printers);
    }
    if (parts.length) warnings.push({ type: 'printer', message: 'settings.xml names the printer and keeps its driver setup.', parts: uniq(parts), printers: uniq(printers), names: [] });
  }
  const settings = pkg.get('settings.xml');
  if (readable(settings)) {
    const text = readText(settings);
    const sources = text == null ? [] : mergeSources(text);
    if (sources.length) warnings.push({ type: 'odf-mail-merge', message: 'settings.xml names the data source of a mail merge; metaset keeps it.', parts: ['settings.xml'], sources, names: [] });
  }

  const thumbs = pkg.zip.entries.filter((e) => THUMBNAILS.test(e.name)).map((e) => e.name);
  if (thumbs.length) warnings.push({ type: 'thumbnail', message: 'The package has a thumbnail picture of the first page.', parts: thumbs, names: [] });
  warnings.push(...mediaWarnings(pkg, PICTURE_PARTS));

  const sig = pkg.zip.entries.filter((e) => SIGNATURES.test(e.name)).map((e) => e.name);
  if (sig.length) warnings.push({ type: 'odf-signature', message: 'The file is digitally signed; a new copy leaves the signature out.', parts: sig, names: [], dropped: true });
  const locked = [...pkg.encrypted].filter((n) => n !== 'meta.xml');
  if (locked.length) warnings.push({ type: 'odf-encrypted', message: 'The file is password-protected; its text, comments and tracked changes can\'t be read.', parts: locked, names: [] });

  return { kind: pkg.kind, mimetype: pkg.mimetype, type: pkg.type, values, extra, hasMeta: !!metaEntry, warnings };
}

// ---------------------------------------------------------------- write

/**
 * A new copy of an ODF package.
 *   changes: { key: string | null } with the keys readOdfMetadata gives
 *     (null or '' removes the field; dates are ISO 8601).
 *   options: {
 *     removeAll,             // meta.xml keeps only its statistics; comments and
 *                            // tracked changes say "Author" unless a name is given
 *     commentAuthors,        // a name to put on every comment
 *     trackedChangeAuthors,  // a name to put on every tracked change
 *     removeThumbnail,       // leave out Thumbnails/ and its manifest entries
 *     keepImageMeta,         // keep camera data in pictures
 *     shortenLocalLinks,     // links to local files keep only the file name
 *                            // (default: removeAll)
 *   }
 * Every save leaves out the printer in settings.xml (also in that of an
 * embedded object) and the digital
 * signature, which the new copy would break anyway.
 */
export function writeOdfMetadata(bytes, changes = {}, options = {}) {
  const removeAll = !!options.removeAll;
  const shorten = options.shortenLocalLinks ?? removeAll;
  const name = (key) => {
    const v = options[key];
    if (v == null || v === false) return removeAll ? 'Author' : null;
    const n = typeof v === 'string' ? cleanText(v).trim() : '';
    if (!n) throw new OfficeError(`${key}: the name to put in place of the old ones`);
    return n;
  };
  const commentName = name('commentAuthors');
  const trackName = name('trackedChangeAuthors');
  const pkg = openOdf(bytes);
  const readable = (e) => e && !pkg.encrypted.has(e.name);
  const replaced = new Map(); // name -> bytes
  const removed = new Set();
  const added = [];
  const touches = Object.values(changes ?? {}).some((v) => v !== undefined);

  // meta.xml
  const metaEntry = pkg.get('meta.xml');
  if (!metaEntry || readable(metaEntry)) {
    let root = null;
    if (metaEntry) {
      try {
        root = parseXml(decodeXmlBytes(metaEntry.read()));
      } catch (err) {
        if (err instanceof ZipLimitError) throw err;
        root = null; // damaged: kept unless something changes, then written anew
      }
    }
    if (touches || (metaEntry && removeAll)) {
      const version = /(?:^|\s)(?:[\w.-]+:)?version\s*=\s*"([^"]*)"/.exec(/<(?:[\w.-]+:)?manifest(?=[\s>])[^>]*>/.exec(pkg.manifest ?? '')?.[0] ?? '')?.[1] ?? '1.2';
      const tree = root ?? newMetaRoot(version);
      editMeta(tree, changes, removeAll || !root);
      const out = utf8.encode(XML_DECL + serializeXml(tree));
      if (!metaEntry) {
        const any = elements(officeMeta(tree)).length;
        if (any) {
          replaced.set('meta.xml', out);
          added.push('meta.xml');
        }
      } else if (touches || removeAll) replaced.set('meta.xml', out);
    }
  }

  // Names on comments and tracked changes.
  if (commentName || trackName) {
    for (const e of pkg.zip.entries) {
      if (!NAME_PARTS.test(e.name) || !readable(e) || replaced.has(e.name)) continue;
      const text = readText(e);
      if (text == null) continue;
      let next = text;
      if (commentName) next = renameBlocks(next, ANNOTATION, commentName);
      if (trackName) next = renameBlocks(next, CHANGE_INFO, trackName);
      if (next !== text) replaced.set(e.name, encodeLike(e.read(), next));
    }
  }

  // Embedded objects: only with "Remove everything", at any depth. Their
  // meta.xml keeps its statistics, their comments and tracked changes say "Author".
  if (removeAll) {
    for (const e of pkg.zip.entries) {
      if (!readable(e) || replaced.has(e.name)) continue;
      if (objectMetaDir(pkg, e.name)) {
        let root = null;
        try {
          root = parseXml(decodeXmlBytes(e.read()));
        } catch (err) {
          if (err instanceof ZipLimitError) throw err;
        }
        const tree = root ?? newMetaRoot('1.2');
        editMeta(tree, {}, true);
        replaced.set(e.name, utf8.encode(XML_DECL + serializeXml(tree)));
      } else if (objectNameDir(pkg, e.name)) {
        const text = readText(e);
        if (text == null) continue;
        const next = renameBlocks(renameBlocks(text, ANNOTATION, NO_NAME), CHANGE_INFO, NO_NAME);
        if (next !== text) replaced.set(e.name, encodeLike(e.read(), next));
      }
    }
  }

  // Links to local files: only their xlink:href (a DDE link's dde-topic, a
  // database's database-name, the topic in a DDE() call or the address in a
  // HYPERLINK() call of a formula) changes.
  if (shorten) {
    for (const e of pkg.zip.entries) {
      if (!linkParts(pkg, e.name) || !readable(e)) continue;
      const text = replaced.has(e.name) ? decodeXmlBytes(replaced.get(e.name)) : readText(e);
      if (text == null) continue;
      const next = shortenHrefs(text, inPackage(pkg, e.name));
      if (next !== text) replaced.set(e.name, encodeLike(e.read(), next));
    }
  }

  // The printer, in settings.xml and in that of each embedded object.
  for (const e of pkg.zip.entries) {
    if (!SETTINGS_PARTS.test(e.name) || !readable(e) || replaced.has(e.name)) continue;
    const text = readText(e);
    if (text == null) continue;
    const next = withoutPrinter(text);
    if (next !== text) replaced.set(e.name, encodeLike(e.read(), next));
  }

  if (options.removeThumbnail) for (const e of pkg.zip.entries) if (THUMBNAILS.test(e.name)) removed.add(e.name);
  for (const e of pkg.zip.entries) if (SIGNATURES.test(e.name)) removed.add(e.name);
  // ODF names are case-sensitive: Pictures/Photo.png and Pictures/photo.png
  // are two pictures, each cleaned on its own.
  if (!options.keepImageMeta) cleanPictures(pkg, PICTURE_PARTS, removed, replaced, (name) => name);

  // The manifest lists every part: none for a part left out, one for meta.xml when it is new.
  if (pkg.manifest != null && readable(pkg.get(MANIFEST)) && (removed.size || added.length)) {
    const thumbsGone = options.removeThumbnail;
    let man = pkg.manifest.replace(new RegExp(`[ \\t]*${FILE_ENTRY.source}[ \\t]*\\r?\\n?`, 'g'), (whole, _p, attrs) => {
      const m = fullPath(attrs);
      const path = m ? unescapeXml(m[1] ?? m[2]) : null;
      if (path && (removed.has(path) || (thumbsGone && /^Thumbnails\/?$/i.test(path)))) return '';
      return whole;
    });
    if (added.includes('meta.xml') && !/full-path\s*=\s*["']meta\.xml["']/.test(man)) {
      const prefix = /<((?:[\w.-]+:)?)manifest(?=[\s>])/.exec(man)?.[1] ?? 'manifest:';
      man = man.replace(new RegExp(`</${prefix.replace(/[.]/g, '\\.')}manifest\\s*>`), (end) => ` <${prefix}file-entry ${prefix}full-path="meta.xml" ${prefix}media-type="text/xml"/>\n${end}`);
    }
    if (man !== pkg.manifest) replaced.set(MANIFEST, encodeLike(pkg.get(MANIFEST).read(), man));
  }

  // Assemble: mimetype first and stored, then the original order, new parts last.
  const items = [];
  const mt = pkg.get('mimetype');
  if (mt) {
    // Copied only when it already is as ODF wants it: first, stored, no extra
    // field in either header (so the type starts at byte 38) and no data descriptor.
    const plain = mt === pkg.zip.entries[0] && mt.method === 0 && !mt.extra?.length
      && mt.dataOffset === mt.localOffset + 30 + mt.nameBytes.length && !(mt.flags & 0x09);
    items.push(plain ? { entry: mt } : { name: 'mimetype', data: utf8.encode(pkg.mimetype ?? ''), method: 0, time: mt.time, date: mt.date });
  }
  const seen = new Set(['mimetype']);
  for (const e of pkg.zip.entries) {
    if (e.name === 'mimetype' || removed.has(e.name)) continue;
    if (replaced.has(e.name)) {
      if (seen.has(e.name)) continue;
      seen.add(e.name);
      items.push({ name: e.name, data: replaced.get(e.name), method: 8, time: e.time, date: e.date });
    } else items.push({ entry: e });
  }
  for (const n of added) if (!seen.has(n)) items.push({ name: n, data: replaced.get(n), method: 8 });
  return writeZip(items, pkg.bytes);
}
