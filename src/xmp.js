// XMP packets: reading the fields metaset cares about, and writing a fresh
// packet that matches the Info dictionary.

export const NS = {
  x: 'adobe:ns:meta/',
  rdf: 'http://www.w3.org/1999/02/22-rdf-syntax-ns#',
  dc: 'http://purl.org/dc/elements/1.1/',
  pdf: 'http://ns.adobe.com/pdf/1.3/',
  xmp: 'http://ns.adobe.com/xap/1.0/',
  xmpMM: 'http://ns.adobe.com/xap/1.0/mm/',
  // Illustrator's paged-text, graphics and dimensions schemas: named so the
  // read-back check can leave their swatch numbers out (SKIP_XMP).
  xmpTPg: 'http://ns.adobe.com/xap/1.0/t/pg/',
  xmpG: 'http://ns.adobe.com/xap/1.0/g/',
  stDim: 'http://ns.adobe.com/xap/1.0/sType/Dimensions#',
  pdfx: 'http://ns.adobe.com/pdfx/1.3/',
  pdfaid: 'http://www.aiim.org/pdfa/ns/id/',
  pdfuaid: 'http://www.aiim.org/pdfua/ns/id/',
};
const PREFIX_OF = Object.fromEntries(Object.entries(NS).map(([p, u]) => [u, p]));
// Bound to xml by definition; needs no declaration.
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const EVT_NS = 'http://ns.adobe.com/xap/1.0/sType/ResourceEvent#';
const REF_NS = 'http://ns.adobe.com/xap/1.0/sType/ResourceRef#';

// ---------------------------------------------------------------- tiny XML reader

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
function unescapeXml(s) {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => {
    if (e[0] === '#') {
      const n = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      try {
        return String.fromCodePoint(n);
      } catch {
        return m;
      }
    }
    return ENTITIES[e] ?? m;
  });
}

export const XMP_MAX_DEPTH = 256;

// Elements as { name, attrs: Map, children: [element | string] }.
// A comment, processing instruction, CDATA section or DOCTYPE that is never
// closed runs to the end of the text: matched once, not retried from every
// later '<' (which made a packet of 100,000 '<!--' take seconds).
function parseXml(text) {
  text = text.replace(/\r\n?/g, '\n'); // line ends as an XML reader sees them
  const root = { name: '#root', attrs: new Map(), children: [] };
  const stack = [root];
  const re = /<!--[\s\S]*?(?:-->|$)|<\?[\s\S]*?(?:\?>|$)|<!\[CDATA\[([\s\S]*?)(?:\]\]>|$)|<!DOCTYPE[^>]*(?:>|$)|<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  let m;
  while ((m = re.exec(text))) {
    const top = stack[stack.length - 1];
    if (m[1] !== undefined) top.children.push(m[1]);
    else if (m[3]) {
      if (m[2]) {
        // closing tag: pop to the matching element
        for (let i = stack.length - 1; i > 0; i--) {
          if (stack[i].name === m[3]) {
            stack.length = i;
            break;
          }
        }
      } else {
        const attrs = new Map();
        for (const a of m[4].matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) attrs.set(a[1], unescapeXml(a[2] ?? a[3]));
        const el = { name: m[3], attrs, children: [] };
        top.children.push(el);
        if (!m[5]) {
          stack.push(el);
          if (stack.length > XMP_MAX_DEPTH + 1) throw new Error(`The XMP metadata has elements nested more than ${XMP_MAX_DEPTH} levels deep, far more than real metadata has.`);
        }
      }
    } else if (m[6] !== undefined) top.children.push(unescapeXml(m[6]));
  }
  return root;
}

const elements = (el) => el.children.filter((c) => typeof c === 'object');
const textOf = (el) => el.children.map((c) => (typeof c === 'string' ? c : textOf(c))).join('');

function* walk(el) {
  yield el;
  for (const c of elements(el)) yield* walk(c);
}

// ---------------------------------------------------------------- reading

// Struct fields that hold a word from a fixed list ("saved", "ReferenceStream"),
// not something about the author or the file. Names as qualify gives them
// (namespace URI and local name), so any prefix for these schemas matches.
const STRUCT_SKIP = new Set([`${EVT_NS}action`, `${EVT_NS}changed`, `${REF_NS}linkForm`, `${REF_NS}renditionClass`]);
// The same fields as written, for a prefix declared nowhere in the packet.
const STRUCT_SKIP_AS_WRITTEN = new Set(['stEvt:action', 'stEvt:changed', 'stRef:linkForm', 'stRef:renditionClass']);
const XML_LANG = `${XML_NS}lang`;

// The fields of an XMP packet, keyed by standard prefix (dc:title,
// xmp:CreateDate, ...). Language alternatives give the x-default (or first)
// entry; dc:creator gives an array. Unknown namespaces are kept under their
// namespace URI with the local name.
// named, when given, gets each struct property's values with the field that
// holds each: { 'xmpMM:Pantry': [['xmp:CreatorTool', 'Tool 5'], ...] }.
export function parseXmp(text, named = null) {
  const out = {};
  if (!text) return out;
  const root = parseXml(text);
  // Prefix -> namespace, from every declaration in the packet.
  const ns = new Map([['xml', XML_NS]]);
  for (const el of walk(root)) {
    for (const [k, v] of el.attrs) if (k.startsWith('xmlns:')) ns.set(k.slice(6), v);
  }
  // Element -> the declarations in scope there: a chain of the maps of the
  // elements that declare something, '' for the default namespace
  // (xmlns="..."), which an unprefixed element name takes and an attribute
  // name never does. A chain, not a copy per element, so a packet of many
  // declarations stays linear.
  const scopes = new Map();
  const scope = (el, up) => {
    let decl = null;
    for (const [k, v] of el.attrs) {
      if (k === 'xmlns') (decl ??= new Map()).set('', v || null);
      else if (k.startsWith('xmlns:')) (decl ??= new Map()).set(k.slice(6), v);
    }
    const here = decl ? { decl, up } : up;
    scopes.set(el, here);
    for (const c of elements(el)) scope(c, here);
  };
  scope(root, null);
  const lookup = (el, prefix) => {
    for (let s = el && scopes.get(el); s; s = s.up) if (s.decl.has(prefix)) return s.decl.get(prefix);
    return undefined;
  };
  // A name on el (an attribute's when attr is set) as prefix:local. A prefix
  // used outside any declaration of it takes the packet's.
  const qualify = (qname, el, attr = false) => {
    const i = qname.indexOf(':');
    const uri = i < 0 ? (attr ? null : lookup(el, '')) : (lookup(el, qname.slice(0, i)) ?? ns.get(qname.slice(0, i)));
    if (!uri) return null;
    const p = PREFIX_OF[uri];
    return p ? `${p}:${qname.slice(i + 1)}` : `${uri}${qname.slice(i + 1)}`;
  };
  // Declarations, and names in the RDF or XML namespace (rdf:about,
  // rdf:parseType, rdf:resource, xml:lang), under whatever prefix: syntax,
  // not fields.
  const isDecl = (k) => k === 'xmlns' || k.startsWith('xmlns:');
  const isSyntax = (k, el) => {
    if (isDecl(k)) return true;
    const q = qualify(k, el, true);
    return q != null && (q.startsWith('rdf:') || q.startsWith(XML_NS));
  };
  // The value of el's attribute whose resolved name is want, if any.
  const attrOf = (el, want) => {
    for (const [k, v] of el.attrs) if (!isDecl(k) && qualify(k, el, true) === want) return v;
    return undefined;
  };
  // Whether a name on el is one of the fixed-word struct fields.
  const isFixedWord = (qname, el, attr = false) => {
    const q = qualify(qname, el, attr);
    return q == null ? STRUCT_SKIP_AS_WRITTEN.has(qname) : STRUCT_SKIP.has(q);
  };
  // A struct (xmpMM:DerivedFrom, a History event, an Ingredients entry) as the
  // values of its fields, from attributes or child elements, at any depth;
  // null when el is a plain value. The field that holds a value is the
  // nearest element or attribute outside the RDF namespace (dc:creator for
  // the name in its rdf:li); prop is the property's own name, for named.
  const fieldAttrs = (el) => [...el.attrs].filter(([k]) => !isSyntax(k, el));
  const structValues = (el, prop) => {
    if (!elements(el).length && !fieldAttrs(el).length) return null;
    const vals = [];
    const pairs = named && (named[prop] ??= []);
    const push = (field, t) => {
      vals.push(t);
      pairs?.push([field, t]);
    };
    const visit = (e, depth, field) => {
      if (depth > XMP_MAX_DEPTH || isFixedWord(e.name, e)) return;
      const q = qualify(e.name, e) ?? e.name;
      if (!q.startsWith('rdf:')) field = q;
      // A value with qualifiers (a role, a language): rdf:value is the value.
      const value = attrOf(e, 'rdf:value') ?? elements(e).find((k) => qualify(k.name, k) === 'rdf:value');
      if (value !== undefined) {
        const t = typeof value === 'string' ? value : textOf(value);
        if (t.trim()) push(field, t);
        return;
      }
      for (const [k, v] of fieldAttrs(e)) if (!isFixedWord(k, e, true) && v.trim()) push(qualify(k, e, true) ?? k, v);
      const kids = elements(e);
      if (!kids.length) {
        const t = attrOf(e, 'rdf:resource') ?? (e === el ? '' : textOf(e));
        if (t.trim()) push(field, t);
      }
      for (const k of kids) visit(k, depth + 1, field);
    };
    visit(el, 0, prop);
    return vals;
  };
  // A plain value: an array item's text, or a property's rdf:resource or
  // text. named gets it too, under the property's own name, so a path an
  // earlier packet wrote as plain text counts like one in a struct.
  const plainValue = (el, prop, resource = false) => {
    const t = (resource ? attrOf(el, 'rdf:resource') : undefined) ?? textOf(el);
    if (named && t.trim()) (named[prop] ??= []).push([prop, t]);
    return t;
  };
  // An array item with qualifiers (rdf:parseType="Resource", or an
  // rdf:Description inside it) holds its text in rdf:value; the qualifiers
  // beside it (a role, a language) are not part of the text.
  const qualified = (li) => {
    const kids = elements(li);
    return kids.length === 1 && qualify(kids[0].name, kids[0]) === 'rdf:Description' ? kids[0] : li;
  };
  const itemText = (li) => {
    const e = qualified(li);
    const value = attrOf(e, 'rdf:value') ?? elements(e).find((k) => qualify(k.name, k) === 'rdf:value');
    if (value === undefined) return textOf(li);
    return typeof value === 'string' ? value : textOf(value);
  };
  const itemLang = (li) => {
    const e = qualified(li);
    const value = elements(e).find((k) => qualify(k.name, k) === 'rdf:value');
    return attrOf(li, XML_LANG) ?? attrOf(e, XML_LANG) ?? (value && attrOf(value, XML_LANG));
  };
  // The top-level descriptions: each rdf:Description right under an rdf:RDF,
  // or, in a packet that leaves rdf:RDF out, each one inside no other one,
  // so its fields still show. One nested in a property (inside an rdf:li
  // item, or a struct such as xmpMM:DerivedFrom) belongs to that property
  // and is read with it, by structValues or itemText; its fields are not
  // fields of the file, even when the property sits straight under rdf:RDF.
  const tops = [];
  const findTops = (el) => {
    for (const c of elements(el)) {
      const q = qualify(c.name, c);
      if (q === 'rdf:RDF') tops.push(...elements(c).filter((d) => qualify(d.name, d) === 'rdf:Description'));
      else if (q === 'rdf:Description') tops.push(c);
      else findTops(c);
    }
  };
  findTops(root);
  for (const el of tops) {
    for (const [k, v] of el.attrs) {
      if (isSyntax(k, el)) continue;
      const q = qualify(k, el, true);
      if (q && !(q in out)) out[q] = v;
    }
    for (const prop of elements(el)) {
      const q = qualify(prop.name, prop);
      if (!q || q in out) continue;
      const kids = elements(prop);
      const container = kids.find((k) => ['rdf:Alt', 'rdf:Seq', 'rdf:Bag'].includes(qualify(k.name, k)));
      if (container) {
        const items = elements(container).filter((k) => qualify(k.name, k) === 'rdf:li');
        if (qualify(container.name, container) === 'rdf:Alt') {
          const def = items.find((li) => itemLang(li) === 'x-default') ?? items[0];
          out[q] = def ? itemText(def) : '';
        } else out[q] = items.flatMap((li) => structValues(li, q) ?? [plainValue(li, q)]);
      } else if (!kids.length && !fieldAttrs(prop).length) {
        out[q] = plainValue(prop, q, true);
      } else out[q] = structValues(prop, q);
    }
  }
  return out;
}

// Bytes of a metadata stream as text (UTF-8 unless a UTF-16 mark says otherwise).
export function decodeXmpBytes(bytes) {
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  return new TextDecoder('utf-8').decode(bytes);
}

// ---------------------------------------------------------------- writing

// XML 1.0 can't carry most control characters; drop them.
function escapeXml(s) {
  return String(s)
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\r/g, '&#13;'); // a bare one would be read as a line feed
}

export const isXmlName = (s) => /^[A-Za-z_][A-Za-z0-9_.-]*$/.test(s) && !/^xml/i.test(s);

export function uuid() {
  const b = new Uint8Array(16);
  globalThis.crypto.getRandomValues(b);
  b[6] = (b[6] & 0x0f) | 0x40;
  b[8] = (b[8] & 0x3f) | 0x80;
  const h = [...b].map((x) => x.toString(16).padStart(2, '0')).join('');
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}`;
}

// A complete XMP packet. f holds plain strings (dates already ISO 8601):
// { title, author, subject, keywords, producer, creatorTool, createDate,
//   modifyDate, metadataDate, trapped, documentId, instanceId,
//   custom: { key: value }, pdfaid: { part, conformance, rev, amd },
//   pdfuaid: { part, rev, amd } }.
export function buildXmp(f) {
  const props = [];
  const simple = (q, v) => v != null && props.push(`   <${q}>${escapeXml(v)}</${q}>`);
  const alt = (q, v) =>
    v != null && props.push(`   <${q}>\n    <rdf:Alt>\n     <rdf:li xml:lang="x-default">${escapeXml(v)}</rdf:li>\n    </rdf:Alt>\n   </${q}>`);
  simple('dc:format', 'application/pdf');
  alt('dc:title', f.title);
  if (f.author != null) props.push(`   <dc:creator>\n    <rdf:Seq>\n     <rdf:li>${escapeXml(f.author)}</rdf:li>\n    </rdf:Seq>\n   </dc:creator>`);
  alt('dc:description', f.subject);
  simple('pdf:Keywords', f.keywords);
  simple('pdf:Producer', f.producer);
  simple('pdf:Trapped', f.trapped);
  simple('xmp:CreatorTool', f.creatorTool);
  simple('xmp:CreateDate', f.createDate);
  simple('xmp:ModifyDate', f.modifyDate);
  simple('xmp:MetadataDate', f.metadataDate);
  simple('xmpMM:DocumentID', f.documentId);
  simple('xmpMM:InstanceID', f.instanceId);
  for (const [k, v] of Object.entries(f.custom ?? {})) if (isXmlName(k)) simple(`pdfx:${k}`, v);
  for (const p of ['pdfaid', 'pdfuaid']) {
    if (!f[p]?.part) continue;
    for (const k of ['part', 'conformance', 'rev', 'amd']) simple(`${p}:${k}`, f[p][k]);
  }
  const used = ['dc', 'pdf', 'xmp', 'xmpMM', 'pdfx', 'pdfaid', 'pdfuaid'].filter((p) => props.some((l) => l.includes(`<${p}:`)));
  const decls = used.map((p) => `\n    xmlns:${p}="${NS[p]}"`).join('');
  const body = [
    '<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>',
    '<x:xmpmeta xmlns:x="adobe:ns:meta/">',
    ' <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">',
    `  <rdf:Description rdf:about=""${decls}>`,
    ...props,
    '  </rdf:Description>',
    ' </rdf:RDF>',
    '</x:xmpmeta>',
  ].join('\n');
  // Room to edit in place, as XMP writers leave.
  const padding = `${' '.repeat(99)}\n`.repeat(20);
  return `${body}\n${padding}<?xpacket end="w"?>`;
}
