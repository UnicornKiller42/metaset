// PDF text strings and dates: decoding what files carry, encoding what we write.

import { PDFString } from './objects.js';

// PDFDocEncoding code points that differ from Latin-1 (PDF 32000-1, D.3).
export const PDFDOC_DIFF = {
  0x18: 0x02d8, 0x19: 0x02c7, 0x1a: 0x02c6, 0x1b: 0x02d9, 0x1c: 0x02dd, 0x1d: 0x02db, 0x1e: 0x02da, 0x1f: 0x02dc,
  0x80: 0x2022, 0x81: 0x2020, 0x82: 0x2021, 0x83: 0x2026, 0x84: 0x2014, 0x85: 0x2013, 0x86: 0x0192, 0x87: 0x2044,
  0x88: 0x2039, 0x89: 0x203a, 0x8a: 0x2212, 0x8b: 0x2030, 0x8c: 0x201e, 0x8d: 0x201c, 0x8e: 0x201d, 0x8f: 0x2018,
  0x90: 0x2019, 0x91: 0x201a, 0x92: 0x2122, 0x93: 0xfb01, 0x94: 0xfb02, 0x95: 0x0141, 0x96: 0x0152, 0x97: 0x0160,
  0x98: 0x0178, 0x99: 0x017d, 0x9a: 0x0131, 0x9b: 0x0142, 0x9c: 0x0153, 0x9d: 0x0161, 0x9e: 0x017e, 0xa0: 0x20ac,
};

// Decode the bytes of a PDF text string: UTF-16BE after FE FF (language
// escape sequences removed), UTF-16LE after FF FE (seen in the wild),
// UTF-8 after EF BB BF (PDF 2.0), PDFDocEncoding otherwise.
export function decodeText(bytes) {
  if (bytes instanceof PDFString) bytes = bytes.bytes;
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    let s = '';
    for (let i = 2; i + 1 < bytes.length; i += 2) s += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
    return s.replace(/\x1b[^\x1b]*\x1b/g, '');
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    let s = '';
    for (let i = 2; i + 1 < bytes.length; i += 2) s += String.fromCharCode(bytes[i] | (bytes[i + 1] << 8));
    return s;
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.subarray(3));
  }
  let s = '';
  for (let i = 0; i < bytes.length; i++) s += String.fromCharCode(PDFDOC_DIFF[bytes[i]] ?? bytes[i]);
  return s;
}

// Encode a JS string as a PDF text string: a literal string when it is
// plain printable ASCII, else UTF-16BE with a byte order mark, as hex.
export function encodeText(str) {
  str = String(str);
  if (/^[\x20-\x7e\t\n\r]*$/.test(str)) {
    const b = new Uint8Array(str.length);
    for (let i = 0; i < str.length; i++) b[i] = str.charCodeAt(i);
    return new PDFString(b, false);
  }
  const b = new Uint8Array(2 + str.length * 2);
  b[0] = 0xfe;
  b[1] = 0xff;
  for (let i = 0; i < str.length; i++) {
    const c = str.charCodeAt(i); // UTF-16 code units, surrogate pairs included
    b[2 + 2 * i] = c >> 8;
    b[3 + 2 * i] = c & 0xff;
  }
  return new PDFString(b, true);
}

// ---------------------------------------------------------------- dates
//
// A date is held as parts: { y, mo, d, h, mi, s, tz } with tz 'Z', '+HH:MM',
// '-HH:MM' or null (no zone given). Missing parts default as the PDF spec
// says (month and day 1, time 0).

const pad = (n, w = 2) => String(n).padStart(w, '0');

// Milliseconds since 1970 for a UTC clock time, month 1 to 12. Date.UTC
// reads a year from 0 to 99 as 1900 to 1999, so 0001-01-01 (.NET's empty
// date) would become 1901; setUTCFullYear takes the year as written.
export function utcMs(y, mo, d, h = 0, mi = 0, s = 0) {
  const t = new Date(0);
  t.setUTCFullYear(y, mo - 1, d);
  t.setUTCHours(h, mi, s, 0);
  return t.getTime();
}

// Whether parts name a real clock time on a day the month has: Date.UTC
// moves 30 February to 2 March, and every date shown or written goes
// through it. Years go by their place in the 400-year cycle (Date.UTC reads
// 0-99 as 1900-1999).
const realDate = (p) =>
  p.mo >= 1 && p.mo <= 12 && p.d >= 1 && p.h <= 23 && p.mi <= 59 && p.s <= 59 &&
  p.d <= new Date(Date.UTC(2000 + (p.y % 400), p.mo, 0)).getUTCDate();

// D:YYYYMMDDHHmmSSOHH'mm' (every part after the year optional; lenient
// about the apostrophes and a missing D:). null when it isn't a date.
// Two forms apps wrote by mistake are read too: seconds with a fraction
// (D:20240203101112.123+01'00'), and old Acrobat's year 2000 problem, which
// wrote "19" and the years since 1900, so 2001 became D:19101... (a
// five-digit year, 1900 plus its last three digits).
export function parsePdfDate(str) {
  if (typeof str !== 'string') return null;
  // Trimmed first, and no two whitespace runs side by side in the pattern:
  // they made a date followed by 100,000 spaces take seconds to reject.
  const m = /^(?:D:)?\s*(\d{4}|19[12]\d\d)(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?([.,]\d{1,9})?(?:\s*([Zz+-])\s*(?:'\s*)?(?:(\d{1,2})'?\s*(?:(\d{2})'?)?)?)?$/.exec(str.trim());
  if (!m) return null;
  const [, y, mo = '01', d = '01', h = '00', mi = '00', s, frac, sign, oh, om] = m;
  // A fraction only after the seconds.
  if (frac && s === undefined) return null;
  const year = y.length === 5 ? 1900 + +y.slice(2) : +y;
  const parts = { y: year, mo: +mo, d: +d, h: +h, mi: +mi, s: +(s ?? 0), tz: null };
  if (!realDate(parts)) return null;
  if (sign) {
    const zh = +(oh ?? 0);
    const zm = +(om ?? 0);
    if (zh > 23 || zm > 59) return null;
    if (sign === 'Z' || sign === 'z') parts.tz = 'Z';
    else parts.tz = `${sign}${pad(zh)}:${pad(zm)}`;
  }
  return parts;
}

// Whether a PDF date is in one of the mistaken forms parsePdfDate reads
// (a fraction of a second, or the five-digit year): other readers show
// them wrong or not at all, so a saved copy writes them the standard way.
export const isOddPdfDate = (str) =>
  parsePdfDate(str) !== null && !/^(?:D:)?\s*(?:\d\d){2,7}(?![\d.,])/.test(str.trim());

// ISO 8601 (also what XMP uses): YYYY[-MM[-DD[THH:MM[:SS[.fff]][zone]]]].
export function parseIsoDate(str) {
  if (typeof str !== 'string') return null;
  const m = /^(\d{4})(?:-(\d{2})(?:-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:[.,]\d+)?)?\s*(Z|[+-]\d{2}(?::?\d{2})?)?)?)?)?$/i.exec(str.trim());
  if (!m) return null;
  const [, y, mo = '01', d = '01', h = '00', mi = '00', s = '00', zone] = m;
  const parts = { y: +y, mo: +mo, d: +d, h: +h, mi: +mi, s: +s, tz: null };
  if (!realDate(parts)) return null;
  if (zone) {
    if (/^z$/i.test(zone)) parts.tz = 'Z';
    else {
      const z = /^([+-])(\d{2}):?(\d{2})?$/.exec(zone);
      if (+z[2] > 23 || +(z[3] ?? 0) > 59) return null;
      parts.tz = `${z[1]}${z[2]}:${z[3] ?? '00'}`;
    }
  }
  return parts;
}

// Parts from a JS Date, in the local time zone of the runtime (as apps write).
export function partsFromDate(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return null;
  const off = -date.getTimezoneOffset();
  const sign = off >= 0 ? '+' : '-';
  const a = Math.abs(off);
  return {
    y: date.getFullYear(), mo: date.getMonth() + 1, d: date.getDate(),
    h: date.getHours(), mi: date.getMinutes(), s: date.getSeconds(),
    tz: `${sign}${pad(Math.floor(a / 60))}:${pad(a % 60)}`,
  };
}

// Accepts a Date, an ISO string or a PDF date string.
export function toDateParts(v) {
  if (v instanceof Date) return partsFromDate(v);
  if (typeof v !== 'string') return null;
  return /^\s*D:/.test(v) ? parsePdfDate(v) : parseIsoDate(v) ?? parsePdfDate(v);
}

export function partsToIso(p) {
  const base = `${pad(p.y, 4)}-${pad(p.mo)}-${pad(p.d)}T${pad(p.h)}:${pad(p.mi)}:${pad(p.s)}`;
  return p.tz ? base + p.tz : base;
}

// How apps write a PDF date (all read back by parsePdfDate and pdf.js):
//   standard     D:20240203101112+01'00', UTC as D:20240203101112Z (the spec's form)
//   quartz       macOS Quartz: always UTC, as D:20240203091112Z00'00'
//   skia         Chrome (Skia): always UTC, as D:20240203091112+00'00'
//   word         Microsoft Word: local offset +01'00', UTC as +00'00'
//   libreoffice  LibreOffice: offset without the last apostrophe, +01'00;
//                at offset zero it writes the stray form Z'
export const DATE_STYLES = ['standard', 'quartz', 'skia', 'word', 'libreoffice'];

const offsetMinutes = (tz) => (tz === 'Z' ? 0 : (tz[0] === '-' ? -1 : 1) * (+tz.slice(1, 3) * 60 + +tz.slice(4, 6)));

// The same moment as UTC parts (a date without a zone keeps its clock time).
export function partsToUtc(p) {
  if (!p.tz) return { ...p, tz: 'Z' };
  const ms = utcMs(p.y, p.mo, p.d, p.h, p.mi, p.s) - offsetMinutes(p.tz) * 60000;
  const d = new Date(ms);
  return {
    y: d.getUTCFullYear(), mo: d.getUTCMonth() + 1, d: d.getUTCDate(),
    h: d.getUTCHours(), mi: d.getUTCMinutes(), s: d.getUTCSeconds(), tz: 'Z',
  };
}

export function partsToPdf(p, style = 'standard') {
  if (style === 'quartz' || style === 'skia') {
    // A PDF date has four digits for the year, so a moment that falls
    // before the year 0 or after 9999 in UTC is written in its own zone.
    const u = partsToUtc(p);
    if (u.y >= 0 && u.y <= 9999) p = u;
    else style = 'standard';
  }
  const base = `D:${pad(p.y, 4)}${pad(p.mo)}${pad(p.d)}${pad(p.h)}${pad(p.mi)}${pad(p.s)}`;
  if (!p.tz) return base;
  const zero = p.tz === 'Z' || offsetMinutes(p.tz) === 0;
  const hh = p.tz === 'Z' ? '00' : p.tz.slice(1, 3);
  const mm = p.tz === 'Z' ? '00' : p.tz.slice(4, 6);
  const sign = p.tz === 'Z' ? '+' : p.tz[0];
  switch (style) {
    case 'quartz':
      return `${base}Z00'00'`;
    case 'skia':
      return `${base}+00'00'`;
    case 'word':
      return zero ? `${base}+00'00'` : `${base}${sign}${hh}'${mm}'`;
    case 'libreoffice':
      return zero ? `${base}Z'` : `${base}${sign}${hh}'${mm}`;
    default:
      if (p.tz === 'Z') return `${base}Z`;
      return `${base}${sign}${hh}'${mm}'`;
  }
}

// A PDF date string as ISO 8601 with its offset, or null.
export function pdfDateToIso(str) {
  const p = parsePdfDate(str);
  return p ? partsToIso(p) : null;
}
