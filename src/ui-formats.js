// One shape for every file kind the UI opens:
//   { kind, values, raw, extra, flags, notes, write(changes), reread(bytes) }
// values: { key: string } with dates as ISO 8601 (keys match ui-model's fields)
// raw:    the values as stored, for the "old values are gone" check
// extra:  [[label, value]] further stored values to look for (e.g. XMP)

import { readMetadata, writeMetadata, EncryptedPDFError, PDFError } from './pdf.js';
import { pointsTo, removeAllDoes, shortenedTo } from './local-paths.js';

export class UnsupportedError extends Error {}
export class OfficeComingSoon extends Error {}
export class CutOffError extends Error {}

// Add-ins (.xlam, .ppam) are a workbook or presentation like the others,
// whose main part has the add-in content type.
const OFFICE_EXT = /\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|xlam|pptx|pptm|potx|potm|ppsx|ppsm|ppam)$/i;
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

// OpenDocument: .odt, .ods, .odp, .odg (drawings), their templates (.ott,
// .ots, .otp, .otg) and master documents (.odm, .otm). Its first zip entry
// is "mimetype", stored, so the type shows in the first bytes whatever the
// file is called.
const ODF_EXT = /\.(odt|ods|odp|odg|ott|ots|otp|otg|odm|otm)$/i;
// Other OpenDocument files, which metaset refuses: what each is, by the
// end of its type and by its ending.
const OTHER_ODF = [
  ['database', 'odb', 'database (.odb)'],
  ['chart', 'odc', 'chart (.odc)'],
  ['chart-template', 'otc', 'chart template (.otc)'],
  ['formula', 'odf', 'formula (.odf)'],
  ['formula-template', 'otf', 'formula template (.otf)'],
  ['image', 'odi', 'image (.odi)'],
  ['image-template', 'oti', 'image template (.oti)'],
  ['text-web', 'oth', 'HTML template (.oth)'],
];
const OTHER_ODF_EXT = /\.(odb|odc|otc|odf|otf|odi|oti|oth)$/i;
const otherOdf = (type, name) => {
  const sub = /^application\/vnd\.oasis\.opendocument\.(.+)$/.exec(type ?? '')?.[1];
  const ext = OTHER_ODF_EXT.exec(name)?.[1].toLowerCase();
  return OTHER_ODF.find(([s, e]) => (sub ? s === sub : e === ext))?.[2] ?? null;
};
export class OtherOdfError extends UnsupportedError {
  constructor(what) {
    super('other-odf');
    this.what = what;
  }
}
const ODF_KINDS = new Set(['odt', 'ods', 'odp', 'odg']);
const ODF_KIND = (name) => (/\.o[dt]s$/i.test(name) ? 'ods' : /\.o[dt]p$/i.test(name) ? 'odp' : /\.o[dt]g$/i.test(name) ? 'odg' : 'odt');
const isOdf = (b) => isZip(b) && b.length >= 38 + 35
  && String.fromCharCode(...b.subarray(30, 38)) === 'mimetype'
  && String.fromCharCode(...b.subarray(38, 73)) === 'application/vnd.oasis.opendocument.';

// Flat OpenDocument: the whole document as one XML file (.fodt, .fods,
// .fodp, .fodg), which LibreOffice saves for version control. metaset
// doesn't write those, so they are refused with a way out. A drawing
// (.fodg) gets its own line, which names LibreOffice Draw and .odg.
const FLAT_ODF_EXT = /\.fod[tspg]$/i;
const head = (b) => new TextDecoder().decode(b.subarray(0, 4096));
const isFlatOdf = (b) => /<office:document[\s>]/.test(head(b));
const isFlatDrawing = (name, b) => /\.fodg$/i.test(name)
  || /office:mimetype\s*=\s*["']application\/vnd\.oasis\.opendocument\.graphics/.test(head(b));

export function detectKind(name, bytes) {
  if (isPdf(bytes)) return 'pdf';
  if (!isZip(bytes) && (FLAT_ODF_EXT.test(name) || isFlatOdf(bytes))) {
    throw new UnsupportedError(isFlatDrawing(name, bytes) ? 'flat-odg' : 'flat-odf');
  }
  if (isOdf(bytes)) return 'odf';
  if (isZip(bytes) && OFFICE_EXT.test(name)) return 'office';
  if (ODF_EXT.test(name) || (isZip(bytes) && OTHER_ODF_EXT.test(name))) return 'odf';
  if (/\.pdf$/i.test(name)) return 'pdf';
  if (OFFICE_EXT.test(name)) return 'office';
  if (/\.(doc|xls|ppt)$/i.test(name)) throw new UnsupportedError('old-office');
  throw new UnsupportedError('unknown');
}

// ---------------------------------------------------------------- PDF

const PDF_LABELS = { CreationDate: 'Created', ModDate: 'Last changed', Creator: 'Made with', Producer: 'PDF made by' };

// A note for values that only an earlier saved version inside the file holds,
// in parts: text, and { old } for each old value, which the note quotes. The
// page marks the values from these parts, so a value holding a quote mark is
// still marked whole.
export function olderNoteParts(older) {
  if (!older?.length) return null;
  const isDate = (o) => /Date$/.test(o.key);
  const named = older.filter((o) => !isDate(o));
  const items = named.slice(0, 3).map((o) => [`${PDF_LABELS[o.key] ?? o.key} `, '“', { old: String(o.value) }, '”']);
  if (named.length > 3) items.push([`${named.length - 3} more`]);
  const dates = older.length - named.length;
  if (dates) items.push([dates === 1 ? 'an older date' : 'older dates']);
  const list = items.flatMap((item, i) => [i === 0 ? '' : i === items.length - 1 ? ' and ' : ', ', ...item]);
  return ['This file was changed after it was first saved, and the earlier version is still inside it. Any PDF tool can read its old details: ',
    ...list, '. A new copy from metaset leaves the earlier versions out.'];
}

// The same note as plain text.
export function olderNote(older) {
  return olderNoteParts(older)?.map((x) => (typeof x === 'string' ? x : x.old)).join('') ?? null;
}

function pdfView(meta) {
  const older = meta.older ?? [];
  const note = olderNote(older);
  const hidden = hiddenNotes(meta.warnings, 'pdf');
  return {
    values: { ...meta.info },
    raw: { ...meta.raw },
    extra: Object.entries(meta.xmpFields ?? {}),
    older,
    flags: { encrypted: meta.encrypted, signed: meta.signed },
    facts: { pages: meta.pageCount, version: meta.pdfVersion, revisions: meta.revisions },
    notes: [...(note ? [note] : []), ...hidden.map((n) => n.text)],
    hidden,
  };
}

function openPdf(bytes) {
  const meta = readMetadata(bytes);
  if (meta.cutOff) throw new CutOffError();
  return {
    kind: 'pdf',
    ...pdfView(meta),
    // changes.write: a preset's file-level options (header, XMP, date style...).
    // changes.fixes: the ticked fixes under the notes, see fixOptions.
    write: (changes) => writeMetadata(bytes, {
      ...(changes.removeAll ? { removeAll: true } : changes.write ?? {}),
      info: changes.info,
      ...fixOptions('pdf', changes.fixes),
    }),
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

// ---------------------------------------------------------------- hidden names
// Notes for what else in a file can name people or tell its history, from
// readOfficeMetadata().warnings and readMetadata().warnings (PDF). Both
// have the shape { type, message, names, count }.

const PEOPLE_TEXT = {
  'comment-authors': 'Comments in this file name the people who wrote them',
  'tracked-change-authors': 'Tracked changes in this file name the people who made them',
  people: 'This file keeps a list of the people who commented or edited',
};
// A shared workbook's personal views (in xl/workbook.xml) come as a list of
// people too, but name whoever opened the workbook.
const PERSONAL_VIEWS = 'This shared workbook keeps a personal view for each person who opened it, named after them';
// So do the people Word lets edit parts of a protected document (Restrict
// Editing exceptions, in its text parts rather than word/people.xml).
const EDIT_EXCEPTIONS = 'This document lets the people it names edit parts of it when editing is restricted';
const peopleParts = (w, re) => w.type === 'people' && (w.parts ?? []).length > 0 && w.parts.every((p) => re.test(p));
const peopleLead = (w) => {
  if (peopleParts(w, /^xl\/[^/]+\.xml$/i)) return PERSONAL_VIEWS;
  if (peopleParts(w, /^word\/(?!(?:glossary\/)?people\.xml$).+\.xml$/i)) return EDIT_EXCEPTIONS;
  return PEOPLE_TEXT[w.type];
};
// Kinds that come once per field or part but get one note between them.
const GROUPED = new Set(['bad-date', 'unreadable-part']);
const OFFICE_TEXT = {
  thumbnail: () => 'The file keeps a small picture of its first page, as it looked when the file was last saved.',
  'embedded-files': (w) => {
    const n = w.parts?.length ?? 0;
    const ole = w.ole ?? 0;
    let tail = '';
    if (ole) {
      const which = ole === n ? plural(n, 'It is an OLE object', 'They are OLE objects') : plural(ole, '1 of them is an OLE object', '# of them are OLE objects');
      tail = ` ${which}, which can name the person who made the original; open ${plural(ole, 'it', 'them')} in the app that made ${plural(ole, 'it', 'them')} to check.`;
    }
    return `${plural(n, 'A file is', '# files are')} embedded in this document. ${plural(n, 'It keeps its', 'Each keeps its')} own metadata, which metaset doesn't change.${tail}`;
  },
  'embedded-documents': (w) => {
    const names = namesOf(w);
    const kept = namesOf({ names: w.keptNames });
    const keptText = kept
      ? `Comments, tracked changes${w.keptHistory ? ', a list of people or a change history' : ' or a list of people'} inside ${w.count ? `${plural(w.keptCount ?? 1, 'an embedded document', '# embedded documents')}` : plural(w.keptCount ?? 1, 'a document embedded in this one', '# documents embedded in this one')} name ${kept}; “Remove everything” puts “Author” in their place${w.keptHistory ? ' and leaves the change history out' : ''}, and other saves keep them.`
      : '';
    if (!w.count) return keptText;
    return `${plural(w.count, 'A document embedded in this one', '# documents embedded in this one')} (such as the spreadsheet behind a chart) ${plural(w.count, 'keeps its', 'keep their')} own metadata, which can include an author, a company and dates${names ? `. ${plural(w.count, 'It names', 'They name')} ${names}` : ''}. metaset leaves this out of the new copy.${keptText ? ` ${keptText}` : ''}`;
  },
  'local-file-links': (w) => {
    const shown = qList((w.targets ?? []).slice(0, 2));
    const pictures = w.pictures ?? 0;
    const descriptions = w.descriptions ?? 0;
    const named = w.attachmentNames ?? 0;
    const bases = w.bases ?? 0;
    const links = w.count - pictures - descriptions - named - bases;
    const what = [
      links && plural(links, `A link in this document points to ${pointsTo(w.pointTo)}`, `# links in this document point to ${pointsTo(w.pointTo, true)}`),
      pictures && `${plural(pictures, `${links ? 'a' : 'A'} picture keeps the path of the file it was`, '# pictures keep the paths of the files they were')} inserted from`,
      descriptions && (links || pictures
        ? plural(descriptions, 'a file description names a file', '# file descriptions name files')
        : plural(descriptions, 'A file description in this document names a file', '# file descriptions in this document name files')),
      named && (links || pictures || descriptions
        ? plural(named, 'an attached file is named by its path', '# attached files are named by their paths')
        : plural(named, 'An attached file in this document is named by its path', '# attached files in this document are named by their paths')),
      bases && (links || pictures || descriptions || named ? 'the base URL of the links points to a folder' : 'The base URL of the links in this document points to a folder'),
    ].filter(Boolean).join(' and ');
    return `${what} on the computer it was made on${shown ? `, such as ${shown}` : ''}, which can show a user name and folder names. “Remove everything” ${removeAllDoes(w.count, w.shortTo, w.startFolders, ['“', '”'], bases)}.`;
  },
  'connection-logins': (w) => {
    const what = [
      w.computers?.length && `the name of the computer it was set up on, ${qList(w.computers.slice(0, 2))}`,
      w.users?.length && `the user name it signs in with, ${qList(w.users.slice(0, 2))}`,
      w.passwords && 'a saved password',
    ].filter(Boolean);
    const list = what.length > 1 ? `${what.slice(0, -1).join(', ')} and ${what.at(-1)}` : what[0] ?? 'who signs in';
    const where = !w.embedded ? 'in this workbook' : w.embedded < w.count ? 'in this file and the documents embedded in it' : plural(w.count, 'in a document embedded in this one', 'in documents embedded in this one');
    const lead = w.mailMerge ? 'The mail merge data source of this document keeps' : `${plural(w.count, 'A data connection', '# data connections')} ${where} ${plural(w.count, 'keeps', 'keep')}`;
    return `${lead} ${list}. “Remove everything” takes ${what.length > 1 || w.count > 1 ? 'them' : 'it'} out of the connection; the server and the rest of the connection stay.`;
  },
  'saved-folder': (w) => {
    const shown = qList((w.folders ?? []).slice(0, 2));
    return `The workbook remembers the folder it was last saved in${shown ? `, ${shown},` : ''} which can show a user name and folder names. metaset leaves this out of the new copy.`;
  },
  'reserved-by': (w) => {
    const names = namesOf(w);
    return `The workbook names the person who set its password to modify or read-only recommendation${names ? `, ${names},` : ''} and Excel shows that name when the file is opened. metaset leaves the name out of the new copy; the password and the recommendation stay.`;
  },
  'refreshed-by': (w) => {
    const names = namesOf(w);
    return `${plural(w.count, 'A pivot table in this workbook names', '# pivot tables in this workbook name')} the person who last refreshed ${plural(w.count, 'it', 'them')}${names ? `, ${names}` : ''}. metaset leaves the name out of the new copy; the data and the refresh date stay.`;
  },
  printer: (w) => {
    const shown = qList((w.printers ?? []).slice(0, 2));
    // A driver setup with data and no printer name: don't claim a name.
    if (!shown) return 'The print setup keeps the printer driver’s data from when it was last set up, which can name the printer, a company, an office or a computer, sometimes with a user name. metaset leaves it out of the new copy; paper size and the rest of the print setup stay.';
    return `The print setup names the printer it was last set up for, ${shown}, which can name a company, an office or a computer, and the printer driver can add its own data, sometimes with a user name. metaset leaves both out of the new copy; paper size and the rest of the print setup stay.`;
  },
  'app-generator': (w) => {
    const shown = qList((w.generators ?? []).slice(0, 2));
    return `The file names the macOS text system that wrote it${shown ? `, ${shown}` : ''}, as files from TextEdit and other Mac apps do, and its version can tell the macOS release. “Remove everything” leaves it out, as does changing “Made with”.`;
  },
  'change-history': (w) => {
    const names = namesOf(w);
    return `PowerPoint keeps a history of who changed which slides, as it does for a deck edited in PowerPoint for the web or saved to OneDrive or SharePoint${names ? `, and it names ${names}` : ''}, with their account IDs, which are often e-mail addresses. “Remove everything” leaves it out.`;
  },
  'custom-xml': (w) => customXmlText(w, 'The file has', 'the document'),
  'odf-signature': () => 'This file is digitally signed. Saving a new copy breaks the signature, so the copy leaves it out, with the signer’s name and certificate. Your original file keeps the signature.',
  'odf-objects': (w) => {
    const names = namesOf(w);
    return `${plural(w.count, 'An object embedded in this document', '# objects embedded in this document')} (such as a chart) ${plural(w.count, 'keeps its', 'keep their')} own metadata, comments or tracked changes${names ? `, naming ${names}` : ''}. “Remove everything” leaves ${plural(w.count, 'its', 'their')} metadata out and puts “Author” on ${plural(w.count, 'its', 'their')} comments and tracked changes; other saves keep ${plural(w.count, 'it', 'them')} as ${plural(w.count, 'it is', 'they are')}.`;
  },
  'odf-author-fields': (w) => {
    const names = namesOf(w);
    return `${plural(w.count, 'A field in the text shows', '# fields in the text show')} the author, who saved or printed the file last, or the sender${names ? `, such as ${names}` : ''}, as the app filled ${plural(w.count, 'it', 'them')} in. ${plural(w.count, 'It is', 'They are')} part of the text, so metaset keeps ${plural(w.count, 'it', 'them')}; change or remove ${plural(w.count, 'it', 'them')} in the app before you send the file.`;
  },
  'odf-macros': () => 'This file has macros (Basic or scripts), which can name the person who wrote them in their code or comments. metaset keeps them as they are; remove them in the app if you don’t need them.',
  macros: (w) => {
    // VBA, Excel 4.0 macro sheets or both, in the parts that hold them. A
    // macro sheet in a sheet folder is a sheet, so Remove everything shortens
    // the local paths of its HYPERLINK formulas as in the other sheets; the
    // note says so only for those (w.shortened).
    const parts = w.parts ?? [];
    const sheets = w.sheets?.length ?? 0;
    const vba = w.vba?.length ?? (sheets ? 0 : 1);
    const sheetText = plural(sheets, 'an Excel 4.0 macro sheet', 'Excel 4.0 macro sheets');
    const what = vba && sheets ? `VBA and ${sheetText}` : sheets ? sheetText : 'VBA';
    const shown = parts.length > 3 ? `${qList(parts.slice(0, 3))} and ${plural(parts.length - 3, 'one more part', '# more parts')}` : listText(parts.map(q));
    const shortened = w.shortened ?? w.sheets ?? [];
    const where = shortened.length === sheets ? plural(sheets, 'the macro sheet', 'the macro sheets')
      : shortened.length > 3 ? plural(shortened.length, 'one of the macro sheets', '# of the macro sheets') : listText(shortened.map(q));
    const links = shortened.length ? `, except that Remove everything shortens the paths of links to local files in ${where}, as in other sheets` : '';
    return `This file has macros (${what})${shown ? ` in ${shown}` : ''}, which can name the person who wrote them in their code or comments and keep the folders of the files they refer to. metaset keeps them as they are${links}; remove them in the app if you don’t need them.`;
  },
  'embedded-macros': (w) => {
    // Documents embedded in this one (and in those) with macros: the first
    // three by name, each with the parts that hold its macros (the first
    // three, then a count), then a count of the other documents. Their macro
    // sheets in a sheet folder have their local links shortened by Remove
    // everything (w.shortened).
    const files = w.files ?? (w.parts ?? []).map((file) => ({ file, parts: [] }));
    const n = w.count ?? files.length;
    const each = files.map((f) => {
      const more = (f.count ?? f.parts.length) - f.parts.length;
      const parts = more > 0 ? `${qList(f.parts)} and ${plural(more, 'one more part', '# more parts')}` : listText(f.parts.map(q));
      return `${q(f.file)}${parts ? ` (macros in ${parts})` : ''}`;
    });
    const shown = n > files.length ? `${each.join(', ')} and ${plural(n - files.length, 'one more', '# more')}` : listText(each);
    const shortened = w.shortened ?? [];
    const where = shortened.length === (w.sheets ?? 0) ? plural(shortened.length, 'the macro sheet', 'the macro sheets')
      : shortened.length > 3 ? plural(shortened.length, 'one of the macro sheets', '# of the macro sheets') : listText(shortened.map(q));
    const links = shortened.length ? `, except that Remove everything shortens the paths of links to local files in ${where}, as in other sheets` : '';
    return `${plural(n, 'A document embedded in this one', '# documents embedded in this one')}${shown ? `, ${shown},` : ''} ${plural(n, 'has', 'have')} macros, which can name the person who wrote them in their code or comments and keep the folders of the files they refer to. metaset keeps them as they are${links}; remove them in the app if you don’t need them.`;
  },
  'odf-mail-merge': (w) => `The file remembers the data source of a mail merge${w.sources?.length ? `, ${listText(w.sources.slice(0, 2).map(q))},` : ''} which can name a database or an address list on the computer it was made on. metaset keeps it; remove the mail merge in the app if you don’t need it.`,
  'odf-encrypted': () => "This file is password-protected, so metaset can't read its text, comments or tracked changes and can't tell whether they name anyone. They stay as they are; the document properties can still be changed.",
  'embedded-custom-xml': (w) => {
    const docs = w.docs?.length ?? 1;
    return customXmlText(w, plural(docs, 'A document embedded in this one has', '# documents embedded in this one have'), plural(docs, 'the embedded document', 'the embedded documents'));
  },
  // One note for all of each kind: w.all is every warning of that kind.
  'bad-date': (w) => {
    const dates = w.all.map((x) => `the ${DATE_WORDS[x.field] ?? 'date'}${x.value ? ` (“${x.value}”)` : ''}`);
    const n = dates.length;
    return `${n === 1 ? 'One date' : `${n} dates`} in this file ${plural(n, "isn't", "aren't")} written as a date metaset can read: ${listText(dates)}. metaset shows ${plural(n, 'it', 'them')} as written and keeps ${plural(n, 'it', 'them')} that way unless you change or remove ${plural(n, 'it', 'them')}.`;
  },
  'unreadable-part': (w) => {
    // Property parts are written anew, not copied, once a property in them
    // changes; they get their own sentences.
    // Documents embedded in this one get sentences of their own, after these.
    const all = w.all.filter((x) => !x.embedded);
    const embedded = embeddedUnreadable(w.all.filter((x) => x.embedded), w.options);
    const props = new Map(all.filter((x) => x.props).map((x) => [x.parts?.[0], x.props]));
    const others = all.flatMap((x) => x.parts ?? []).filter((p) => !props.has(p));
    const kinds = new Set(props.values());
    const propsNote = ['core', 'app', 'custom'].filter((k) => kinds.has(k)).map(PROPS_NOTE).join(' ');
    if (!others.length) return [propsNote, embedded].filter(Boolean).join(' ');
    const parts = [...new Set(others.map(partWords))];
    const n = parts.length;
    // Parts the name fixes would edit: those keep any name they hold.
    const named = [...new Set(all.flatMap((x) => x.parts ?? []).filter((p) => RENAMED_PARTS.test(p)))];
    const what = named.some((p) => /^word\//i.test(p)) ? 'comments or tracked changes' : 'comments';
    const fixNote = named.length ? ` If you change the names on the ${what}, metaset can't change them in ${plural(named.length, 'that part', 'those parts')}, so any name in ${plural(named.length, 'it', 'them')} stays.` : '';
    return `metaset couldn't read ${!n ? 'a part of this file' : n > 3 ? `${parts.slice(0, 3).join(', ')} and ${plural(n - 3, 'one more part', '# more parts')}` : listText(parts)}, so it can't tell whether ${plural(Math.max(n, 1), 'that part names', 'those parts name')} anyone. metaset keeps ${plural(Math.max(n, 1), 'it', 'them')} unchanged in the new copy.${fixNote}${propsNote ? ` ${propsNote}` : ''}${embedded ? ` ${embedded}` : ''}`;
  },
  'image-bigtiff': (w) => `${plural(w.count, 'A picture in this document is a BigTIFF', '# pictures in this document are BigTIFFs')}, which metaset can't clean, so any names or camera data in ${plural(w.count, 'it', 'them')} stay in the new copy. Check ${plural(w.count, 'it', 'them')} in an image editor before you send the file.`,
  'image-unreadable-tiff': (w) => `metaset couldn't read ${plural(w.count, 'a TIFF picture', '# TIFF pictures')} in this document, so any names or camera data in ${plural(w.count, 'it', 'them')} stay in the new copy. Check ${plural(w.count, 'it', 'them')} in an image editor before you send the file.`,
  // A JPEG 2000 picture keeps metadata inside another box, or all of it
  // with a fragment table: taking it out would mean rewriting the picture.
  'image-kept-data': (w) => `${plural(w.count, 'A picture in this document keeps', '# pictures in this document keep')} camera or editing data, such as XML inside another box of a JPEG 2000 picture, that metaset can't take out without rewriting the picture, so it stays in the new copy. Check ${plural(w.count, 'it', 'them')} in an image editor before you send the file.`,
  // An SVG's link to a file on the computer is no camera data: every save
  // shortens it to the file name, or a folder's to its name or "." (w.shortTo:
  // what the links become). w.linked pictures have one, w.linkOnly of them
  // nothing else.
  'image-camera-data': (w) => {
    const data = w.count - (w.linkOnly ?? 0);
    const linked = w.linked ?? 0;
    const camera = data ? `${plural(data, 'A picture', '# pictures')} in this document ${plural(data, 'carries', 'carry')} camera data inside the picture file, such as EXIF, a PNG's text or an SVG's metadata, which can name a camera and its serial number, a place, an editing app, a person or a folder on their computer. metaset leaves this out of the new copy.` : '';
    if (!linked) return camera;
    let lead;
    const one = pointsTo(w.shortTo);
    const many = pointsTo(w.shortTo, true);
    if (!data) lead = plural(linked, `A picture in this document links to ${one}`, `# pictures in this document link to ${many}`);
    else if (!w.linkOnly && linked === w.count) lead = plural(linked, `It also links to ${one}`, `They also link to ${many}`);
    else if (w.linkOnly === linked) lead = plural(linked, `Another picture links to ${one}`, `# other pictures link to ${many}`);
    else if (!w.linkOnly) lead = plural(linked, `One of them links to ${one}`, `# of them link to ${many}`);
    else lead = plural(linked, `A picture links to ${one}`, `# pictures link to ${many}`);
    const links = `${lead} on the computer ${plural(linked, 'it was', 'they were')} made on, which can show a user name and folder names. metaset shortens ${plural(linked, 'the link', 'the links')} ${shortenedTo(w.shortTo, ['“', '”'])}${w.shortTo?.includes('dot') ? ',' : ''} in the new copy.`;
    return camera ? `${camera} ${links}` : links;
  },
};

// Custom XML parts, in the file (lead "The file has") or in documents
// embedded in it. Parts that content controls show (w:dataBinding) and the
// bibliography sources (w.sources, also listed in w.bound) stay, also when
// removing everything.
function customXmlText(w, lead, where) {
  const n = w.parts?.length ?? 0;
  const bound = Math.min(w.bound?.length ?? 0, n);
  const sources = Math.min(w.sources?.length ?? 0, bound);
  const shown = bound - sources;
  const head = `${lead} ${plural(n, 'a custom XML part', '# custom XML parts')}, which add-ins such as SharePoint use to store their own data, and ${plural(n, 'it', 'they')} can hold names or other details.`;
  if (!bound) return `${head} “Remove everything” leaves ${plural(n, 'it', 'them')} out; other saves keep ${plural(n, 'it', 'them')} as ${plural(n, 'it is', 'they are')}.`;
  // Why the kept parts stay.
  const why = !sources ? `content controls in ${where} show ${plural(bound, 'its', 'their')} data`
    : !shown ? `${plural(bound, 'it holds', 'they hold')} the sources of the citations in ${where}`
    : `content controls in ${where} show the data of ${plural(shown, 'one', '#')} and ${plural(sources, 'one holds', '# hold')} the sources of its citations`;
  if (bound === n) return `${head} ${why[0].toUpperCase()}${why.slice(1)}, so metaset keeps ${plural(n, 'it', 'them')} as ${plural(n, 'it is', 'they are')}, also when you remove everything.`;
  return `${head} “Remove everything” leaves out ${n - bound} of them; metaset keeps ${bound === 1 ? 'the other' : `the other ${bound}`}, because ${why}.`;
}

// An unreadable properties part: kept as it is until a property in it
// changes, then written anew from what was set (custom.xml: left out when
// removing everything).
const PROPS_WORDS = { core: 'the main document properties, such as the title and author', app: 'the application properties, such as the company and manager', custom: 'the custom properties' };
const PROPS_NOTE = (k) => `metaset couldn't read ${PROPS_WORDS[k]}, so it can't show them. ${k === 'custom'
  ? 'If you remove everything, metaset leaves them out; if you change or add one, it writes them anew from what you set'
  : 'If you change one of them or remove everything, metaset writes them anew from what you set'}, so none of the old values carry over; otherwise it keeps them unchanged.`;
// The parts the comment and tracked-change name fixes edit.
const RENAMED_PARTS = /^word\/(?![^/]*_rels\/)(?:[^/]+\/)*[^/]+\.xml$|^xl\/comments(?:[^/]*|\/[^/]+)\.xml$|^xl\/persons\/[^/]+\.xml$|^ppt\/(?:commentAuthors|authors)\.xml$/i;
const DATE_WORDS = { created: 'date it was created', modified: 'date it was last changed', lastPrinted: 'date it was last printed' };
const listText = (a) => (a.length > 1 ? `${a.slice(0, -1).join(', ')} and ${a.at(-1)}` : (a[0] ?? ''));
// A part of an Office file in plain words where that is easy, else its path.
const PART_WORDS = [
  [/^word\/document\.xml$/i, 'the main text'],
  [/^word\/(?:glossary\/)?comments[^/]*\.xml$/i, 'the comments'],
  [/^(?:word|xl|ppt)\/people\.xml$|^word\/glossary\/people\.xml$|^xl\/persons\//i, 'the list of people'],
  [/^word\/(?:header|footer)\d*\.xml$/i, 'a header or footer'],
  [/^word\/(?:footnotes|endnotes)\.xml$/i, 'the footnotes'],
  [/^xl\/worksheets\//i, 'a worksheet'],
  [/^ppt\/slides\/slide\d+\.xml$/i, 'a slide'],
  [/^docProps\//i, 'the document properties'],
];
const partWords = (p) => PART_WORDS.find(([re]) => re.test(p))?.[1] ?? `the part ${p}`;
// Kinds of part that can be there more than once, as several.
const PART_MANY = { 'a header or footer': '# headers or footers', 'a worksheet': '# worksheets', 'a slide': '# slides' };
// A name from the file shown in full up to NAME_MAX characters; a longer one
// loses its middle, so the folder it starts with and its own name both show.
const NAME_MAX = 80;
const shortName = (s) => {
  const c = Array.from(String(s));
  return c.length <= NAME_MAX ? String(s) : `${c.slice(0, 40).join('')}…${c.slice(41 - NAME_MAX).join('')}`;
};
// Broken parts of documents embedded in this one (w.files: the first few,
// each with its first few parts; w.propsFiles: those whose only broken parts
// are their core or app properties, which the copy writes anew unless
// options keep embedded documents, or one of w.propsKeep, as they are), or ''.
const embeddedUnreadable = (list, options = {}) => {
  // Not sure they are written anew: then they are like any other broken part.
  const anew = !options.keepEmbeddedMeta && !list.some((x) => (x.propsKeep ?? []).some((k) => options[k]));
  const files = list.flatMap((x) => [...(x.files ?? []), ...(anew ? [] : x.propsFiles ?? [])]).slice(0, 3);
  const count = list.reduce((n, x) => n + (x.fileCount ?? 0) + (anew ? 0 : x.propsFileCount ?? 0), 0);
  const propsFiles = anew ? list.flatMap((x) => x.propsFiles ?? []).slice(0, 3) : [];
  const propsCount = anew ? list.reduce((n, x) => n + (x.propsFileCount ?? 0), 0) : 0;
  const file = (f) => q(shortName(f.file));
  // "the main text, 2 worksheets and 2 more parts": each kind of part once,
  // with how many of the parts named are of it.
  const partsText = (f) => {
    const kinds = new Map();
    for (const p of f.parts) {
      const k = partWords(p);
      kinds.set(k, { p, n: (kinds.get(k)?.n ?? 0) + 1 });
    }
    const words = [...kinds].map(([k, { p, n }]) => (PART_MANY[k] ? plural(n, k, PART_MANY[k]) : PART_WORDS.some(([re]) => re.test(p)) ? k : `the part ${q(shortName(p))}`));
    const more = f.count - f.parts.length;
    return more > 0 ? `${words.join(', ')} and ${plural(more, 'one more part', '# more parts')}` : listText(words);
  };
  const out = [];
  if (count === 1) out.push(`metaset couldn't read ${partsText(files[0])} of the embedded file ${file(files[0])}, so it can't tell whether ${plural(files[0].count, 'that part names', 'those parts name')} anyone. Open the file in the app that made it to check.`);
  else if (count > 1) out.push(`metaset couldn't read parts of ${count} embedded files, so it can't tell whether those parts name anyone: ${files.map((f) => `${partsText(f)} of ${file(f)}`).join('; ')}${count > files.length ? `; and parts of ${plural(count - files.length, 'one more file', '# more files')}` : ''}. Open the files in the app that made them to check.`);
  if (propsCount) {
    const more = propsCount - propsFiles.length;
    out.push(`metaset couldn't read the document properties of ${propsCount === 1 ? `the embedded file ${file(propsFiles[0])}` : `${propsCount} embedded files (${propsFiles.map(file).join(', ')}${more > 0 ? ` and ${more} more` : ''})`}, so it can't show them. metaset writes them anew in the new copy, so none of the old values carry over.`);
  }
  return out.join(' ');
};
const plural = (n, one, many) => (n === 1 ? one : many.replace('#', String(n)));
const day = (iso) => String(iso).slice(0, 10);
// A name or path a note quotes from the file: a numbered mark in the note's
// text, which noted() turns into a part of its own, so the page can show it
// in a bdi and two right-to-left names in a row keep their order.
// The mark holds a key made when the page loads: a note also quotes text
// from the file outside these marks (a date, a part name), and text there
// that looks like a mark must stay text, not become a part.
const MARK_KEY = Array.from(globalThis.crypto.getRandomValues(new Uint32Array(2)), (n) => n.toString(36)).join('');
const MARK = new RegExp(`\uFDD0${MARK_KEY}\\.(\\d+)\uFDD1`);
let quoted = [];
const q = (v) => `\uFDD0${MARK_KEY}.${quoted.push(String(v)) - 1}\uFDD1`;
const qList = (a) => a.map(q).join(', ');
const noted = (note) => {
  const parts = String(note.text).split(MARK).map((x, i) => (i % 2 ? { value: quoted[x] } : x)).filter((x) => x !== '');
  quoted = [];
  return { ...note, text: parts.map((x) => x.value ?? x).join(''), parts };
};
const namesOf = (w, max = 6) => {
  const names = (w.names ?? []).slice(0, max);
  const more = (w.names?.length ?? 0) - names.length;
  return names.length ? `${qList(names)}${more > 0 ? ` and ${more} more` : ''}` : '';
};
// " dated 2024-05-03" or " dated between 2023-01-02 and 2024-05-03", or ''.
const datedText = (dates) => {
  const d = [...new Set((dates ?? []).filter(Boolean).map(day))].sort();
  if (!d.length) return '';
  return d.length === 1 ? ` dated ${d[0]}` : ` dated between ${d[0]} and ${d.at(-1)}`;
};

// What an article thread's own /I holds besides its title, in words:
// "author, subject and dates". keys: the /I keys other than Title.
const THREAD_WORDS = [
  ['author', ['Author']],
  ['subject', ['Subject']],
  ['keywords', ['Keywords']],
  ['app names', ['Creator', 'Producer']],
  ['dates', ['CreationDate', 'ModDate']],
];
const threadDetails = (keys) => {
  if (!keys) return 'author and dates';
  const words = THREAD_WORDS.filter(([, ks]) => ks.some((k) => keys.includes(k))).map(([word]) => word);
  if (keys.some((k) => !THREAD_WORDS.some(([, ks]) => ks.includes(k)))) words.push('other details');
  if (!words.length) return 'details';
  return words.length === 1 ? words[0] : `${words.slice(0, -1).join(', ')} and ${words.at(-1)}`;
};

const PDF_TEXT = {
  'annotation-authors': (w) => {
    const names = namesOf(w);
    const n = plural(w.count, 'a comment or markup', '# comments or markups');
    // Only popup notes carry a name (no comment of their own): no count.
    if (!w.count) return `Notes in this PDF${datedText(w.dates)} name who wrote them${names ? `: ${names}` : ''}.`;
    const lead = names
      ? `This PDF has ${n}${datedText(w.dates)}, and ${plural(w.count, 'it names who wrote it', 'they name who wrote them')}: ${names}.`
      : `This PDF has ${n}${datedText(w.dates)}.`;
    return lead;
  },
  'embedded-files': (w) => {
    const names = namesOf(w);
    const dated = datedText((w.files ?? []).flatMap((f) => [f.created, f.modified]));
    return `This PDF has ${plural(w.count, 'an attached file', '# attached files')}${names ? `: ${names}` : ''}.`
      + ` ${plural(w.count, 'It keeps its', 'Each keeps its')} own name${dated ? ' and dates' : ''} and can carry its own metadata${dated ? ` (${dated.trim()})` : ''}.`;
  },
  'form-fields': (w) => `${plural(w.count, 'A form field in this PDF is', '# form fields in this PDF are')} filled in. metaset doesn't change what is typed into ${plural(w.count, 'it', 'them')}, so check ${plural(w.count, 'the value', 'the values')} before you send the file.`,
  javascript: (w) => {
    const other = w.other ?? 0;
    const link = w.bookmarks ? 'a link or bookmark' : 'a link';
    const when = !other ? 'when the file is opened'
      : other === w.count ? `when someone clicks ${link}, uses a form field or turns to a page`
        : `when the file is opened, when someone clicks ${link} or uses a form field, or when a page is shown`;
    return `This PDF contains ${plural(w.count, 'a script', '# scripts')} (JavaScript), which can run ${when}. metaset keeps ${plural(w.count, 'it', 'them')} unless you remove ${plural(w.count, 'it', 'them')}.`;
  },
  'page-app-data': (w) => `${plural(w.count, 'A page', '# pages')} in this PDF ${plural(w.count, 'keeps', 'keep')} private data from the app that made ${plural(w.count, 'it', 'them')}, such as an editable copy or a last-changed date. metaset leaves this out of the new copy.`,
  'layer-creator-info': (w) => {
    const names = namesOf(w);
    return `${plural(w.count, 'A layer in this PDF names', '# layers in this PDF name')} the app that made ${plural(w.count, 'it', 'them')}${names ? `: ${names}` : ''}. metaset leaves this out of the new copy and keeps the layers.`;
  },
  'web-capture': (w) => {
    const urls = (w.urls ?? []).slice(0, 3);
    const more = (w.urls?.length ?? 0) - urls.length;
    const list = urls.length ? `: ${qList(urls)}${more > 0 ? ` and ${more} more` : ''}` : '';
    const dated = datedText(w.dates);
    return w.count
      ? `This PDF keeps Web Capture data from Acrobat, with the ${plural(w.count, 'web address', '# web addresses')} it was made from${list}${dated ? `,${dated}` : ''}. metaset leaves this out of the new copy.`
      : `This PDF keeps Web Capture data from Acrobat, which can name the web pages it was made from and when. metaset leaves this out of the new copy.`;
  },
  // A /User with no usable /Name still says the layer is meant for someone.
  'layer-users': (w) => {
    const names = namesOf(w);
    const what = names
      ? `${plural(w.count, 'A layer in this PDF names', '# layers in this PDF name')} the people or organisation ${plural(w.count, 'it is', 'they are')} meant for: ${names}`
      : `${plural(w.count, 'A layer in this PDF has an entry', '# layers in this PDF have entries')} for the people or organisation ${plural(w.count, 'it is', 'they are')} meant for, without a name`;
    return `${what}. “Remove everything” leaves this out and keeps the layers and their names.`;
  },
  'xfa-xmp': (w) => `The form in this PDF (XFA) keeps its own copy of the XMP metadata${w.count > 1 ? ` (${w.count} packets)` : ''}, which can name a person, an editing app and dates. metaset leaves this out of the new copy and keeps the form.`,
  // XMP the form keeps (inside another packet, or XFA written as one
  // stream) and packets that couldn't be read; w.also: an xmpmeta packet
  // was left out, and has its own note.
  'xfa-xmp-kept': (w) => {
    const out = [];
    if (w.count) {
      const where = w.whole ? 'The form in this PDF (XFA) is written as one piece that holds'
        : `${plural(w.count, 'Another part of the form', '# other parts of the form')} in this PDF (XFA) ${w.also ? 'also ' : ''}${plural(w.count, 'holds', 'hold')}`;
      out.push(`${where} a copy of the XMP metadata, which can name a person, an editing app and dates. metaset can't take it out without rewriting the form, so it stays in the new copy.`);
    }
    if (w.unreadable) out.push(`${plural(w.unreadable, 'An XFA packet of the form', '# XFA packets of the form')} couldn't be read, so metaset couldn't check ${plural(w.unreadable, 'it', 'them')} for XMP metadata; ${plural(w.unreadable, 'it stays', 'they stay')} in the new copy as ${plural(w.unreadable, 'it is', 'they are')}.`);
    out.push('Check the form in a PDF editor before you send the file.');
    return out.join(' ');
  },
  'image-xmp': (w) => `${plural(w.count, 'An image', '# images')} in this PDF ${plural(w.count, 'carries its', 'carry their')} own XMP metadata, which can name a camera, an editing app or a person. metaset leaves this out of the new copy.`,
  'local-file-links': (w) => OFFICE_TEXT['local-file-links'](w),
  'drawing-xmp': (w) => {
    const parts = [
      w.drawings && plural(w.drawings, 'a placed drawing', '# placed drawings'),
      w.pages && plural(w.pages, 'a page', '# pages'),
      w.fonts && plural(w.fonts, 'a font', '# fonts'),
      w.annotations && plural(w.annotations, "an annotation's appearance", 'the appearances of # annotations'),
    ].filter(Boolean);
    const what = (parts.length > 1 ? `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}` : parts[0]) || plural(w.count, 'a part', '# parts');
    const one = w.count === 1;
    return `${what.replace(/^\w/, (c) => c.toUpperCase())} in this PDF ${one ? 'carries its' : 'carry their'} own XMP metadata${w.drawings || w.pages ? ', such as that of a file placed into the layout,' : ','} which can name a person, an editing app and dates. metaset leaves this out of the new copy.`;
  },
  'image-kept-data': (w) => `${plural(w.count, 'An image', '# images')} in this PDF ${plural(w.count, 'keeps', 'keep')} camera or editing data, such as XML inside another box of a JPEG 2000 image, that metaset can't take out without rewriting the image, so it stays in the new copy. Check ${plural(w.count, 'it', 'them')} in an image editor before you send the file.`,
  'inline-images-unchecked': (w) => `${plural(w.count, 'A page or drawing in this PDF draws', '# pages or drawings in this PDF draw')} an inline image that metaset can't read, so the inline images after it were not checked for camera data and stay in the new copy as they are. Check ${plural(w.count, 'it', 'them')} in a PDF editor before you send the file.`,
  'image-camera-data': (w) => `${plural(w.count, 'An image', '# images')} in this PDF ${plural(w.count, 'carries', 'carry')} camera data inside the picture file, such as EXIF or Photoshop data, which can name a camera and its serial number, a place, an editing app or a person. metaset leaves this out of the new copy.`,
  'thread-info': (w) => {
    const names = namesOf(w);
    const dated = datedText(w.dates);
    const what = threadDetails(w.keys);
    return `${plural(w.count, 'An article thread in this PDF keeps', '# article threads in this PDF keep')} ${plural(w.count, 'its', 'their')} own ${what}${names ? `: ${names}` : ''}${dated ? `,${dated}` : ''}. Acrobat fills in the author and dates when someone adds an article. metaset leaves these details out of the new copy and keeps only the title.`;
  },
  'figure-info': (w) => {
    const names = namesOf(w);
    const files = qList((w.files ?? []).slice(0, 2));
    return `${plural(w.count, 'A figure in this PDF keeps', '# figures in this PDF keep')} details of the PDF ${plural(w.count, 'it was', 'they were')} made from, such as its author, dates and file name${names || files ? ` (${[names && `by ${names}`, files && `from ${files}`].filter(Boolean).join(', ')})` : ''}, because pdfTeX and LuaTeX copy them in. metaset leaves this out of the new copy.`;
  },
};

// Short names, for the line that says what the new copy no longer has.
const HIDDEN_LABEL = {
  'page-app-data': 'app private data on pages',
  'layer-creator-info': 'app named on layers',
  'layer-users': 'people named on layers',
  'web-capture': 'Web Capture data',
  'image-xmp': 'XMP metadata on images',
  'xfa-xmp': 'XMP metadata of the form',
  'drawing-xmp': 'XMP metadata on pages, drawings, fonts and annotations',
  'image-camera-data': 'camera data in images',
  'figure-info': 'details of included figures',
  'thread-info': 'details of article threads',
  'embedded-documents': 'metadata of embedded documents',
  'change-history': 'history of changes',
  'custom-xml': 'custom XML parts',
  'odf-signature': 'digital signature',
  'odf-objects': 'metadata of embedded objects',
  'odf-author-fields': 'author fields in the text',
  'odf-macros': 'macros',
  macros: 'macros',
  'embedded-macros': 'macros of embedded documents',
  'odf-mail-merge': 'mail merge data source',
  'embedded-custom-xml': 'custom XML parts of embedded documents',
  'bad-date': 'unreadable dates',
  'unreadable-part': 'unreadable parts',
  'local-file-links': 'folder paths of linked files',
  'saved-folder': 'folder it was saved in',
  'connection-logins': 'sign-in details in data connections',
  'reserved-by': 'name on the password to modify',
  'refreshed-by': 'name on the pivot table refresh',
  printer: 'name of the printer',
  'app-generator': 'name of the macOS text system',
  'embedded-files': 'attached files',
  javascript: 'scripts',
  thumbnail: 'picture of the first page',
  'comment-authors': 'comments',
  'tracked-change-authors': 'tracked changes',
  people: 'list of people',
  'annotation-authors': 'comments',
};

// ---------------------------------------------------------------- fixes
// The opt-in fixes a note can offer, as a checkbox under it (off until
// ticked). name: the fix takes a name to put in place of the old ones.

// The hint under a name box: which name an empty box gives, then the
// fix's own sentences (tail). author: the author the new copy will name,
// or null when not known yet.
export function fixHint(fix, kind, author = null) {
  return fixHintParts(fix, kind, author)?.map((x) => x.value ?? x).join('');
}

// The same hint in parts: text, and { value } for the author it quotes,
// so the page can show the name in a bdi.
export function fixHintParts(fix, kind, author = null) {
  if (!fix?.name) return fix?.hint == null ? fix?.hint : [fix.hint];
  const a = author == null ? null : String(author).trim();
  let lead;
  if (a) return ['Leave the name empty to use the author, “', { value: a }, `”. ${fix.tail}`];
  if (a === '') {
    lead = kind === 'pdf'
      ? 'The new copy names no author, so if you leave the name empty the comments keep no name.'
      : 'The new copy names no author, so if you leave the name empty they will say “Author”.';
  } else {
    lead = kind === 'pdf'
      ? 'Leave the name empty to use the author of the new copy. If it names none, the comments keep no name.'
      : 'Leave the name empty to use the author of the new copy, or “Author” if it names none.';
  }
  return [`${lead} ${fix.tail}`];
}

const withHint = (fix, kind) => ({ ...fix, hint: fixHint(fix, kind) });

function fixFor(w, kind) {
  if (kind === 'pdf') {
    if (w.type === 'annotation-authors') {
      return withHint({
        id: w.type, name: true,
        label: w.count ? plural(w.count, 'Change the name on this comment', 'Change the name on these comments') : 'Change the name on these notes',
        tail: 'Their dates become the “Last changed” time. What the comments say stays as it is.',
      }, kind);
    }
    if (w.type === 'embedded-files') return { id: w.type, label: plural(w.count, 'Remove the attached file', 'Remove the attached files') };
    if (w.type === 'javascript') return { id: w.type, label: plural(w.count, 'Remove the script', 'Remove the scripts') };
    return null;
  }
  if (w.type === 'comment-authors') {
    return withHint({ id: w.type, name: true, label: 'Change the name on the comments', tail: 'What the comments say stays as it is.' }, kind);
  }
  // Word's tracked changes only (an Excel revision history is not changed).
  // OpenDocument's are in content.xml and styles.xml.
  if (w.type === 'tracked-change-authors' && (w.parts ?? []).every((p) => /^word\/|^(?:content|styles)\.xml$/i.test(p))) {
    return withHint({
      id: w.type, name: true, label: 'Change the name on the tracked changes',
      tail: "The changes stay as they are: metaset doesn't accept or reject them, so they still show as changes.",
    }, kind);
  }
  if (w.type === 'thumbnail') return { id: w.type, label: 'Remove the picture' };
  return null;
}

/**
 * The writer options for the ticked fixes.
 *   fixes: { [fix id]: { on: boolean, name: string } }
 *   author: the author the new copy will name (Office: the fallback name)
 */
export function fixOptions(kind, fixes, author = '') {
  const on = (id) => !!fixes?.[id]?.on;
  const name = (id) => String(fixes?.[id]?.name ?? '').trim();
  const out = {};
  if (kind === 'pdf') {
    if (on('annotation-authors')) {
      out.annotationAuthors = 'replace';
      if (name('annotation-authors')) out.annotationAuthorName = name('annotation-authors');
    }
    if (on('embedded-files')) out.removeEmbeddedFiles = true;
    if (on('javascript')) out.removeJavaScript = true;
    return out;
  }
  const fallback = String(author ?? '').trim() || 'Author';
  if (on('comment-authors')) out.commentAuthors = name('comment-authors') || fallback;
  if (on('tracked-change-authors')) out.trackedChangeAuthors = name('tracked-change-authors') || fallback;
  if (on('thumbnail')) out.removeThumbnail = true;
  return out;
}

// What a save does to names that come with no fix of their own. A Word
// list of people (word/people.xml) takes the new name of each person whose
// comments or tracked changes get one, without their account IDs, and an
// Excel list of people in threaded comments (xl/persons) takes the new
// comment name for everyone, so the note says so when that fix is offered.
// Other names (an Excel revision history, personal views) stay.
const DONT_CHANGE = " metaset doesn't change those, so remove or resolve them in the app before you send the file.";
function peopleAdvice(w, warnings, kind) {
  const offered = (...types) => (warnings ?? []).some((x) => types.includes(x.type) && fixFor(x, kind));
  const parts = w.parts ?? [];
  if (w.type === 'people' && parts.some((p) => /^word\/(?:glossary\/)?people\.xml$/i.test(p)) && offered('comment-authors', 'tracked-change-authors')) {
    return " If you change the name on the comments or tracked changes, this list takes the new name in place of theirs and loses their account IDs. metaset doesn't change anyone else on it, so remove or resolve them in the app before you send the file.";
  }
  if (w.type === 'people' && parts.some((p) => /^xl\/persons\//i.test(p)) && offered('comment-authors')) {
    return ' If you change the name on the comments, this list takes the new name in place of every name on it.';
  }
  return DONT_CHANGE;
}

/**
 * [{ type, text, dropped, fix }] for the warnings the UI shows, Office and PDF alike.
 * options: the writer options the copy is made with, where a note depends
 * on them (the page sets none of those: the default).
 */
export function hiddenNotes(warnings, kind = 'office', options = {}) {
  const out = [];
  const offered = new Set();
  const unknown = new Set();
  const grouped = new Set();
  const withFix = (w, note) => {
    const fix = fixFor(w, kind);
    if (fix && !offered.has(fix.id)) {
      offered.add(fix.id);
      note.fix = fix;
    }
    out.push(noted(note));
  };
  for (const w of warnings ?? []) {
    if (PEOPLE_TEXT[w.type]) {
      const names = (w.names ?? []).slice(0, 6);
      const fix = fixFor(w, kind);
      const advice = ODF_KINDS.has(kind) ? ' “Remove everything” puts “Author” in their place.'
        : fix ? '' : peopleAdvice(w, warnings, kind);
      withFix(w, { type: w.type, text: `${peopleLead(w)}${names.length ? `: ${qList(names)}` : ''}.${advice}` });
    } else if (kind !== 'pdf' && GROUPED.has(w.type)) {
      if (grouped.has(w.type)) continue;
      grouped.add(w.type);
      out.push(noted({ type: w.type, text: OFFICE_TEXT[w.type]({ ...w, all: warnings.filter((x) => x.type === w.type), options }) }));
    } else if (kind !== 'pdf' && OFFICE_TEXT[w.type]) {
      withFix(w, { type: w.type, text: OFFICE_TEXT[w.type](w), ...(w.dropped ? { dropped: true } : {}), ...(w.type === 'embedded-documents' && !w.count ? { keptOnly: true } : {}), ...goneLabels(w) });
    } else if (kind === 'pdf' && PDF_TEXT[w.type]) {
      withFix(w, { type: w.type, text: PDF_TEXT[w.type](w), dropped: !!w.dropped });
    } else if (w.message && !unknown.has(w.type)) {
      // A kind this file has no wording for yet: its own message, once per
      // kind, so nothing the reader found goes unmentioned.
      unknown.add(w.type);
      const more = (warnings ?? []).filter((x) => x.type === w.type).length - 1;
      const text = String(w.message).trim().replace(/^\w/, (c) => c.toUpperCase()).replace(/[.;:,]$/, '');
      out.push({ type: w.type, text: `${text}${more > 0 ? ` (and ${more} more like this)` : ''}.` });
    }
  }
  return out;
}

// Where a found old value still is, from checkGone's results for its terms:
// only in the page text, an embedded font or the colour profile's name, or
// anywhere else (any term found elsewhere makes it "still in the file").
const WHERE_STILL = { page: 'printed in the page text', text: 'in the document text', font: 'in an embedded font', icc: 'the name of the colour profile' };
export function whereStill(results) {
  const kinds = new Set();
  for (const r of results) {
    if (!r.found?.length) continue;
    if (!r.where?.length) return 'still in the file';
    for (const k of r.where) kinds.add(k);
  }
  const parts = Object.keys(WHERE_STILL).filter((k) => kinds.has(k)).map((k) => WHERE_STILL[k]);
  if (!parts.length) return 'still in the file';
  return `also ${parts.length < 3 ? parts.join(' and ') : `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}`}`;
}

/** Labels of the notes `before` had that `after` no longer has. */
export function hiddenGone(before, after) {
  // A note that only says what stays (names in an embedded document's
  // comments) does not count as the thing the copy left out still being there.
  const still = new Set((after ?? []).filter((n) => !n.keptOnly).map((n) => n.type));
  return [...new Set((before ?? []).filter((n) => !still.has(n.type)).flatMap((n) => n.gone ?? [HIDDEN_LABEL[n.type] ?? n.type]))];
}

// A picture's link to a local file (SVG) is no camera data: the copy has
// the link, shortened, so what it no longer has is the link's folder path.
function goneLabels(w) {
  if (w.type !== 'image-camera-data' || !w.linked) return {};
  const data = w.count - (w.linkOnly ?? 0);
  return { gone: [data && HIDDEN_LABEL[w.type], HIDDEN_LABEL['local-file-links']].filter(Boolean) };
}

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
  const hidden = hiddenNotes(m.warnings, m.kind);
  // Word's copy of the title in app.xml: the read-back looks for it too, as it
  // can still hold a title that core.xml no longer has.
  const extra = (m.titleCopies ?? []).map((v) => ["Title, Word's copy in app.xml", v]);
  return { values, raw, extra, older: [], flags: { encrypted: false, signed: false }, facts: {}, notes: hidden.map((n) => n.text), hidden };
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

// The author the new copy will name: the changed one, else the file's own.
function authorAfter(creator, changes) {
  const info = changes.info ?? {};
  if (info.creator !== undefined) return info.creator ?? '';
  return changes.removeAll ? '' : creator ?? '';
}

async function openOffice(name, bytes) {
  const office = await loadOffice();
  if (!office) throw new OfficeComingSoon();
  const m = office.readOfficeMetadata(bytes);
  const kind = ['docx', 'xlsx', 'pptx'].includes(m.kind) ? m.kind : OFFICE_KIND(name);
  return {
    kind,
    ...officeView(m),
    // changes.write: a preset's date style (Word: seconds set to 00), zip
    // headers and app.xml order.
    write: (changes) => office.writeOfficeMetadata(bytes, splitOfficeChanges(changes.info), {
      removeAll: !!changes.removeAll, dates: changes.write?.officeDates,
      zip: changes.write?.zip, appOrder: changes.write?.appOrder,
      ...fixOptions(kind, changes.fixes, authorAfter(m.core?.creator, changes)),
    }),
    reread: (out) => officeView(office.readOfficeMetadata(out)),
  };
}

// ---------------------------------------------------------------- OpenDocument

let odfModule;
async function loadOdf() {
  if (odfModule !== undefined) return odfModule;
  try {
    const m = await import('./odf.js');
    odfModule = typeof m.readOdfMetadata === 'function' && typeof m.writeOdfMetadata === 'function' ? m : null;
  } catch {
    odfModule = null;
  }
  return odfModule;
}

function odfView(m, kind) {
  const hidden = hiddenNotes(m.warnings, kind);
  return {
    values: { ...m.values }, raw: { ...m.values }, extra: [...m.extra], older: [],
    flags: { encrypted: false, signed: false }, facts: {}, notes: hidden.map((n) => n.text), hidden,
  };
}

async function openOdf(name, bytes) {
  const odf = await loadOdf();
  if (!odf) throw new OfficeComingSoon();
  const m = odf.readOdfMetadata(bytes);
  // Only text documents, spreadsheets, presentations and drawings: another
  // OpenDocument type, or a file without one under another ending, is
  // refused rather than opened as a text document.
  if (!m.kind && (m.type?.startsWith('application/vnd.oasis.opendocument.') || !ODF_EXT.test(name))) {
    throw new OtherOdfError(otherOdf(m.type, name));
  }
  const kind = m.kind ?? ODF_KIND(name);
  return {
    kind,
    ...odfView(m, kind),
    write: (changes) => odf.writeOdfMetadata(bytes, changes.info ?? {}, {
      removeAll: !!changes.removeAll,
      ...fixOptions(kind, changes.fixes, authorAfter(m.values.creator, changes)),
    }),
    reread: (out) => odfView(odf.readOdfMetadata(out), kind),
  };
}

// ---------------------------------------------------------------- entry

// The one line the reader sees when a file does not open. size: its bytes.
export function openErrorText(err, size) {
  if (size === 0) return "This file is empty (0 bytes), so there's nothing in it to clean. It may not have finished downloading or saving. Open a full copy of it.";
  if (err instanceof CutOffError) return "This PDF is cut off before its end, as after a download that didn't finish, so parts of it are missing. metaset won't make a copy of it. Download or export the PDF again and open the new file.";
  // The module that reads Office or OpenDocument files didn't load, as when
  // the network failed before it was ever cached.
  if (err instanceof OfficeComingSoon) return "metaset couldn't load the part of itself that reads Word, Excel, PowerPoint and OpenDocument files, so it can't open this one now. Reload the page while you are online and open the file again.";
  if (err instanceof UnsupportedError && err.message === 'old-office') {
    return 'This is an older Office file (.doc, .xls or .ppt). metaset works with the newer kind. Open it in Word, Excel or PowerPoint and save it as .docx, .xlsx or .pptx first.';
  }
  if (err instanceof UnsupportedError && err.message === 'flat-odf') {
    return 'This is a flat OpenDocument file (.fodt, .fods or .fodp), the whole document saved as one XML file. metaset works with the usual zipped kind. Open it in LibreOffice and save it as .odt, .ods or .odp first.';
  }
  if (err instanceof UnsupportedError && err.message === 'flat-odg') {
    return 'This is a flat OpenDocument drawing (.fodg), the whole drawing saved as one XML file. metaset works with the usual zipped kind. Open it in LibreOffice Draw and save it as .odg first.';
  }
  if (err instanceof OtherOdfError) {
    return `${err.what ? `This is an OpenDocument ${err.what}.` : "This is a kind of OpenDocument file metaset doesn't work with."} metaset works with OpenDocument text documents, spreadsheets, presentations and drawings (.odt, .ods, .odp and .odg), not with this kind of file.`;
  }
  if (err instanceof UnsupportedError) return "metaset works with PDF, Word (.docx), Excel (.xlsx), PowerPoint (.pptx) and OpenDocument (.odt, .ods, .odp, .odg) files. This file isn't one of those.";
  // A part or stream that unpacks to more than metaset holds in memory: the
  // file is too large for it, not damaged, and the error's own line says
  // which part and how far. Matched by name, so zip.js isn't loaded for it.
  if (err?.name === 'ZipLimitError' || err?.name === 'PDFLimitError') return `This file is too large for metaset to open in the browser. ${err.message}`;
  // office.js and odf.js say so when the file is an OLE compound file, as
  // a password-protected Office file is. Matched at the start of the line:
  // other errors name a part, such as word/embeddings/oleObject1.bin.
  if (/^this is an OLE compound file:/.test(err?.message ?? '')) return "This Office file is password-protected or very old, so metaset can't open it. Remove the password in the app, save it again, and open that copy.";
  return "metaset couldn't read this file. It may be damaged, or not the kind of file its name says.";
}

// The one line the reader sees when the new copy can't be written. An
// OpenDocument file takes only a whole number as its revision number and
// only a duration (or minutes) as its editing time, and an Office file only
// a whole number as its minutes spent editing, so a box with something
// else in it is named, with what it takes. A file too large to handle keeps
// the error's own line, which says so; other errors are the writer's own
// words, which tell the reader nothing they can act on.
export function saveErrorText(err) {
  const msg = err?.message ?? '';
  if (/^revision: not a whole number/.test(msg)) {
    return "metaset couldn't write the new copy: Revision number takes only a whole number, such as 3. Change it or empty the box, and save again.";
  }
  if (/^TotalTime: not a whole number/.test(msg)) {
    return "metaset couldn't write the new copy: Minutes spent editing takes only a whole number, such as 90. Change it or empty the box, and save again.";
  }
  if (/^editingDuration: not a duration/.test(msg)) {
    return "metaset couldn't write the new copy: Time spent editing takes a duration as the file stores it, such as PT1H30M, or a number of minutes, such as 90. Change it or empty the box, and save again.";
  }
  if (['ZipLimitError', 'PDFLimitError', 'WorkLimitError'].includes(err?.name)) return `metaset couldn't write the new copy. ${msg}`;
  return "metaset couldn't write the new copy, so nothing was downloaded. Part of this file may be damaged in a way metaset can't work around. Open it in the app it was made with, save it again, and open that copy here.";
}

// The line shown when the new copy was saved and handed to the browser but
// metaset's own reader fails on it. The copy is in the downloads; what is
// in it, and whether it opens, is unknown, so the line says to check it in
// its app. The reader's own words tell the reader nothing they can act on.
export function rereadErrorText() {
  return "The new copy was saved to your downloads, but metaset couldn't open it again, so it can't show what the copy holds or check that the old values are gone. Open the copy in the app it was made with: if it opens, look over its details there before you share it; if it doesn't, delete it and keep the original.";
}

// The line shown when the saved copy read back, its details are on the page,
// but the search of the whole file for the old values failed. The copy is
// fine to open; only the search is missing. A file too large to search keeps
// the error's own line, which says so; other errors are the search's own
// words, which tell the reader nothing.
export function searchErrorText(err) {
  const why = err?.name === 'VerifyLimitError' ? ` ${err.message}` : '';
  return `The copy was saved with the details shown above, but metaset couldn't search the rest of it for the old values.${why} An old value may still be in it somewhere else. Before you share it, open it in its app and search it for the values you removed.`;
}

// The name the clean copy is offered under: the file's own name, with its
// extension swapped for one of the kind metaset found inside. "cv.docx"
// that is really a PDF becomes "cv.pdf", which is what it opens as; an
// unknown ending is kept and the right one added ("cv.part.pdf").
const KIND_EXT = {
  pdf: /^pdf$/i,
  docx: /^(docx|docm|dotx|dotm)$/i,
  xlsx: /^(xlsx|xlsm|xltx|xltm|xlam)$/i,
  pptx: /^(pptx|pptm|potx|potm|ppsx|ppsm|ppam)$/i,
  odt: /^(odt|ott|odm|otm)$/i,
  ods: /^(ods|ots)$/i,
  odp: /^(odp|otp)$/i,
  odg: /^(odg|otg)$/i,
};
const DOC_EXT = /^(pdf|docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|xlam|pptx|pptm|potx|potm|ppsx|ppsm|ppam|doc|xls|ppt|odt|ods|odp|odg|ott|ots|otp|otg|odm|otm)$/i;

export function saveName(name, kind) {
  // Trailing dots and spaces are dropped (Windows drops them anyway), and a
  // name that is only an ending (".docx") gets a plain one, not a hidden file.
  name = String(name).trim().replace(/[. ]+$/, '');
  if (!name || /^\.[^.]*$/.test(name)) name = `document${name}`;
  const m = /^(.+)\.([^.]+)$/.exec(name);
  const ext = m?.[2] ?? '';
  if (!KIND_EXT[kind] || KIND_EXT[kind].test(ext)) return name;
  return `${m && DOC_EXT.test(ext) ? m[1] : name}.${kind}`;
}

export async function openFile(name, bytes) {
  const kind = detectKind(name, bytes);
  if (kind === 'odf') return openOdf(name, bytes);
  return kind === 'pdf' ? openPdf(bytes) : openOffice(name, bytes);
}

export { EncryptedPDFError, PDFError, splitOfficeChanges, CUSTOM };
