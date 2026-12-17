// App presets: the exact strings real apps write into a document's
// metadata, so a file can say it was made by that app.
//
// Built from the metaset research notes of 2026-12-16 (presets.json and
// app-presets.md). Only strings seen in real files or read in the app's
// source code (high confidence), or seen in several public examples
// (medium), are used here.
//
//   PRESETS                         -> the list, in display order
//   resolvePreset(id, choices, kind) -> { label, appName, fields, office, absent, dates, sameDates, expected, write, notes }
//   presetLabel(preset, kind)        -> the name to show in the list for that file kind
//
// write, for a PDF: the file-level options for writeMetadata: the %PDF-
// header, whether there is an XMP packet, how dates are written, the
// second (binary) line, the Info key order and the trailer /ID.
// write, for an Office file: { officeDates: 'minute' | 'second',
// datesResearched } for writeOfficeMetadata. Every Office app stores
// dcterms:created and dcterms:modified in UTC as W3CDTF; Word sets the
// seconds to 00 (2026-11-27T09:57:00Z), Excel keeps them.
//
// kind is 'pdf', 'docx', 'xlsx' or 'pptx'.

// macOS releases with their build numbers, newest first. 26.6.2 (25G83) is
// the release on the machine this was built on; 26.6.1 (25G74) is in the
// Producer of PDFs that ship with it.
const MACOS = [
  { value: '26.6.2|25G83', label: 'macOS 26.6.2' },
  { value: '26.6.1|25G74', label: 'macOS 26.6.1' },
];

const quartzProducer = (v) => {
  const [version, build] = v.split('|');
  return `macOS Version ${version} (Build ${build}) Quartz PDFContext`;
};

// Chrome majors to pick from: the current one first.
const CHROME_CURRENT = 159;
const CHROME = [];
for (let m = CHROME_CURRENT; m >= 100; m--) CHROME.push({ value: String(m), label: `Chrome ${m}` });

const CHROME_PLATFORMS = [
  { value: 'Macintosh; Intel Mac OS X 10_15_7', label: 'Mac' },
  { value: 'Windows NT 10.0; Win64; x64', label: 'Windows' },
  { value: 'X11; Linux x86_64', label: 'Linux' },
];

// LibreOffice: the PDF Producer changed form twice (7.3, 7.4 to 24.2, 24.8+).
// The Office Application string needs the build's git hash, which is
// only known for 26.8.3.1 on Mac.
const LIBREOFFICE = [
  {
    value: '26.8.3.1-mac', label: 'LibreOffice 26.8 (Mac, Apple chip)',
    producer: 'LibreOffice 26.8.3.1 (AARCH64)', header: '1.7', xmp: true,
    kinds: ['pdf', 'docx', 'xlsx', 'pptx'],
    application: 'LibreOffice/26.8.3.1$MacOSX_AARCH64 LibreOffice_project/861effc5289d539f15c4c18d1ba8579ffd78728b',
  },
  { value: '26.8.3.1-x86', label: 'LibreOffice 26.8 (Windows or Linux, Intel/AMD)', producer: 'LibreOffice 26.8.3.1 (X86_64)', header: '1.7', xmp: true },
  { value: '24.8.4.2', label: 'LibreOffice 24.8', producer: 'LibreOffice 24.8.4.2 (X86_64)', header: '1.7', xmp: false },
  { value: '7.6.4.1', label: 'LibreOffice 7.6', producer: 'LibreOffice 7.6.4.1', header: '1.7', xmp: false },
  { value: '7.3', label: 'LibreOffice 7.3', producer: 'LibreOffice 7.3', header: '1.6', xmp: false },
];

const SKIA_DOCS = [
  { value: '159', label: 'Renderer m159 (recent)' },
  { value: '128', label: 'Renderer m128 (2024)' },
  { value: '95', label: 'Renderer m95 (older)' },
];

// TeX Live 2010 to 2024 writes %PDF-1.5; 2025 switched to 1.7.
const PDFTEX = [
  { value: '26', label: 'pdfTeX 1.40.26 (TeX Live 2024)', texlive: '2024', header: '1.5' },
  { value: '26-tl2025', label: 'pdfTeX 1.40.26 (TeX Live 2025)', texlive: '2025', header: '1.7' },
];
const pdftexOf = (c) => PDFTEX.find((x) => x.value === c.pdftex) ?? PDFTEX[0];

// File-level traits from the research (high confidence unless noted).
// Quartz: %PDF-1.3, its own binary line, no XMP, UTC dates as Z00'00',
// /ID as two identical lowercase hex strings, Info and trailer as
// "<< /Key value >>" broken at 73 columns (checked against system PDFs).
const QUARTZ_WRITE = {
  pdfVersion: '1.3', xmp: false, dateStyle: 'quartz',
  binaryComment: '%\xc4\xe5\xf2\xe5\xeb\xa7\xf3\xa0\xd0\xc4\xc6',
  infoOrder: ['Title', 'Producer', 'Creator', 'CreationDate', 'ModDate'],
  trailerId: 'lower',
  syntax: 'quartz', // every object, the xref and trailer laid out as Quartz does
};
// From macOS 26.4 fresh Quartz files start Info with /CreationDate (26.0 and
// 26.2 still wrote /Producer first). The real files only hold Producer and the
// dates; Title before Producer and Creator after it is a guess carried over
// from the older order.
const quartzWrite = (macos) => {
  const [major, minor = 0] = String(macos ?? '').split('|')[0].split('.').map(Number);
  return major > 26 || (major === 26 && minor >= 4)
    ? { ...QUARTZ_WRITE, infoOrder: ['CreationDate', 'Title', 'Producer', 'Creator', 'ModDate'] }
    : QUARTZ_WRITE;
};
// Skia (Chrome, Google Docs): %PDF-1.4, no XMP, no /ID, UTC dates as +00'00'.
const SKIA_WRITE = {
  pdfVersion: '1.4', xmp: false, dateStyle: 'skia',
  binaryComment: '%\xd3\xeb\xe9\xe1',
  infoOrder: ['Title', 'Author', 'Subject', 'Keywords', 'Creator', 'Producer', 'CreationDate', 'ModDate'],
  trailerId: false,
};

const MAC_PRINT_APPS = [
  { value: 'TextEdit', label: 'TextEdit' },
  { value: 'Microsoft Word', label: 'Microsoft Word for Mac' },
  { value: '', label: 'Safari (writes no app name)' },
];

const MS365 = 'Microsoft® Word for Microsoft 365';

// The zip headers Office gives every part it writes, seen in the Office
// files inside Excel.app 16.115 and PowerPoint.app 16.115 (Solver.xlam,
// ATPVBAEN/FUNCRES/PROCDB.XLAM, the .thmx themes) and in FontTemplate.xlsx
// (Excel 2011 for Mac) in Pages/Numbers/Keynote.app: version made by 45
// (MS-DOS), flags 6 (deflate, superfast), deflated, 1980-01-01 00:00.
const OFFICE_ZIP = { versionMadeBy: 45, flags: 6, dosEpoch: true };
// Excel also leaves room to grow (a 0xA220 extra field in the local header)
// after these parts, and writes app.xml in this order (all five files).
const EXCEL_ZIP = {
  ...OFFICE_ZIP,
  growthHint: { '[Content_Types].xml': 512, '_rels/.rels': 512, 'docProps/core.xml': 256, 'docProps/app.xml': 256 },
};
const EXCEL_APP_ORDER = ['Application', 'DocSecurity', 'ScaleCrop', 'HeadingPairs', 'TitlesOfParts', 'Company', 'LinksUpToDate', 'SharedDoc', 'HyperlinksChanged', 'AppVersion'];

// Office (OOXML docProps) facts from the research, per file kind.
//   app:      the app.xml strings the app writes (Application, AppVersion, Template)
//   write:    how it writes the two core dates (see above), and for
//             Microsoft's apps its zip headers (zip) and app.xml order (appOrder)
//   absent:   core fields the app does not write
//   label, name: what the preset is called for that kind
//   notes:    one or two plain sentences for the form
const MS_OFFICE = {
  // Word 2016 to 365, Windows and Mac (high): Template Normal.dotm, dates
  // in UTC with the seconds set to 00.
  docx: {
    label: 'Microsoft Word for Microsoft 365 (Windows or Mac)', name: 'Word',
    app: { Application: 'Microsoft Office Word', AppVersion: '16.0000', Template: 'Normal.dotm' },
    write: { officeDates: 'minute', datesResearched: true, zip: OFFICE_ZIP },
    absent: [],
    notes: ['Word stores both times in UTC and sets the seconds to 00.'],
  },
  // Excel 2016+ (high for 16.0300): no cp:revision, seconds kept.
  xlsx: {
    label: 'Microsoft Excel for Microsoft 365 (Windows)', name: 'Excel',
    app: { Application: 'Microsoft Excel', AppVersion: '16.0300' },
    write: { officeDates: 'second', datesResearched: true, zip: EXCEL_ZIP, appOrder: EXCEL_APP_ORDER },
    absent: ['revision'],
    notes: ['Excel stores both times in UTC to the second and writes no revision number.'],
  },
  // PowerPoint (medium): only the app strings are known, not its dates.
  pptx: {
    label: 'Microsoft PowerPoint for Microsoft 365 (Windows)', name: 'PowerPoint',
    app: { Application: 'Microsoft Office PowerPoint', AppVersion: '16.0000' },
    write: { officeDates: 'second', datesResearched: false, zip: OFFICE_ZIP },
    absent: [],
    notes: ['These are the app name and version PowerPoint writes. How PowerPoint writes its dates was not checked, so metaset writes them the usual way, in UTC to the second.'],
  },
};

// LibreOffice writes created, creator, description, keywords, language,
// lastModifiedBy, lastPrinted, modified, revision, subject and title, only
// those it has; never cp:category or cp:contentStatus (high, from source).
// The same Application string in Writer, Calc and Impress files.
const LO_OFFICE_NAMES = { docx: 'LibreOffice Writer', xlsx: 'LibreOffice Calc', pptx: 'LibreOffice Impress' };
const loOffice = (v, kind) => ({
  label: LO_OFFICE_NAMES[kind], name: 'LibreOffice',
  app: { Application: v.application, AppVersion: '15.0000' },
  write: { officeDates: 'second', datesResearched: false },
  absent: ['category'],
  notes: ['LibreOffice writes the same app name in Writer, Calc and Impress files, with its exact build. It writes no category. Only the Mac 26.8 build is offered, as that is the one build whose name is known.'],
});

export const PRESETS = [
  {
    id: 'word-m365-win',
    label: 'Microsoft Word for Microsoft 365 (Windows)',
    research: 'word_win_m365',
    kinds: ['pdf', 'docx', 'xlsx', 'pptx'],
    options: [],
    dates: 'local',
    sameDates: true,
    absent: [],
    build: () => ({
      fields: { Creator: MS365, Producer: MS365 },
      // %PDF-1.7 with XMP whose DocumentID and InstanceID are one uppercase GUID.
      write: {
        pdfVersion: '1.7', xmp: true, xmpIds: 'word', dateStyle: 'word',
        infoOrder: ['Title', 'Author', 'Creator', 'CreationDate', 'ModDate', 'Producer'],
      },
      office: MS_OFFICE,
    }),
    notes: ['Word writes the same time for created and changed when it makes a PDF.'],
  },
  {
    id: 'pages-mac',
    label: 'Pages (Mac)',
    research: 'apple_pages',
    kinds: ['pdf'],
    options: [{ id: 'macos', label: 'macOS version', choices: MACOS }],
    dates: 'utc-z',
    sameDates: true,
    absent: [],
    build: (c) => ({ fields: { Creator: 'Pages', Producer: quartzProducer(c.macos) }, write: quartzWrite(c.macos) }),
    notes: ['Pages writes both times in UTC. It sets the title to the document name and leaves the author empty unless you set one.'],
  },
  {
    id: 'mac-print',
    label: 'Mac Print to PDF',
    research: 'quartz_print_to_pdf',
    kinds: ['pdf'],
    options: [
      { id: 'macos', label: 'macOS version', choices: MACOS },
      { id: 'app', label: 'Printed from', choices: MAC_PRINT_APPS },
    ],
    dates: 'utc-z',
    sameDates: true,
    absent: (c) => (c.app === '' ? ['Creator'] : []),
    build: (c) => ({ fields: { Creator: c.app || null, Producer: quartzProducer(c.macos) }, write: quartzWrite(c.macos) }),
    notes: ['The Mac writes both times in UTC.'],
  },
  {
    id: 'libreoffice-writer',
    label: 'LibreOffice Writer',
    research: 'libreoffice_writer',
    kinds: ['pdf', 'docx', 'xlsx', 'pptx'],
    options: [{ id: 'version', label: 'Version', choices: LIBREOFFICE, officeNeedsKinds: true }],
    dates: 'local',
    sameDates: false,
    absent: ['ModDate'],
    build: (c) => {
      const v = LIBREOFFICE.find((x) => x.value === c.version) ?? LIBREOFFICE[0];
      return {
        fields: { Creator: 'Writer', Producer: v.producer },
        // XMP from 25.2 on, without xmpMM IDs; dates as +01'00 (Z' at UTC).
        write: {
          pdfVersion: v.header, xmp: v.xmp, xmpIds: 'none', dateStyle: 'libreoffice',
          binaryComment: '%\xc3\xa4\xc3\xbc\xc3\xb6\xc3\x9f',
          infoOrder: ['Title', 'Author', 'Subject', 'Keywords', 'Creator', 'Producer', 'CreationDate'],
        },
        office: v.application ? Object.fromEntries(['docx', 'xlsx', 'pptx'].map((k) => [k, loOffice(v, k)])) : {},
      };
    },
    notes: ['LibreOffice writes when the PDF was created, but no changed date.'],
  },
  {
    id: 'google-docs',
    label: 'Google Docs',
    research: 'google_docs',
    kinds: ['pdf'],
    options: [{ id: 'skia', label: 'Version', choices: SKIA_DOCS }],
    dates: 'none',
    sameDates: false,
    absent: ['Creator', 'Author', 'CreationDate', 'ModDate'],
    build: (c) => ({ fields: { Creator: null, Producer: `Skia/PDF m${c.skia} Google Docs Renderer` }, write: SKIA_WRITE }),
    notes: ['A PDF downloaded from Google Docs holds only the title and the app name. It has no author and no dates.'],
  },
  {
    id: 'chrome-pdf',
    label: 'Chrome Save as PDF',
    research: 'chrome_save_as_pdf',
    kinds: ['pdf'],
    options: [
      { id: 'chrome', label: 'Chrome version', choices: CHROME },
      { id: 'platform', label: 'Computer', choices: CHROME_PLATFORMS },
    ],
    dates: 'utc-offset',
    sameDates: true,
    absent: [],
    build: (c) => ({
      fields: {
        Creator: `Mozilla/5.0 (${c.platform}) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/${c.chrome}.0.0.0 Safari/537.36`,
        Producer: `Skia/PDF m${c.chrome}`,
      },
      write: SKIA_WRITE,
    }),
    notes: ['Chrome writes both times in UTC, at the moment you saved.'],
  },
  {
    id: 'latex',
    label: 'LaTeX (pdfLaTeX with hyperref)',
    research: 'pdftex_latex',
    kinds: ['pdf'],
    options: [{ id: 'pdftex', label: 'Version', choices: PDFTEX }],
    dates: 'local',
    sameDates: true,
    absent: [],
    build: (c) => ({
      fields: { Creator: 'LaTeX with hyperref', Producer: 'pdfTeX-1.40.26' },
      write: {
        pdfVersion: pdftexOf(c).header, xmp: false, dateStyle: 'standard',
        infoOrder: ['Producer', 'Author', 'Title', 'Subject', 'Creator', 'Keywords', 'CreationDate', 'ModDate', 'Trapped', 'PTEX.Fullbanner'],
      },
    }),
    expected: (c) => ({ 'PTEX.Fullbanner': `This is pdfTeX, Version 3.141592653-2.6-1.40.26 (TeX Live ${pdftexOf(c).texlive}) kpathsea version 6.4.0` }),
    notes: ['pdfLaTeX writes both times in your local time zone.'],
  },
];

export const presetById = (id) => PRESETS.find((p) => p.id === id) ?? null;

// The choices of an option that apply to a file kind (a choice without
// kinds applies to PDF only when its preset has Office strings elsewhere).
export function choicesFor(option, kind = 'pdf') {
  return option.choices.filter((ch) => !ch.kinds && (kind === 'pdf' || !option.officeNeedsKinds) || ch.kinds?.includes(kind));
}

// The default choice for each option: the first one, which is the current release.
export function defaultChoices(preset, kind = 'pdf') {
  const out = {};
  for (const o of preset.options) out[o.id] = choicesFor(o, kind)[0].value;
  return out;
}

// The name to show for a preset with a file kind: for Office files the app
// that really saves that kind (Excel for .xlsx, LibreOffice Calc...).
export function presetLabel(preset, kind = 'pdf') {
  if (kind === 'pdf') return preset.label;
  const c = defaultChoices(preset, kind);
  return preset.build(c).office?.[kind]?.label ?? preset.label;
}

/**
 * What a preset sets for the given choices and file kind.
 * fields: for a PDF its Creator/Producer (null = the app leaves it empty);
 *         for an Office file the app.xml strings (same as office)
 * office: { Application, AppVersion, Template? } for that Office kind, or null
 * absent: fields the app normally leaves empty
 * dates:  'local' | 'utc-z' (written as Z) | 'utc-offset' (+00:00) | 'none'
 * expected: extra fields the app always writes
 * appName: the app's short name ("Word", "LibreOffice")
 */
export function resolvePreset(id, choices = {}, kind = 'pdf') {
  const preset = presetById(id);
  if (!preset) return null;
  const c = { ...defaultChoices(preset, kind) };
  for (const o of preset.options) {
    if (choices[o.id] !== undefined && choicesFor(o, kind).some((ch) => ch.value === choices[o.id])) c[o.id] = choices[o.id];
  }
  const built = preset.build(c);
  if (kind !== 'pdf') {
    const o = built.office?.[kind];
    return {
      id: preset.id,
      label: o?.label ?? preset.label,
      appName: o?.name ?? preset.label,
      fields: o ? { ...o.app } : {},
      office: o ? { ...o.app } : null,
      absent: o ? [...o.absent] : [],
      dates: 'utc-z',
      sameDates: false,
      expected: {},
      write: o ? { ...o.write } : null,
      notes: o ? o.notes : preset.notes,
    };
  }
  const absent = typeof preset.absent === 'function' ? preset.absent(c) : preset.absent;
  return {
    id: preset.id,
    label: preset.label,
    appName: preset.label.replace(/ \(.*\)$/, ''),
    fields: built.fields,
    office: null,
    absent,
    dates: preset.dates,
    sameDates: preset.sameDates,
    expected: preset.expected ? preset.expected(c) : {},
    write: built.write ? { ...built.write } : null,
    notes: preset.notes,
  };
}

export const presetsFor = (kind) => PRESETS.filter((p) => p.kinds.includes(kind));
