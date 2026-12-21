# metaset

**metaset shows what a PDF or Office file says about who made it, with which app and when, and lets you change that in your browser without uploading the file.**

Try it: https://unicornkiller42.github.io/metaset/ (press "Try the sample CV" or "Try the sample cover letter" if you have no file at hand)

![metaset with the sample CV open and the Pages (Mac) preset picked](docs/screenshot.png)

## Why

Most documents carry details that never show on the page. A PDF exported from Word names the author from your Office account, the exact app and often the operating system version, and the creation and modification times down to the second. Office files add the company name, the person who saved last and the total editing time. When a file was edited after its first save, the earlier values are often still inside it, because many tools append changes to the end of the file instead of writing it again. A CV you call "final" can still hold the draft's author name and the date you started it.

## How to use

1. Open https://unicornkiller42.github.io/metaset/ and choose a PDF, Word, Excel or PowerPoint file, or drop it on the page. The Open button takes .pdf, .docx, .xlsx and .pptx files; dropping also takes macro-enabled files and templates (such as .docm or .dotx), and old .doc, .xls and .ppt files are refused, as are empty files and PDFs cut off before their end, such as an unfinished download.
2. Read the "In the file now" column. If an earlier version of a PDF is still inside the file, a note at the top says which old values it holds, from its Info dictionary or its XMP packet.
3. Change the fields you want. Leave a box empty to remove that detail, or pick **Remove everything**.
4. Optionally pick an app under "Make it look like it came from", such as Word, Pages, Chrome or LaTeX, so the app details match what that app really writes.
5. Save a new copy. Your original file stays as it was.
6. Check the read-back below the form. It shows what someone opening the new copy will see, and whether any old value is still anywhere in it.

## What it does not change

- Text on the page. If your old name is in the letter itself, it stays there, and the read-back check tells you it found it.
- Comments, tracked changes, attachments and scripts, unless you ask. metaset tells you when a file has them, and a checkbox under each note can put another name on comments and tracked changes, or remove attached files, scripts (in a PDF also those on links, form fields and page actions) and the first-page picture of an Office file. Tracked changes stay tracked: metaset doesn't accept or reject them.
- Custom XML parts (`customXml/item*.xml`), where add-ins such as SharePoint keep their own data, unless you remove everything. They can hold names, so a note says the file has them, and another counts those in embedded documents. Remove everything leaves them out, also in embedded documents, except a part that Word content controls show (`w:dataBinding`), such as a cover page's abstract: without it the controls would lose their link to the data, so metaset keeps it and the note says so.
- Names in the comments, tracked changes and list of people of an embedded document, such as the spreadsheet behind a chart, unless you remove everything. A note lists them; the name fixes only reach the file's own comments and tracked changes, and Remove everything puts "Author" in place of these names.
- Dates and parts metaset can't read. A note shows such a date as written, and the copy keeps it unless you change or remove it. A damaged part is named in a note and copied byte for byte, so a name fix can't reach a name in it. Damaged document properties are the exception: once you change one of them or remove everything, metaset writes them anew from what you set.
- The "Where from" note that macOS Finder shows for downloaded files. That note is kept by your Mac next to the file, not inside it, so it is not sent when you upload the file somewhere.

## How it works

- **Full rewrite.** Every save writes the whole file again instead of appending an update. For PDFs the new file holds only the objects the document still uses, so earlier revisions, the old Info dictionary and the old XMP packet are left out. For Office files only the metadata parts change, plus any picture that carries camera or editing data (EXIF, XMP, Photoshop data, comments, a JFIF thumbnail, MPF, the APP12 "Ducky" segment or a camera maker's own segments in a JPEG, text, eXIf, tIME and caBX chunks in a PNG, EXIF and XMP chunks in a WebP, XMP, Photoshop data, IPTC and comments in a GIF, the artist, software, document and computer names, description, dates, XMP, IPTC, Photoshop data and the EXIF and GPS data in a TIFF (their values become zeros, so no offset moves; a BigTIFF, or a TIFF whose directories metaset cannot read, is reported and copied as it is), the `<metadata>` block, Illustrator's editing copy and Inkscape's file names and folders in an SVG), which is saved without it. A turned JPEG keeps its EXIF Orientation tag and nothing else from EXIF, so it still shows the right way up. Word keeps a copy of the title in `docProps/app.xml` (`TitlesOfParts`, under the Title heading pair). Every save of a Word document sets it to the title the new copy has, or empties it when there is none, as Word does, so an older title that another app left there goes as well. A pair with that name that counts more than one entry holds headings, not the title, and stays as it is unless you remove everything. Every save also leaves out the folder Excel says the workbook was last saved in (`x15ac:absPath` in `xl/workbook.xml`). A Word file saved through the macOS text system (TextEdit, `textutil`) names it and its build in `docProps/meta.xml`, such as `CocoaOOXMLWriter/2685.7`, which can tell the macOS release; a note shows it, and Remove everything or a new Made with leaves it out. In Excel workbooks the name of whoever set a password to modify or a read-only recommendation (`fileSharing userName`, which Excel shows as "reserved by") is left out; the password and the recommendation stay. The name of whoever last refreshed a pivot table (`refreshedBy` in the pivot cache) is left out the same way; the data and the refresh date stay. The print setup that Excel and PowerPoint for Windows keep (`printerSettings*.bin`) loses the printer's name, often a network name such as `\\PRINT01\Finance`, and the printer driver's own data, where some drivers keep a user name; paper size, orientation and the rest of the setup stay. Office documents embedded in the file (the spreadsheet behind a chart, for example) lose their own author, company, dates and custom properties, two levels deep. Names in their comments, tracked changes and list of people (in a workbook also its shared revision history) stay, unless you remove everything: then they become "Author", as Word writes when it removes personal information, and what the comments say and the changes themselves stay; OLE objects (`.bin`) are left as they are and reported. Remove everything also shortens links to files on the author's computer (`file:`, `C:\`, `\\server`, `/Users/...`, and the older Mac form `Macintosh HD:Users:...` that Office 2011 for Mac wrote) to the file name, in relationships, in the copy of each hyperlink that Word and PowerPoint keep in `docProps/app.xml` (`HLinks`), in the field codes of Word fields that link to a file (`INCLUDEPICTURE`, `INCLUDETEXT`, `INCLUDE`, `LINK`, `HYPERLINK`, `DDE`, `DDEAUTO`, `IMPORT`, `RD`), in the data source of a Word mail merge, in Excel data connections, in the document an Excel DDE link names (`ddeLink ddeTopic`), and in the name, alt text or title of a picture that kept the path of the file it was inserted from (such as `C:\Users\...\AppData\Local\Temp\msohtmlclip1\...` for a picture pasted into Word). Alt text that is not a path stays as it is. Remove everything also leaves out the change history that PowerPoint keeps for a deck edited in PowerPoint for the web or saved to OneDrive or SharePoint (`ppt/changesInfos`), which names each person who changed a slide and their account ID, with its relationship and content type, and the custom XML parts that add-ins such as SharePoint keep (`customXml`), each with its properties, relationships and content type, except one that Word content controls are bound to. Every other part is copied byte for byte.
- **Size limits.** metaset opens zip parts up to 256 MB each and 512 MB in total (or four times the file size, if that is more), and unpacks at most 256 MB from any one compressed stream.
- **Read-back check.** After saving, metaset opens the new copy, shows its metadata, and searches every byte for each old value, including inside compressed streams and zip entries, and also in UTF-16LE, as Windows writes EXIF XP tags and OLE property sets. It also looks for the escaped forms writers use: `&apos;`, `&#39;`, `&#34;` and the like in XML, and in a PDF string `\(`, `\)` and `\\` escapes, octal, PDFDocEncoding and UTF-16BE. Values that only an earlier PDF revision held are part of that search, and so is Word's copy of the title in `docProps/app.xml`. A long XMP list (History, DocumentAncestors or Ingredients) is looked for by its first 100 different values, and the check says how many more were not looked for. A value found only in the page content, an embedded font or a colour profile is listed as "also printed in the page text", "also in an embedded font" or "also the name of the colour profile", since it is part of what the page shows. In an Office file, a value found only in the body (the text of the document, its headers, footers and notes, the cells of a workbook, or the slides and their notes) is listed as "also in the document text"; anywhere else, comments and docProps included, it is "still in the file".
- **Presets from real files.** The app presets use the exact strings that apps write, taken from real files and from the apps' source code. A preset also sets file-level details where they matter, such as the PDF version in the header, whether there is an XMP packet, and how dates are written. For Word, Excel and PowerPoint files it sets the app name and version the app stores, and writes the dates as that app does: Word, for example, stores them in UTC with the seconds set to 00. A line under the preset says what the new copy will share with a real file from that app.

## How close the presets get

The Pages and Mac Print presets write the whole PDF the way macOS's Quartz does, not only its metadata. That covers the spacing in dictionaries and where long lines wrap, the object numbers and the order objects are written in, the key order, and the format of the trailer, ID and cross-reference table. Since macOS 26.4 Quartz writes the Info keys in a different order, and the preset writes that newer order. This was checked against 238 Quartz PDFs that ship with macOS. Some differences remain: Quartz leaves gaps in its object numbers that metaset does not reproduce, objects only Quartz adds (such as colour profiles) are not added, and fonts are copied from your file as they are.

The Word, Excel and PowerPoint presets give the parts metaset rewrites the same zip headers Office writes. Excel's extra padding fields and its order of fields in `docProps/app.xml` are copied too. The evidence comes from Office files inside the installed Excel and PowerPoint apps. No file saved by Word was available, so Word's headers are inferred from the other two. The compressed bytes still differ, because metaset's compressor is not Office's.

## Privacy

metaset makes no network requests with your files. Everything runs in the page on your device, and it keeps nothing after you close it. The only requests it makes are for its own files, such as the scripts and the sample files. After the first visit it also works offline.

## Tests

```sh
npm test
```

The tests build their own small PDFs and Office files, rewrite them, and check that the old values are gone from every byte, including inside compressed streams. They also check that Info and XMP agree, and that pdf.js (vendored in `vendor/pdfjs`) still opens each file with the same pages and text. If a few PDFs that ship with macOS are present, the tests rewrite those as well.

The sample files in `examples/` are made with `npm run sample`. The PDF CV has a profile photo with camera data in it and a chart that keeps the details of the PDF it came from, the way pdfTeX includes a figure. The Word cover letter has the same photo, a comment, and a link to a file on the author's own computer. The names, dates, camera, GPS position and paths are all made up, and tests check that the committed files match what the script writes.

## PDF core API

```js
import { readMetadata, writeMetadata } from './src/pdf.js';

const meta = readMetadata(bytes);
// { info: { Title, Author, CreationDate: '2024-02-03T10:11:12+01:00', ... },
//   raw, xmp, xmpFields, xmpOnly, encrypted, signed, cutOff, pdfVersion, pageCount, revisions,
//   older: [{ key, raw, value, revision }],  // values only earlier revisions hold (Info or XMP)
//   warnings }

const out = writeMetadata(bytes, {
  info: { Author: 'Jürgen Müller', Producer: 'Microsoft® Word for Microsoft 365', ModDate: new Date() },
});
const bare = writeMetadata(bytes, { removeAll: true });
```

When you pass a string, the key is set. When you pass `null` or `''`, the key is removed. Keys you leave out stay as they are. A title, author, app or date that only the XMP packet holds (a PDF 2.0 file may have no Info dictionary at all) is read as the file's value, its key listed in `xmpOnly`, and a save keeps it in both Info and XMP unless you change it. Dates can be a `Date`, an ISO 8601 string or a PDF date string.

Every save writes the whole file again; nothing is appended as an incremental update. The new file has one cross-reference table and only the objects the document still uses. Earlier revisions, the old Info dictionary and the old XMP packet are left out, and so are XMP packets on pages and images and app private data (`/PieceInfo`, `/LastModified`, and the app and version a layer names in `/Usage /CreatorInfo`). Inside JPEG images the EXIF, XMP and Photoshop segments, comments, JFIF thumbnails (in the JFIF header or a `JFXX` segment), the segments cameras and apps fill with their own data (FlashPix and MPF in APP2, APP3 to APP10, APP12 "Ducky" and APP15, such as GoPro's serial number) and appended pictures are taken out (JFIF, ICC colour profiles, SPIFF, JPEG XT and the Adobe segment stay, so the picture is the same, and a turned photo keeps its EXIF Orientation tag alone), also when the JPEG sits under an extra ASCII85, ASCIIHex or Flate layer, as ReportLab writes it (the new copy keeps such a picture under `/DCTDecode` alone), and so are the XML and UUID boxes of JPEG 2000 images and the file links of placed images and forms (`/OPI`, `/Ref`, `/ID`). The Info and file name that pdfTeX and LuaTeX copy from an included PDF figure (`/PTEX.InfoDict`, `/PTEX.FileName`) are left out too, and so are the author, dates and other details that Acrobat keeps for each article thread (`/Threads`, the thread's `/I`); only the thread's title stays, and Remove everything takes that too. Objects stored inside object streams are written out as plain objects. A new XMP packet is built to match the Info dictionary, and the document gets a new `/ID`.

metaset refuses to rewrite encrypted files. Signed files can still be saved, and `readMetadata` reports `signed: true` for them. A new copy cannot keep a valid signature, so it leaves signatures out: each signature field stays but loses its value, the signature dictionary with the signer's name (`/Name`), `/Location`, `/Reason`, `/ContactInfo`, signing time (`/M`) and certificate. The signature permissions (`/Perms`), validation data (`/DSS`) and the form's `/SigFlags` go too. What a signature's appearance draws on the page stays.

## License

MIT. pdf.js in `vendor/pdfjs` is Apache-2.0.
