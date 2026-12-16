# metaset

Set a document's metadata yourself and get the file back with those values as its real metadata. It runs in your browser, so nothing is uploaded.

Open it at https://unicornkiller42.github.io/metaset/. Drop in a PDF, Word, Excel or PowerPoint file, see who and which app the file says made it and when, change any of it or pick an app preset such as Word or Pages, and save a new copy. metaset then reads the saved copy back, shows what someone opening it will see, and checks that the old values are gone from the whole file.

It does not change names inside the document itself, such as the text of a letter, comment authors or tracked changes. For Office files it tells you when those are there.

## PDF core

```js
import { readMetadata, writeMetadata } from './src/pdf.js';

const meta = readMetadata(bytes);
// { info: { Title, Author, CreationDate: '2024-02-03T10:11:12+01:00', ... },
//   raw, xmp, xmpFields, encrypted, signed, pdfVersion, pageCount, revisions }

const out = writeMetadata(bytes, {
  info: { Author: 'Jürgen Müller', Producer: 'Microsoft® Word for Microsoft 365', ModDate: new Date() },
});
const bare = writeMetadata(bytes, { removeAll: true });
```

When you pass a string, the key is set. When you pass `null` or `''`, the key is removed. Keys you leave out stay as they are. Dates can be a `Date`, an ISO 8601 string or a PDF date string.

Every save writes the whole file again; nothing is appended as an incremental update. The new file has one cross-reference table and only the objects the document still uses. Earlier revisions, the old Info dictionary and the old XMP packet are left out, and so are XMP packets on pages and images and app private data (`/PieceInfo`, `/LastModified`). Objects stored inside object streams are written out as plain objects. A new XMP packet is built to match the Info dictionary, and the document gets a new `/ID`.

metaset refuses to rewrite encrypted files. Signed files can still be saved, but `readMetadata` reports `signed: true` because saving breaks the signature.

## Tests

```sh
npm test
```

The tests create their own small PDFs, rewrite them, and check that the old values are gone from every byte, including inside compressed streams. They also check that Info and XMP agree, and that pdf.js (vendored in `vendor/pdfjs`) still opens each file with the same pages and text. If a few PDFs that ship with macOS are present, the tests rewrite those as well.

## License

MIT. pdf.js in `vendor/pdfjs` is Apache-2.0.
