// Scripts in bookmarks (outline items' /A) and scripts chained with /Next
// after the document's own open action or /AA run like any other, so they
// are counted, the note offers to remove them, and the fix does.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { openFile } from '../src/ui-formats.js';
import { makePdf, pages, findValue } from './helpers.js';

const scriptsOf = (bytes) => readMetadata(bytes).warnings.find((w) => w.type === 'javascript');

// Two bookmarks, the second a child of the first; the child runs a script.
const bookmarkPdf = () => makePdf([{
  objects: [
    [1, '<< /Type /Catalog /Pages 2 0 R /Outlines 40 0 R >>'], ...pages(['Marks']),
    [40, '<< /Type /Outlines /First 41 0 R /Last 41 0 R /Count 2 >>'],
    [41, '<< /Title (Chapter) /Parent 40 0 R /First 42 0 R /Last 42 0 R /Count 1 /Dest [3 0 R /Fit] >>'],
    [42, '<< /Title (Section) /Parent 41 0 R /A 43 0 R >>'],
    [43, '<< /S /JavaScript /JS (made-up-bookmark-js) >>'],
  ],
  trailer: '/Root 1 0 R',
}]);

test('a script in a bookmark is counted and offered for removal', async () => {
  const w = scriptsOf(bookmarkPdf());
  assert.ok(w, 'reported');
  assert.equal(w.count, 1);
  assert.equal(w.other, 1);
  assert.equal(w.bookmarks, 1);
  const doc = await openFile('marks.pdf', bookmarkPdf());
  const note = doc.hidden.find((n) => n.type === 'javascript');
  assert.match(note.text, /a script \(JavaScript\), which can run when someone clicks a link or bookmark, uses a form field or turns to a page\./);
  assert.equal(note.fix.id, 'javascript');
  const out = writeMetadata(bookmarkPdf(), { removeJavaScript: true });
  assert.equal(scriptsOf(out), undefined);
  assert.equal(findValue(out, 'made-up-bookmark-js').length, 0);
  assert.ok(findValue(out, 'Section').length, 'the bookmark stays');
});

test('a script chained after the open action or a document action is counted', () => {
  const bytes = makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /OpenAction << /S /GoTo /D [3 0 R /Fit] /Next 30 0 R >> /AA << /WC << /S /Named /N /NextPage /Next [31 0 R 31 0 R] >> >> >>'],
      ...pages(['Open']),
      [30, '<< /S /JavaScript /JS (made-up-open-next-js) /Next 30 0 R >>'],
      [31, '<< /S /JavaScript /JS (made-up-close-next-js) >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);
  const w = scriptsOf(bytes);
  assert.ok(w, 'reported');
  assert.equal(w.count, 2, 'each action once, loops included');
  assert.equal(w.other, 0);
  const out = writeMetadata(bytes, { removeJavaScript: true });
  assert.equal(scriptsOf(out), undefined);
});
