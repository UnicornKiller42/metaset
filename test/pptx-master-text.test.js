// What a deck's masters and layouts say is printed too: a footer or text box
// on the slide master or a layout shows on the slides, the notes master's
// header and footer on every notes page, and a handout is made of nothing
// but its master. An old value found only there is part of the document
// text, as on a slide.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { checkGone } from '../src/verify.js';
import { whereStill } from '../src/ui-formats.js';
import { writeZip } from '../src/zip.js';

const NAME = 'Alice Oldauthor';
const office = (parts) => writeZip([
  ['[Content_Types].xml', '<Types/>'],
  ['docProps/core.xml', '<cp:coreProperties><dc:creator>Someone Else</dc:creator></cp:coreProperties>'],
  ...parts,
].map(([name, data]) => ({ name, data, method: 8, time: 0x6000, date: 0x5a21 })));
const body = `<p:sp><p:txBody><a:p><a:r><a:t>Prepared by ${NAME}</a:t></a:r></a:p></p:txBody></p:sp>`;

test('text on a slide master, layout, notes master or handout master counts as document text', () => {
  for (const part of ['ppt/slideMasters/slideMaster1.xml', 'ppt/slideLayouts/slideLayout2.xml', 'ppt/notesMasters/notesMaster1.xml', 'ppt/handoutMasters/handoutMaster1.xml']) {
    const [r] = checkGone(office([[part, body]]), [NAME]);
    assert.notDeepEqual(r.found, [], part);
    assert.deepEqual(r.where, ['text'], part);
    assert.equal(whereStill([r]), 'also in the document text', part);
  }
});

test('their relationship parts are not document text', () => {
  const [r] = checkGone(office([['ppt/slideMasters/slideMaster1.xml', body], ['ppt/slideMasters/_rels/slideMaster1.xml.rels', `<Relationship Target="file:///C:/${NAME}/logo.png"/>`]]), [NAME]);
  assert.equal(r.where, undefined);
  assert.equal(whereStill([r]), 'still in the file');
});
