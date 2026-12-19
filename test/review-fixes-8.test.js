// Fixes from a seventh review: earlier PDF revisions' objects, looked up as
// that revision held them.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const older = (m) => m.older.map((o) => [o.key, o.raw, o.revision]);
const CAT = '<< /Type /Catalog /Pages 2 0 R >>';

describe('earlier PDF revisions, seventh review', () => {
  test('an earlier xref offset a few bytes off still finds its object', () => {
    // Readers fix such offsets up. One byte into "10 0 obj" reads "0 0 obj",
    // and the check that the number matches dropped the old Author.
    const s = Buffer.from(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [10, '<< /Author (Old Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /Author (New Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ])).toString('latin1');
    const pad = (n) => String(n).padStart(10, '0');
    const at = s.indexOf('\n10 0 obj') + 1;
    for (const off of [at + 1, at - 2]) {
      const bad = s.replace(`10 1\n${pad(at)}`, `10 1\n${pad(off)}`);
      assert.notEqual(bad, s);
      const m = readMetadata(new Uint8Array(Buffer.from(bad, 'latin1')));
      assert.equal(m.info.Author, 'New Name');
      assert.deepEqual(older(m), [['Author', 'Old Name', 1]], `offset ${off - at}`);
    }
  });

  test('earlier Info values in an object stream whose entries give the wrong index are found quickly', () => {
    // 100,000 values that point at an object the xref stream places at index
    // 0 of a 50,000-object stream, while it is the last: each was looked for
    // through the whole stream, which took seconds (minutes with chains).
    const K = 100000;
    const N = 50000;
    const chunks = [];
    let size = 0;
    const push = (x) => {
      const b = typeof x === 'string' ? Buffer.from(x, 'latin1') : x;
      chunks.push(b);
      size += b.length;
    };
    const off = {};
    const obj = (n, body) => {
      off[n] = size;
      push(`${n} 0 obj\n${body}\nendobj\n`);
    };
    push('%PDF-1.5\n');
    obj(1, CAT);
    obj(2, '<< /Type /Pages /Kids [] /Count 0 >>');
    obj(10, `<< ${Array.from({ length: K }, (_, k) => `/K${k} 20 0 R`).join(' ')} >>`);
    let head = '';
    let data = '';
    for (let k = 0; k < N; k++) {
      head += `${100 + k} ${data.length} `;
      data += 'null\n';
    }
    head += `20 ${data.length} `;
    data += '(Old)\n';
    obj(50, `<< /Type /ObjStm /N ${N + 1} /First ${head.length} /Length ${head.length + data.length} >>\nstream\n${head}${data}\nendstream`);
    const rows = [];
    const row = (t, a, b) => {
      const r = Buffer.alloc(7);
      r.writeUInt8(t, 0);
      r.writeUInt32BE(a, 1);
      r.writeUInt16BE(b, 5);
      rows.push(r);
    };
    const xrefAt = size;
    off[60] = xrefAt;
    const index = [];
    for (const n of [1, 2, 10, 50, 60]) {
      index.push(n, 1);
      row(1, off[n], 0);
    }
    index.push(20, 1);
    row(2, 50, 0);
    const xr = Buffer.concat(rows);
    push(`60 0 obj\n<< /Type /XRef /W [1 4 2] /Index [${index.join(' ')}] /Size ${100 + N} /Root 1 0 R /Info 10 0 R /Length ${xr.length} >>\nstream\n`);
    push(xr);
    push(`\nendstream\nendobj\nstartxref\n${xrefAt}\n%%EOF\n`);
    const info = size;
    push('11 0 obj\n<< /Author (New) >>\nendobj\n');
    const tableAt = size;
    push(`xref\n11 1\n${String(info).padStart(10, '0')} 00000 n\r\ntrailer\n<< /Size ${100 + N} /Root 1 0 R /Info 11 0 R /Prev ${xrefAt} >>\nstartxref\n${tableAt}\n%%EOF\n`);
    const bytes = new Uint8Array(Buffer.concat(chunks));
    const t = Date.now();
    const m = readMetadata(bytes);
    const ms = Date.now() - t;
    assert.equal(m.info.Author, 'New');
    assert.deepEqual(older(m).slice(0, 2), [['K0', 'Old', 1], ['K1', 'Old', 1]]);
    assert.ok(ms < 3000, `took ${ms} ms`);
  });
});
